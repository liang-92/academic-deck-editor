"""题 B 自测：五个场景骨架 + 两个边界 + 回退 + 页数门禁 + 确定性，共 13 项检查。

用法：
    python selftest/make_fixtures.py --out selftest/_fixtures
    python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest
    夹具缺失时 run_selftest.py 会自动调用 make_fixtures.py 生成；生成失败输出明确 JSON 错误并返回非零。
输出：
    <out>/test_report.json
返回：
    stdout 一行 JSON {passed, failed, determinism}
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PIPE = ROOT / "scripts" / "run_pipeline.py"
DIFF = ROOT / "scripts" / "page_diff.py"
sys.path.insert(0, str(ROOT / "scripts"))
import nl_parse


def call(args, timeout=600):
    proc = subprocess.run([sys.executable] + args, capture_output=True, text=True, encoding="utf-8", timeout=timeout)
    lines = [l for l in (proc.stdout or "").strip().splitlines() if l.strip()]
    payload = {}
    if lines:
        try:
            payload = json.loads(lines[-1])
        except json.JSONDecodeError:
            payload = {"raw": lines[-1]}
    return proc.returncode, payload, (proc.stderr or "")[-800:]


def read(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def run_case(fixtures, out, case_name, profile, expect_pages, use_pdf):
    work = out / case_name.replace(".json", "")
    if work.exists():
        shutil.rmtree(work)
    args = [str(PIPE), "--case", str(fixtures / "cases" / case_name), "--work", str(work)]
    if profile:
        args += ["--profile", profile]
    if not use_pdf:
        args.append("--skip-pdf")
    code, payload, err = call(args)
    result_path = work / "result.json"
    snapshot_path = work / "deck_snapshot.json"
    checks = {"returncode_ok": code == 0, "guard_ok": bool(payload.get("guard"))}
    if result_path.exists():
        result = read(result_path)
        checks["status_ok"] = result["status"] in ("ok", "partial")
        checks["pages_within_budget"] = result["page_count"] <= expect_pages if expect_pages else True
        checks["page_count_source_pptx"] = (
            result.get("page_count_source") == "pptx"
            and result.get("page_count") == len(result.get("pages") or [])
            and isinstance(result.get("planned_page_count"), int)
            and (isinstance(result.get("pdf_page_count"), int) or result.get("pdf_page_count") is None)
        )
        checks["all_pages_anchored"] = all(p["anchors"] for p in result["pages"]) if result["pages"] else False
        checks["version_recorded"] = result["version"] >= 2
        checks["snapshot_exists"] = snapshot_path.exists()
        checks["history_audit_ok"] = bool((result.get("history_audit") or {}).get("chain_ok"))
        checks["export_checks_explicit"] = (
            True if result.get("pdf_path") in (None, "", "not_generated")
            else set((result.get("export") or {}).get("checks", {})) >= {"page_count", "fonts", "images", "bounds"}
        )
        checks["edit_trace_present"] = bool((result.get("edit_trace") or {}).get("present"))
        checks["page_diffs_exposed"] = isinstance(result.get("page_diffs"), list)
        checks["chart_audit_exposed"] = "all_four_checks_pass" in (result.get("chart_audit") or {})
        checks["v2_has_snapshot_and_backup"] = any(
            v.get("snapshot") and v.get("pptx_backup") for v in (result.get("versions") or [])
        )
    else:
        checks.update({"status_ok": False, "pages_within_budget": False, "page_count_source_pptx": False, "all_pages_anchored": False, "version_recorded": False, "snapshot_exists": False})
    return checks, payload, err, work


def page_count_mismatch_check(fixtures, out, source_work):
    """计划 6 页、PDF 实际 7 页：主状态保持 ok，page_count 对齐 pages，PAGE_COUNT_MISMATCH 只记录。"""
    import pymupdf

    base = out / "page_count_mismatch"
    if base.exists():
        shutil.rmtree(base)
    shutil.copytree(source_work, base)
    pdf = base / "deck.pdf"
    src = pymupdf.open(str(pdf))
    padded = pymupdf.open()
    padded.insert_pdf(src)
    padded.new_page(width=src[0].rect.width, height=src[0].rect.height)
    padded.save(str(base / "deck_7p.pdf"))
    src.close()
    padded.close()
    (base / "deck_7p.pdf").replace(pdf)
    code, payload, err = call(
        [
            str(ROOT / "scripts" / "make_result.py"),
            "--case",
            str(fixtures / "cases" / "case_exp_12p.json"),
            "--work",
            str(base),
        ]
    )
    result = read(base / "result.json") if (base / "result.json").exists() else {}
    codes = {f.get("code") for f in result.get("failures", [])}
    checks = {
        "returncode_ok": code == 0,
        "status_ok": result.get("status") == "ok",
        "mismatch_named": "PAGE_COUNT_MISMATCH" in codes,
        "page_count_matches_pages": result.get("page_count") == 6 and result.get("planned_page_count") == 6,
        "pdf_page_count_actual": result.get("pdf_page_count") == 7,
        "page_count_source_pptx": result.get("page_count_source") == "pptx",
        "mismatch_limit": "PAGE_COUNT_MISMATCH" in (result.get("limits") or []),
    }
    return {"case": "page_count_mismatch", "checks": checks, "summary": payload, "stderr": err}


def extended_boundary_checks(fixtures, out, source_work):
    """新增边界：PDF_NO_TEXT 哨兵契约、stub 渲染器降级、单页样式 diff 指纹、上下标观测、合并表 TABLE_UNSUPPORTED。"""
    import pymupdf
    from pptx import Presentation
    from pptx.util import Pt
    from pptx.dml.color import RGBColor

    base = out / "extended_boundary"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True, exist_ok=True)
    checks = {}

    # 1) 扫描件/无文本层 PDF：必须 failed + PDF_NO_TEXT，且 13 项必填非 null、无产物文件。
    no_text_dir = base / "no_text"
    no_text_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page(width=500, height=700)
    page.draw_rect(pymupdf.Rect(80, 100, 420, 400), fill=(0.8, 0.8, 0.8))
    doc.save(str(no_text_dir / "paper.pdf"))
    doc.close()
    edge_case = read(fixtures / "cases" / "edge_encrypted_pdf.json")
    no_text_case = dict(edge_case)
    no_text_case["case_id"] = "edge_pdf_no_text"
    no_text_case["paper"] = "paper.pdf"
    no_text_case.pop("paper_password", None)
    no_text_case.pop("starting_deck", None)
    no_text_case_path = no_text_dir / "case.json"
    no_text_case_path.write_text(json.dumps(no_text_case, ensure_ascii=False, indent=2), encoding="utf-8")
    code, payload, err = call([str(PIPE), "--case", str(no_text_case_path), "--work", str(no_text_dir / "work")])
    nres = read(no_text_dir / "work" / "result.json") if (no_text_dir / "work" / "result.json").exists() else {}
    req = (no_text_case.get("output_contract") or {}).get("required_fields") or []
    checks["no_text_failed_explicit"] = (
        code == 0 and bool(payload.get("guard"))
        and nres.get("status") == "failed"
        and any(f.get("code") == "PDF_NO_TEXT" for f in nres.get("failures", []))
        and all(nres.get(k) is not None for k in req)
        and nres.get("pptx_path") == "not_generated" and nres.get("pdf_path") == "not_generated"
        and nres.get("pdf_page_count") == 0 and nres.get("page_count_source") == "none"
        and not (no_text_dir / "work" / "deck.pptx").exists()
        and not (no_text_dir / "work" / "deck.pdf").exists()
    )

    # 2) fake_office_renderer 桩：不得冒充真实渲染证明，但有效成稿 status=ok，
    # 只在 warnings/verification_limited 记录限制且导出字段诚实。
    stub_work = base / "stub_renderer"
    shutil.copytree(source_work, stub_work)
    ev_path = stub_work / "export_verify.json"
    ev = read(ev_path)
    ev["ok"] = True
    ev["method"] = "office-renderer(fake_stub)"
    ev["renderer_is_stub"] = True
    ev["real_renderer"] = False
    ev["verification_level"] = "stub_unverified"
    ev.setdefault("environment", {})["renderer_is_stub"] = True
    ev_path.write_text(json.dumps(ev, ensure_ascii=False, indent=2), encoding="utf-8")
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(stub_work)])
    sres = read(stub_work / "result.json") if (stub_work / "result.json").exists() else {}
    s_guard_code, s_guard_payload, _ = call([
        str(ROOT / "scripts" / "contract_guard.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"),
        "--result", str(stub_work / "result.json"),
    ])
    s_detail = sres.get("status_detail") or {}
    s_warning_codes = {w.get("code") for w in (sres.get("warnings") or [])}
    s_limited = sres.get("verification_limited") or {}
    checks["stub_renderer_partial_not_proof"] = (
        sres.get("status") == "ok"
        and s_detail.get("delivery_status") == "ok"
        and s_detail.get("verification_status") == "stub_unverified"
        and not s_detail.get("blocking_codes")
        and any(f.get("code") == "RENDERER_STUB_UNVERIFIED" for f in sres.get("failures", []))
        and "RENDERER_STUB_UNVERIFIED" in s_warning_codes
        and sres.get("renderer_is_stub") is True
        and sres.get("pdf_path") == "not_generated" and sres.get("pdf_page_count") == 0
        and sres.get("export_unverified") is True
        and sres.get("export_ok") is False
        and s_limited.get("export_unverified") is True
        and s_limited.get("pdf_verified") is False
        and "NO_REAL_RENDERER" in (sres.get("limits") or [])
        and "RENDERER_STUB_UNVERIFIED" in (sres.get("limits") or [])
        and s_guard_code == 0 and bool(s_guard_payload.get("ok"))
    )

    # 2b) 无渲染器：有效 deck 仍 ok，PDF 字段与 verification_limited 诚实。
    nr_work = base / "no_renderer"
    shutil.copytree(source_work, nr_work)
    if (nr_work / "deck.pdf").exists():
        (nr_work / "deck.pdf").unlink()
    (nr_work / "export_verify.json").write_text(
        json.dumps({"ok": False, "reason": "NO_RENDERER:selftest", "pages": 0, "dependency_failures": []}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(nr_work)])
    nr_res = read(nr_work / "result.json") if (nr_work / "result.json").exists() else {}
    nr_guard_code, nr_guard_payload, _ = call([
        str(ROOT / "scripts" / "contract_guard.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"),
        "--result", str(nr_work / "result.json"),
    ])
    nr_detail = nr_res.get("status_detail") or {}
    nr_limited = nr_res.get("verification_limited") or {}
    checks["no_renderer_valid_deck_ok_export_honest"] = (
        nr_res.get("status") == "ok"
        and nr_detail.get("delivery_status") == "ok"
        and nr_detail.get("verification_status") == "unverified"
        and not nr_detail.get("blocking_codes")
        and nr_res.get("pdf_path") == "not_generated"
        and nr_res.get("pdf_page_count") == 0
        and nr_res.get("export_unverified") is True
        and nr_res.get("export_ok") is False
        and nr_limited.get("export_unverified") is True
        and nr_limited.get("pdf_verified") is False
        and "EXPORT_UNVERIFIED" in {w.get("code") for w in (nr_res.get("warnings") or [])}
        and "NO_RENDERER" in (nr_res.get("limits") or [])
        and nr_guard_code == 0 and bool(nr_guard_payload.get("ok"))
    )

    # 2c) 只有辅助 trace 审计失败：status=ok + warnings/audit_failures，不自动降 partial。
    aux_work = base / "aux_trace_failed"
    shutil.copytree(source_work, aux_work)
    (aux_work / "trace_report.json").write_text(
        json.dumps({"ok": False, "present": True, "failures": [{"why": "AUDIT_PROBE", "page": 2}]}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(aux_work)])
    aux_res = read(aux_work / "result.json") if (aux_work / "result.json").exists() else {}
    aux_guard_code, aux_guard_payload, _ = call([
        str(ROOT / "scripts" / "contract_guard.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"),
        "--result", str(aux_work / "result.json"),
    ])
    aux_detail = aux_res.get("status_detail") or {}
    aux_audit = {f.get("code") for f in (aux_res.get("audit_failures") or [])}
    aux_warnings = {w.get("code") for w in (aux_res.get("warnings") or [])}
    checks["aux_trace_audit_warning_ok"] = (
        aux_res.get("status") == "ok"
        and aux_detail.get("delivery_status") == "ok"
        and aux_detail.get("audit_status") == "warnings"
        and not aux_detail.get("blocking_codes")
        and "EDIT_TRACE_FAILED" in aux_audit
        and "EDIT_TRACE_FAILED" in aux_warnings
        and aux_guard_code == 0 and bool(aux_guard_payload.get("ok"))
    )

    # 2d) 真实交付硬缺陷：内容锚点缺失、必需编辑全失败、实际溢出、缺页分别 partial/failed。
    content_work = base / "hard_content_missing"
    shutil.copytree(source_work, content_work)
    content_plan = read(content_work / "page_plan.json")
    if content_plan.get("pages"):
        content_plan["pages"][1]["anchor_ids"] = []
    (content_work / "page_plan.json").write_text(json.dumps(content_plan, ensure_ascii=False, indent=2), encoding="utf-8")
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(content_work)])
    content_res = read(content_work / "result.json") if (content_work / "result.json").exists() else {}
    checks["true_content_missing_partial"] = (
        content_res.get("status") == "partial"
        and "PAGE_UNBOUND" in (content_res.get("status_detail") or {}).get("blocking_codes", [])
    )

    edit_fail_work = base / "hard_required_edits_failed"
    shutil.copytree(source_work, edit_fail_work)
    (edit_fail_work / "edit_apply_summary.json").write_text(
        json.dumps({
            "requested": 2,
            "applied": 0,
            "required_requested": 2,
            "required_applied": 0,
            "rejected": [
                {"page": 2, "op": "retitle", "reason": "TITLE_SHAPE_MISSING", "required": True},
                {"page": 1, "op": "set_notes", "reason": "NOTES_WRITE_FAILED", "required": True},
            ],
            "returncode": 0,
        }, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(edit_fail_work)])
    edit_fail_res = read(edit_fail_work / "result.json") if (edit_fail_work / "result.json").exists() else {}
    ef_guard_code, ef_guard_payload, _ = call([
        str(ROOT / "scripts" / "contract_guard.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"),
        "--result", str(edit_fail_work / "result.json"),
    ])
    checks["true_required_edits_failed_partial"] = (
        edit_fail_res.get("status") == "partial"
        and "EDIT_REQUIRED_FAILED" in (edit_fail_res.get("status_detail") or {}).get("blocking_codes", [])
        and ef_guard_code == 0 and bool(ef_guard_payload.get("ok"))
    )

    # 2d-2) 只有可选编辑被拒：有效 deck 仍 ok，只记 warnings/audit_failures/edits_rejected。
    opt_work = base / "optional_edit_rejected"
    shutil.copytree(source_work, opt_work)
    (opt_work / "edit_apply_summary.json").write_text(
        json.dumps({
            "requested": 1, "applied": 0,
            "required_requested": 0, "required_applied": 0,
            "rejected": [{"page": 2, "op": "retitle", "reason": "UNSUPPORTED_TRANSLATION", "required": False}],
            "returncode": 0,
        }, ensure_ascii=False, indent=2), encoding="utf-8",
    )
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(opt_work)])
    opt_res = read(opt_work / "result.json") if (opt_work / "result.json").exists() else {}
    opt_detail = opt_res.get("status_detail") or {}
    checks["optional_edit_rejected_ok"] = (
        opt_res.get("status") == "ok"
        and opt_detail.get("delivery_status") == "ok"
        and not opt_detail.get("blocking_codes")
        and "EDIT_OPTIONAL_REJECTED" in {w.get("code") for w in (opt_res.get("warnings") or [])}
        and len((read(opt_work / "edit_apply_summary.json").get("rejected") or [])) == 1
        and "EDIT_REQUIRED_FAILED" not in {f.get("code") for f in (opt_res.get("failures") or [])}
    )

    overflow_work = base / "hard_real_overflow"
    shutil.copytree(source_work, overflow_work)
    fit_probe = read(overflow_work / "fit_report.json")
    fit_probe.setdefault("summary", {})["overflow_pages"] = [2]
    if fit_probe.get("pages"):
        fit_probe["pages"][1]["overflow"] = True
    (overflow_work / "fit_report.json").write_text(json.dumps(fit_probe, ensure_ascii=False, indent=2), encoding="utf-8")
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(overflow_work)])
    overflow_res = read(overflow_work / "result.json") if (overflow_work / "result.json").exists() else {}
    checks["true_layout_overflow_partial"] = (
        overflow_res.get("status") == "partial"
        and "TEXT_OVERFLOW" in (overflow_res.get("status_detail") or {}).get("blocking_codes", [])
    )

    missing_page_work = base / "hard_missing_page"
    shutil.copytree(source_work, missing_page_work)
    mprs = Presentation(str(missing_page_work / "deck.pptx"))
    if len(mprs.slides) > 1:
        sld = mprs.slides._sldIdLst[-1]
        r_id = sld.rId
        mprs.slides._sldIdLst.remove(sld)
        mprs.part.drop_rel(r_id)
        mprs.save(str(missing_page_work / "deck.pptx"))
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / "case_exp_12p.json"), "--work", str(missing_page_work)])
    missing_page_res = read(missing_page_work / "result.json") if (missing_page_work / "result.json").exists() else {}
    checks["true_missing_page_partial"] = (
        missing_page_res.get("status") == "partial"
        and "PAGE_COUNT_PLAN_VARIANCE" in (missing_page_res.get("status_detail") or {}).get("blocking_codes", [])
        and missing_page_res.get("page_count") == missing_page_res.get("planned_page_count", 0) - 1
    )

    # 3) 单页样式改动：diff 必须含 style 指纹明细，非目标页哈希与 slide XML 字节不变。
    style_work = base / "style_diff"
    shutil.copytree(source_work, style_work)
    prs = Presentation(str(style_work / "deck.pptx"))
    target_slide = prs.slides[1]
    tshape = next((s for s in target_slide.shapes if s.name in ("T_title", "Title 1") and s.has_text_frame), None)
    if tshape is None:
        tshape = next((s for s in target_slide.shapes if s.has_text_frame), None)
    if tshape is not None:
        for p in tshape.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(31)
                r.font.color.rgb = RGBColor(0x12, 0x34, 0x56)
                r.font.bold = True
    prs.save(str(style_work / "deck.pptx"))
    versions_before = len(read(style_work / "history.json").get("versions", []))
    call([str(ROOT / "scripts" / "deck_state.py"), "record", "--pptx", str(style_work / "deck.pptx"), "--work", str(style_work), "--label", "style probe"])
    versions_after = len(read(style_work / "history.json").get("versions", []))
    diff_path = style_work / ("diff_v%d_v%d.json" % (versions_before, versions_after))
    if diff_path.exists():
        diff_path.unlink()
    code_diff, diff_payload, _ = call([str(ROOT / "scripts" / "page_diff.py"), "--work", str(style_work), "--from", str(versions_before), "--to", str(versions_after)])
    code_iso, iso_payload, _ = call([str(ROOT / "scripts" / "page_diff.py"), "--work", str(style_work), "--from", str(versions_before), "--to", str(versions_after), "--isolation", "2"])
    diff_report = read(diff_path) if diff_path.exists() else {}
    target_style = {}
    for det in diff_report.get("details", []):
        if det.get("page") == 2:
            target_style = (det.get("fields") or {}).get("style") or {}
    iso_report = read(style_work / ("isolation_v%d_v%d.json" % (versions_before, versions_after))) if (style_work / ("isolation_v%d_v%d.json" % (versions_before, versions_after))).exists() else {}
    checks["style_diff_fingerprint_and_isolation"] = (
        code_diff == 0 and code_iso == 0 and bool(iso_payload.get("ok"))
        and bool(target_style)
        and any("font_sizes" in (v.get("delta") or {}) for v in target_style.values())
        and iso_report.get("non_target_structure_changed") == []
        and iso_report.get("non_target_bytes_changed") == []
    )

    # 4) 上下标观测：PDF 含 <sub>/<sup> 时记 scripts 与 LIMITS 说明。
    sup_dir = base / "scripts_probe"
    sup_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page(width=600, height=800)
    page.insert_htmlbox(pymupdf.Rect(50, 50, 550, 200), "<p>Water H<sub>2</sub>O and energy x<sup>2</sup> = 4 for test.</p>")
    doc.save(str(sup_dir / "paper.pdf"))
    doc.close()
    sup_case = dict(no_text_case)
    sup_case["case_id"] = "edge_scripts"
    sup_case["paper"] = "paper.pdf"
    (sup_dir / "case.json").write_text(json.dumps(sup_case, ensure_ascii=False, indent=2), encoding="utf-8")
    call([str(ROOT / "scripts" / "material_index.py"), "--case", str(sup_dir / "case.json"), "--work", str(sup_dir / "work")])
    sidx = read(sup_dir / "work" / "paper_index.json") if (sup_dir / "work" / "paper_index.json").exists() else {}
    scripts = sidx.get("scripts") or []
    checks["scripts_observed_and_limited"] = (
        any(s.get("superscript") for s in scripts) and any(s.get("subscript") for s in scripts)
        and any(str(x).startswith("SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT") for x in (sidx.get("limits") or []))
    )

    # 5) 合并单元格表：边界线中断必须记 TABLE_UNSUPPORTED，不生成伪表。
    tbl_dir = base / "merged_table"
    tbl_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page(width=520, height=700)
    page.insert_text((60, 70), "Table 1 Merged cell probe 2026", fontsize=13)
    x0, x1, y0, y1 = 60, 460, 100, 175
    for y in (100, 125, 150, 175):
        page.draw_line((x0, y), (x1, y), width=1)
    for x in (60, 260, 460):
        page.draw_line((x, y0), (x, y1), width=1)
    # 抹掉一段内部竖线（模拟合并单元格），其余表体文字保持可抽取
    page.draw_rect(pymupdf.Rect(256, 128, 264, 172), fill=(1, 1, 1), color=None)
    page.insert_text((70, 120), "A 12.3 mg/L", fontsize=10)
    page.insert_text((270, 120), "B 18.7 mg/L", fontsize=10)
    page.insert_text((70, 145), "merged row 12.4 mg/L", fontsize=10)
    page.insert_text((70, 168), "C 9.8 mg/L", fontsize=10)
    doc.save(str(tbl_dir / "paper.pdf"))
    doc.close()
    tbl_case = dict(no_text_case)
    tbl_case["case_id"] = "edge_merged_table"
    tbl_case["paper"] = "paper.pdf"
    (tbl_dir / "case.json").write_text(json.dumps(tbl_case, ensure_ascii=False, indent=2), encoding="utf-8")
    call([str(ROOT / "scripts" / "material_index.py"), "--case", str(tbl_dir / "case.json"), "--work", str(tbl_dir / "work")])
    tidx = read(tbl_dir / "work" / "paper_index.json") if (tbl_dir / "work" / "paper_index.json").exists() else {}
    crops = [t for t in tidx.get("tables", []) if t.get("table_mode") == "image_crop"]
    crop_ok = bool(crops) and all(
        t.get("asset") and (tbl_dir / "work" / t["asset"]).exists()
        and t.get("asset_sha256") and t.get("source_page") == 1 and t.get("caption")
        and t.get("bbox") and t.get("crop_scope")
        for t in crops
    )
    checks["merged_table_image_crop_not_blocked"] = (
        crop_ok
        and "TABLE_CROP_AS_IMAGE" in (tidx.get("limits") or [])
        and not any(f.get("code") == "TABLE_UNSUPPORTED" for f in (tidx.get("failures") or []))
        and not any(t.get("kind") == "table_unsupported" for t in tidx.get("tables", []))
    )
    return {"case": "extended_boundary_checks", "checks": checks, "summary": {"work": str(base)}, "stderr": ""}


def starting_deck_edits_check(fixtures, out):
    """显式 apply_edits=true 导入 + 3 条 edits：编辑正常执行并记录 edit_log；compress 可补文本框。"""
    from pptx import Presentation

    base = out / "starting_deck_edits"
    base.mkdir(parents=True, exist_ok=True)
    deck = base / "starting_deck_no_body_4p.pptx"
    prs = Presentation(str(fixtures / "starting_deck" / "bad_deck_8p.pptx"))
    while len(prs.slides) > 4:
        sld = prs.slides._sldIdLst[-1]
        r_id = sld.rId
        prs.slides._sldIdLst.remove(sld)
        prs.part.drop_rel(r_id)
    for idx, slide in enumerate(prs.slides, start=1):
        if idx == 2:
            for shape in slide.shapes:
                if shape.name == "T_body":
                    shape.name = "T_body_source"
    prs.save(str(deck))

    case = read(fixtures / "cases" / "case_starting_deck_8p.json")
    case["case_id"] = "case_starting_deck_edits_4p"
    case["starting_deck"] = str(deck)
    case["apply_edits"] = True
    case["deck"]["max_pages"] = 4
    case["deck"]["target_pages"] = 4
    case["deck"]["time_minutes"] = 4
    case["edits"] = [
        {"op": "set_notes", "page": 1, "transition": "导入后先说明版式沿用原 deck。", "emphasis": "编辑只动目标页。", "backup": "证据见 import_report。"},
        {"op": "retitle", "page": 2, "text": "材料与方法（导入后编辑）"},
        {"op": "compress", "page": 2, "max_chars": 60, "max_bullets": 3},
    ]
    case_path = base / "case_starting_deck_edits_4p.json"
    case_path.write_text(json.dumps(case, ensure_ascii=False, indent=2), encoding="utf-8")

    work = base / "work"
    if work.exists():
        shutil.rmtree(work)
    code, payload, err = call([str(PIPE), "--case", str(case_path), "--work", str(work)])
    result = read(work / "result.json") if (work / "result.json").exists() else {}
    applied = (result.get("edit_apply") or {}).get("applied")
    rejected = (result.get("edit_apply") or {}).get("rejected") or []
    checks = {
        "one_click_ran": code == 0 and bool(payload.get("guard")),
        "status_ok": result.get("status") == "ok",
        "three_edits_applied": applied == 3 and not rejected,
        "version_two": result.get("version") == 2,
        "edit_log_recorded": len(result.get("edit_log", [])) >= 3 and bool((result.get("edit_log_summary") or {}).get("pass")),
        "compress_fallback": any(e.get("op") == "compress" and e.get("shape") == "T_body_fallback" for e in result.get("edit_log", [])),
        "pdf_present": bool(result.get("pdf_path")),
        "page_count_source_pptx": result.get("page_count_source") == "pptx" and result.get("page_count") == 4,
        "history_audit_ok": bool((result.get("history_audit") or {}).get("chain_ok")),
        "trace_shape_isolation_ok": bool((result.get("edit_trace") or {}).get("shape_isolation_ok")),
        "export_checks_explicit": all((result.get("export") or {}).get("checks", {}).get(k) is True for k in ("page_count", "fonts", "images", "bounds")),
    }
    return {"case": "starting_deck_edits_4p", "checks": checks, "summary": payload, "stderr": err}


def starting_deck_12p_check(fixtures, out):
    """12 页 deck：edits 非空且未写 apply_edits 时默认执行 3/3；显式 true 兼容；空 edits 只导入且 status=ok。"""
    base = out / "starting_deck_12p"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True, exist_ok=True)
    src_case = read(fixtures / "cases" / "case_starting_deck_12p.json")
    src_case.pop("apply_edits", None)

    # 回归：case 含 edits 但未写 apply_edits，必须默认执行并留痕，不得漏掉编辑任务。
    default_case = dict(src_case)
    assert len(default_case.get("edits") or []) == 3
    default_path = base / "case_starting_deck_12p_default_edits.json"
    default_path.write_text(json.dumps(default_case, ensure_ascii=False, indent=2), encoding="utf-8")
    work = base / "default_edits"
    code, payload, err = call([str(PIPE), "--case", str(default_path), "--work", str(work), "--profile", "group_meeting"])
    result = read(work / "result.json") if (work / "result.json").exists() else {}
    diff = result.get("page_diff")
    diff_report = read(diff) if diff and Path(diff).exists() else {}
    default_checks = {
        "default_returncode_ok": code == 0 and bool(payload.get("guard")),
        "default_status_ok": result.get("status") == "ok",
        "default_pages_12": result.get("page_count") == 12 and result.get("planned_page_count") == 12
        and result.get("pdf_page_count") == 12
        and result.get("page_count_source") == "pptx",
        "default_edits_3_of_3": (result.get("edit_apply") or {}).get("applied") == 3
        and not (result.get("edit_apply") or {}).get("rejected"),
        "default_version_two": result.get("version") == 2,
        "default_edit_log_rows": len(result.get("edit_log", [])) == 3,
        "default_export_ok": bool(result.get("export_ok")),
        "default_page_diff_present": bool(diff_report) and diff_report.get("pages_from") == 12 and diff_report.get("pages_to") == 12,
        "default_page_gold_pass": bool((result.get("page_gold") or {}).get("pass")),
        "default_page_gold_rate_1": (result.get("page_gold") or {}).get("pass_rate") == 1.0,
        "default_history_audit_ok": bool((result.get("history_audit") or {}).get("chain_ok")),
        "default_history_two_versions": len((result.get("history_audit") or {}).get("page_hash_chain") or []) == 2,
        "default_trace_ok": bool((result.get("edit_trace") or {}).get("ok"))
        and bool((result.get("edit_trace") or {}).get("shape_isolation_ok")),
        "default_export_checks_all": all((result.get("export") or {}).get("checks", {}).get(k) is True for k in ("page_count", "fonts", "images", "bounds")),
        "default_chart_audit_exposed": (result.get("chart_audit") or {}).get("all_four_checks_pass") is True,
    }

    # 兼容显式 apply_edits=true。
    edited_case = dict(src_case)
    edited_case["apply_edits"] = True
    case_path = base / "case_starting_deck_12p_apply.json"
    case_path.write_text(json.dumps(edited_case, ensure_ascii=False, indent=2), encoding="utf-8")
    work2 = base / "edited"
    code2, payload2, err2 = call([str(PIPE), "--case", str(case_path), "--work", str(work2), "--profile", "group_meeting"])
    result2 = read(work2 / "result.json") if (work2 / "result.json").exists() else {}
    diff2 = result2.get("page_diff")
    diff_report2 = read(diff2) if diff2 and Path(diff2).exists() else {}

    retitle_style = {}
    try:
        from pptx import Presentation

        pptx2 = Path(str(result2.get("pptx_path") or (work2 / "deck.pptx")))
        if not pptx2.is_absolute():
            pptx2 = (work2 / pptx2).resolve()
        prs_style = Presentation(str(pptx2))

        def _title_run_style(slide):
            for shp in slide.shapes:
                if shp.name in ("Title 1", "Title 2", "T_title", "T_title_fallback") and getattr(shp, "has_text_frame", False):
                    para = shp.text_frame.paragraphs[0]
                    if para.runs:
                        run = para.runs[0]
                        return {
                            "text": shp.text_frame.text.strip(),
                            "bold": run.font.bold,
                            "size": run.font.size.pt if run.font.size else None,
                            "name": run.font.name,
                        }
            return {}

        s1 = _title_run_style(prs_style.slides[0])
        s2 = _title_run_style(prs_style.slides[1])
        s3 = _title_run_style(prs_style.slides[2])
        retitle_style = {"page1": s1, "page2": s2, "page3": s3}
        retitle_style_ok = bool(
            s2.get("text") == "研究背景与问题（组会版）"
            and s2.get("bold") is True
            and s1.get("bold") is True
            and s2.get("bold") == s1.get("bold")
            and s2.get("name") == s1.get("name")
            and s2.get("size") == s1.get("size")
            and s2.get("bold") == s3.get("bold")
            and s2.get("name") == s3.get("name")
        )
    except Exception as exc:
        retitle_style = {"error": str(exc)[:160]}
        retitle_style_ok = False
    edit_checks = {
        "edit_returncode_ok": code2 == 0 and bool(payload2.get("guard")),
        "edit_status_ok": result2.get("status") == "ok",
        "edit_pages_12": result2.get("page_count") == 12 and result2.get("planned_page_count") == 12
        and result2.get("pdf_page_count") == 12
        and result2.get("page_count_source") == "pptx",
        "edits_3_of_3": (result2.get("edit_apply") or {}).get("applied") == 3
        and not (result2.get("edit_apply") or {}).get("rejected"),
        "edit_version_two": result2.get("version") == 2,
        "edit_log_rows": len(result2.get("edit_log", [])) == 3,
        "export_ok": bool(result2.get("export_ok")),
        "page_diff_present": bool(diff_report2) and diff_report2.get("pages_from") == 12 and diff_report2.get("pages_to") == 12,
        "retitle_title_weight_preserved": retitle_style_ok,
    }

    # edits 为空列表：正常导入，不报错、不降级。
    empty_case = dict(src_case)
    empty_case["edits"] = []
    empty_path = base / "case_starting_deck_12p_empty_edits.json"
    empty_path.write_text(json.dumps(empty_case, ensure_ascii=False, indent=2), encoding="utf-8")
    empty_work = base / "empty_edits"
    code3, payload3, err3 = call([str(PIPE), "--case", str(empty_path), "--work", str(empty_work), "--profile", "group_meeting"])
    result3 = read(empty_work / "result.json") if (empty_work / "result.json").exists() else {}
    empty_checks = {
        "empty_returncode_ok": code3 == 0 and bool(payload3.get("guard")),
        "empty_status_ok": result3.get("status") == "ok",
        "empty_pages_12": result3.get("page_count") == 12 and result3.get("planned_page_count") == 12
        and result3.get("page_count_source") == "pptx",
        "empty_no_edits": (result3.get("edit_apply") or {}).get("applied") == 0 and result3.get("version") == 1,
        "empty_limit_named": "STARTING_DECK_IMPORT_ONLY" in (result3.get("limits") or []),
        "empty_content_pass": bool((result3.get("import") or {}).get("content_signature_pass")),
    }
    checks = {**default_checks, **edit_checks, **empty_checks}
    return {"case": "starting_deck_12p", "checks": checks, "summary": payload, "edit_summary": payload2, "empty_summary": payload3, "stderr": err + err2 + err3}


def starting_deck_1p_check(fixtures, out):
    """1 页 deck：空 edits 正常导入 status=ok；未写 apply_edits 的越界编辑默认执行并只记 EDIT_OPS_REJECTED，不降级。"""
    base = out / "starting_deck_1p"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True, exist_ok=True)
    src_case = read(fixtures / "cases" / "case_starting_deck_1p.json")

    empty_case = dict(src_case)
    empty_case["edits"] = []
    empty_case.pop("apply_edits", None)
    empty_path = base / "case_starting_deck_1p_empty.json"
    empty_path.write_text(json.dumps(empty_case, ensure_ascii=False, indent=2), encoding="utf-8")
    import_only = base / "import_only"
    code, payload, err = call([str(PIPE), "--case", str(empty_path), "--work", str(import_only), "--profile", "group_meeting"])
    result = read(import_only / "result.json") if (import_only / "result.json").exists() else {}
    import_checks = {
        "import_returncode_ok": code == 0,
        "import_status_ok": result.get("status") == "ok",
        "import_pages_1": result.get("page_count") == 1 and result.get("planned_page_count") == 1
        and result.get("page_count_source") == "pptx",
        "import_no_edits": result.get("version") == 1 and (result.get("edit_apply") or {}).get("applied") == 0,
        "import_limit_named": "STARTING_DECK_IMPORT_ONLY" in (result.get("limits") or []),
    }

    # 默认执行：不写 apply_edits，edits 中的越界指令仍触发编辑并记录拒绝，但主状态保持 ok。
    edited_case = dict(src_case)
    edited_case.pop("apply_edits", None)
    edited_case["edits"] = [{"op": "retitle", "page": 2, "text": "不存在的第二页"}]
    case_path = base / "case_starting_deck_1p_default_edits.json"
    case_path.write_text(json.dumps(edited_case, ensure_ascii=False, indent=2), encoding="utf-8")
    work = base / "attempt_edit"
    code2, payload2, err2 = call([str(PIPE), "--case", str(case_path), "--work", str(work), "--profile", "group_meeting"])
    result2 = read(work / "result.json") if (work / "result.json").exists() else {}
    codes = {f.get("code") for f in result2.get("failures", [])}
    edit_checks = {
        "edit_returncode_ok": code2 == 0,
        "edit_status_ok_not_partial": result2.get("status") == "ok",
        "edit_pages_1": result2.get("page_count") == 1 and result2.get("planned_page_count") == 1
        and result2.get("page_count_source") == "pptx",
        "edit_rejected_recorded": (result2.get("edit_apply") or {}).get("requested") == 1
        and (result2.get("edit_apply") or {}).get("applied") == 0
        and len((result2.get("edit_apply") or {}).get("rejected") or []) == 1
        and (result2.get("edit_apply") or {}).get("no_op") is True,
        "edit_rejected_named": "EDIT_OPS_REJECTED" in codes and "EDIT_OPS_REJECTED" in (result2.get("limits") or []),
    }
    checks = {**import_checks, **edit_checks}
    return {"case": "starting_deck_1p", "checks": checks, "summary": payload, "edit_summary": payload2, "stderr": err + err2}


def manual_baseline_check(fixtures, out, case_path, work):
    """手工编辑基线对照：朴素改文本 vs Skill 快照/隔离/金标准/导出证据。"""
    base = out / "manual_baseline"
    if base.exists():
        shutil.rmtree(base)
    code, payload, err = call([
        str(ROOT / "scripts" / "baseline_compare.py"),
        "--case", str(case_path),
        "--work", str(work),
        "--baseline", str(base),
    ])
    gain_path = base / "gain_report.json"
    gain = read(gain_path) if gain_path.exists() else {}
    before, after = gain.get("before") or {}, gain.get("after") or {}
    checks = {
        "baseline_returncode_ok": code == 0,
        "gain_report_written": gain_path.exists(),
        "manual_baseline_pptx": (base / "manual_baseline.pptx").exists(),
        "baseline_raw_written": (base / "manual_baseline_raw.json").exists(),
        "baseline_has_no_versions": before.get("版本快照层数") == 0 and before.get("edit_log行数") == 0,
        "baseline_no_isolation": before.get("形状级隔离通过") is False,
        "baseline_manual_applied": (before.get("手工编辑生效数") or 0) >= 3,
        "skill_has_versions": (after.get("版本快照层数") or 0) >= 2,
        "skill_has_edit_log": (after.get("edit_log行数") or 0) == 3,
        "skill_isolation_true": after.get("形状级隔离通过") is True,
        "skill_gold_rate_1": after.get("页级金标准通过率") == 1.0,
        "skill_export_all": (after.get("导出检查通过率") == 1.0),
        "mode_named": gain.get("mode") == "starting_deck_manual_edit_baseline",
    }
    return {"case": "manual_baseline_compare", "checks": checks, "summary": {"before": before, "after": after}, "stderr": err}


def chart_four_checks_case(fixtures, out):
    """图表四件套：缺单位拒绝 UNIT_MISSING；显式单位插入成功并四项检查全真。"""
    base = out / "chart_four_checks"
    if base.exists():
        shutil.rmtree(base)
    case_path = fixtures / "cases" / "case_exp_12p.json"
    auto_work = base / "auto_default"
    code_auto, payload_auto, err_auto = call([str(PIPE), "--case", str(case_path), "--work", str(auto_work), "--profile", "group_meeting", "--skip-pdf"])
    auto_result = read(auto_work / "result.json") if (auto_work / "result.json").exists() else {}

    # Explicit insert_chart checks start from a deck with no auto-inserted chart,
    # so fig:3 is still unused and can be inserted exactly once.
    case_no_auto = read(case_path)
    case_no_auto["edits"] = []
    case_no_auto_path = base / "case_exp_12p_no_auto.json"
    case_no_auto_path.write_text(json.dumps(case_no_auto, ensure_ascii=False, indent=2), encoding="utf-8")
    code, payload, err = call([str(PIPE), "--case", str(case_no_auto_path), "--work", str(base), "--profile", "group_meeting", "--skip-pdf"])
    ops_missing = base / "ops_missing_unit.json"
    ops_missing.write_text(json.dumps([{"op": "insert_chart", "page": 2, "anchor": "fig:1", "unit": ""}], ensure_ascii=False), encoding="utf-8")
    rc1, miss, err1 = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(base), "--ops", str(ops_missing)])
    ops_ok = base / "ops_ok.json"
    ops_ok.write_text(json.dumps([{"op": "insert_chart", "page": 2, "anchor": "fig:3", "unit": "%"}], ensure_ascii=False), encoding="utf-8")
    rc2, okp, err2 = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(base), "--ops", str(ops_ok)])
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(case_no_auto_path), "--work", str(base)])
    result = read(base / "result.json") if (base / "result.json").exists() else {}
    chart_log = read(base / "chart_check.json") if (base / "chart_check.json").exists() else []
    entry = chart_log[0] if chart_log else {}
    checks_map = entry.get("checks") or {}
    checks = {
        "pipeline_ok": code == 0 and code_auto == 0,
        "default_ops_all_applied": auto_result.get("edits_requested") == 3
        and auto_result.get("edits_applied") == 3
        and auto_result.get("edits_rejected") == 0
        and "EDIT_OPS_REJECTED" not in (auto_result.get("limits") or []),
        "missing_unit_rejected": bool(miss.get("rejected")) and miss["rejected"][0].get("reason") == "UNIT_MISSING",
        "ok_insert_applied": bool(okp.get("applied")) and not okp.get("rejected"),
        "chart_log_written": len(chart_log) == 1,
        "four_checks_all_true": all(checks_map.get(k) is True for k in ("anchor_exists", "asset_exists", "number_unique", "unit_present", "citation_ok")),
        "chart_audit_all_four": bool((result.get("chart_audit") or {}).get("all_four_checks_pass")),
        "chart_audit_count_one": (result.get("chart_audit") or {}).get("count") == 1,
        "caption_has_unit_and_source": "单位：%" in (entry.get("caption") or "") and "页" in (entry.get("caption") or ""),
    }
    return {"case": "chart_four_checks", "checks": checks, "summary": {"auto": auto_result.get("edit_apply"), "miss": miss, "ok": okp},
            "stderr": err_auto + err + err1 + err2}


def page_gold_negative_check(fixtures, out, work):
    """页级金标准失败分支：故意写错期望时报告必须判失败并给出逐项失败。"""
    tmp = out / "page_gold_negative"
    if tmp.exists():
        shutil.rmtree(tmp)
    (tmp / "snapshots").mkdir(parents=True)
    for rel in ("deck_snapshot.json", "page_plan.json", "snapshots/state_v1.json"):
        src = work / rel
        if src.exists():
            shutil.copyfile(src, tmp / rel)
    case = read(fixtures / "cases" / "case_starting_deck_12p.json")
    case["page_gold"]["pages"][1]["title_contains"] = ["不存在的标题"]
    case["page_gold"]["pages"][2]["max_chars"] = 5
    case_path = tmp / "case_bad_gold.json"
    case_path.write_text(json.dumps(case, ensure_ascii=False, indent=2), encoding="utf-8")
    code, payload, err = call([str(ROOT / "scripts" / "page_gold_check.py"), "--case", str(case_path), "--work", str(tmp)])
    report = read(tmp / "page_gold_report.json") if (tmp / "page_gold_report.json").exists() else {}
    fails = report.get("failures") or []
    checks = {
        "negative_returncode_nonzero": code == 1,
        "negative_pass_false": report.get("pass") is False,
        "negative_failures_named": any(f.get("page") == 2 and f.get("check") == "title_contains" for f in fails)
        and any(f.get("page") == 3 and f.get("check") == "max_chars" for f in fails),
        "negative_pass_rate_lt_1": (report.get("pass_rate") or 1) < 1.0,
    }
    return {"case": "page_gold_negative", "checks": checks, "summary": payload, "stderr": err}


def ensure_fixtures(fixtures):
    """夹具缺失时自动调用 make_fixtures.py 生成；任何失败都返回明确错误，不抛 traceback。"""
    required = [
        fixtures / "cases" / "case_exp_12p.json",
        fixtures / "cases" / "case_starting_deck_12p.json",
        fixtures / "starting_deck" / "bad_deck_12p.pptx",
        fixtures / "starting_deck" / "bad_deck_1p.pptx",
        fixtures / "template.pptx",
    ]
    if all(p.exists() for p in required):
        return True, {"fixtures": str(fixtures), "generated": False}
    maker = ROOT / "selftest" / "make_fixtures.py"
    if not maker.exists():
        return False, {"code": "FIXTURES_MISSING", "detail": "缺少自测夹具且找不到 selftest/make_fixtures.py", "fixtures": str(fixtures)}
    try:
        proc = subprocess.run([sys.executable, str(maker), "--out", str(fixtures)], capture_output=True, text=True, encoding="utf-8")
    except Exception as exc:  # noqa: BLE001
        return False, {"code": "FIXTURES_GENERATE_FAILED", "detail": "调用 make_fixtures.py 失败：%s" % exc, "fixtures": str(fixtures)}
    if proc.returncode != 0:
        detail = ((proc.stderr or "") + "\n" + (proc.stdout or "")).strip()[-500:]
        return False, {"code": "FIXTURES_GENERATE_FAILED", "detail": detail or ("make_fixtures.py rc=%d" % proc.returncode), "fixtures": str(fixtures)}
    missing = [str(p) for p in required if not p.exists()]
    if missing:
        return False, {"code": "FIXTURES_INCOMPLETE", "detail": "生成后仍缺关键夹具：%s" % "，".join(missing), "fixtures": str(fixtures)}
    return True, {"fixtures": str(fixtures), "generated": True}


def v0713_regressions_check(fixtures, out):
    """v0.7.13 回归：输入别名与默认入口、CLI PDF 后端链、复杂表裁剪、通用翻译、字符串 NL 编辑、受众调整与必需编辑口径。"""
    import hashlib
    import os
    import re
    import shutil
    base = out / "v0713_regressions"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True, exist_ok=True)
    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    src_case_path = fixtures / "cases" / "case_exp_12p.json"
    src_case = read(src_case_path)
    checks = {}

    def run_proc(args, extra_env=None):
        e = dict(env)
        if extra_env:
            e.update(extra_env)
        return subprocess.run([sys.executable] + args, capture_output=True, text=True, encoding="utf-8", env=e)

    def page_texts(pptx_path, page_no):
        from pptx import Presentation
        prs = Presentation(str(pptx_path))
        slide = prs.slides[page_no - 1]
        title = ""
        bullets = []
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            if sh.name.startswith("Title"):
                title = sh.text_frame.text
            elif "Content" in sh.name or "T_body" in sh.name:
                bullets = [p.text for p in sh.text_frame.paragraphs if p.text.strip()]
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        return title, bullets, notes

    # 1) material_path/template_pptx 别名 + 相对嵌套 input 路径
    case_dir = base / "alias_case"
    nested = case_dir / "input" / "nested"
    nested.mkdir(parents=True, exist_ok=True)
    shutil.copy2(fixtures / "papers" / "experimental.pdf", nested / "material.pdf")
    shutil.copy2(fixtures / "template.pptx", case_dir / "tpl.pptx")
    alias_case = dict(src_case)
    for k in ("paper", "material", "template"):
        alias_case.pop(k, None)
    alias_case["case_id"] = "v0713_alias"
    alias_case["material_path"] = "input/nested/material.pdf"
    alias_case["template_pptx"] = "tpl.pptx"
    alias_case_path = case_dir / "case.json"
    alias_case_path.write_text(json.dumps(alias_case, ensure_ascii=False, indent=2), encoding="utf-8")
    alias_work = base / "alias_work"
    proc_alias = run_proc([
        str(PIPE), "--case", str(alias_case_path), "--work", str(alias_work), "--skip-pdf",
    ])
    alias_res = read(alias_work / "result.json") if (alias_work / "result.json").exists() else {}
    alias_index = read(alias_work / "paper_index.json") if (alias_work / "paper_index.json").exists() else {}
    checks["input_alias_relative_paths"] = bool(
        proc_alias.returncode == 0
        and alias_res.get("status") == "ok"
        and alias_res.get("page_count") == alias_res.get("planned_page_count")
        and str(alias_index.get("paper", {}).get("path", "")).endswith("input/nested/material.pdf")
        and (alias_work / "deck.pptx").exists()
    )

    # 2) 无 --case 默认入口探测（用环境变量指定临时 input 目录，等价 /input/case.json 入口）
    default_work = base / "default_work"
    default_out = base / "default_out"
    proc_default = run_proc(
        [str(PIPE), "--work", str(default_work), "--output", str(default_out), "--skip-pdf"],
        {"ACADEMIC_DECK_INPUT_DIR": str(case_dir)},
    )
    default_res = read(default_out / "result.json") if (default_out / "result.json").exists() else {}
    checks["default_input_discovery"] = bool(
        proc_default.returncode == 0
        and default_res.get("status") == "ok"
        and (default_out / "deck.pptx").exists()
        and (default_out / "result.json").exists()
        and (default_out / "paper_index.json").exists()
    )
    empty_input = base / "empty_input"
    empty_input.mkdir(parents=True, exist_ok=True)
    proc_empty = run_proc(
        [str(PIPE), "--work", str(base / "empty_work"), "--skip-pdf"],
        {"ACADEMIC_DECK_INPUT_DIR": str(empty_input)},
    )
    empty_text = (proc_empty.stdout or "") + "\n" + (proc_empty.stderr or "")
    checks["missing_case_structured_failure"] = bool(
        proc_empty.returncode != 0
        and "Traceback" not in empty_text
        and "CASE_NOT_FOUND" in empty_text
        and (base / "empty_work" / "result.json").exists()
    )

    # 3) 模拟禁用 pymupdf：pdftotext/pdfinfo/pdftoppm/pdfimages 工具链仍产出索引与有效 deck
    cli_work = base / "cli_work"
    proc_cli = run_proc(
        [str(PIPE), "--case", str(src_case_path), "--work", str(cli_work), "--skip-pdf"],
        {"ADE_DISABLE_PYMUPDF": "1"},
    )
    cli_res = read(cli_work / "result.json") if (cli_work / "result.json").exists() else {}
    cli_index = read(cli_work / "paper_index.json") if (cli_work / "paper_index.json").exists() else {}
    cli_paper = cli_index.get("paper") or {}
    cli_bd = cli_paper.get("backend") if isinstance(cli_paper.get("backend"), dict) else (cli_paper.get("backend_detail") or cli_paper)
    cli_figs = cli_index.get("figures") or []
    cli_tabs = cli_index.get("tables") or []
    checks["pymupdf_disabled_cli_chain"] = bool(
        proc_cli.returncode == 0
        and cli_bd.get("backend") == "cli"
        and cli_bd.get("text_tool") == "pdftotext"
        and cli_bd.get("render_tool") == "pdftoppm"
        and cli_index.get("sections")
        and bool(cli_figs) and all(
            f.get("asset") and (cli_work / str(f.get("asset"))).exists()
            and (cli_work / str(f.get("asset"))).stat().st_size > 0 for f in cli_figs
        )
        and bool(cli_tabs) and all(
            (t.get("table_mode") == "native_text" and t.get("rows"))
            or (t.get("asset") and (cli_work / str(t.get("asset"))).exists()) for t in cli_tabs
        )
        and cli_res.get("status") == "ok"
        and cli_res.get("page_count") == cli_res.get("planned_page_count")
        and cli_res.get("pdf_path") == "not_generated"
        and cli_res.get("pdf_page_count") == 0
        and cli_res.get("export_unverified") is True
        and (cli_work / "deck.pptx").exists()
    )

    # 4) 仅文本工具可用（无 pdftoppm/pdfimages）：图 unavailable_no_renderer、复杂表 text_unavailable，deck 仍 ok 且字段诚实
    shim = base / "text_only_bin"
    shim.mkdir(parents=True, exist_ok=True)
    for tool in ("pdftotext", "pdfinfo"):
        found = shutil.which(tool)
        if found:
            target = shim / tool
            try:
                target.symlink_to(found)
            except OSError:
                shutil.copy2(found, target)
    nr_work = base / "no_renderer_work"
    proc_nr = run_proc(
        [str(PIPE), "--case", str(src_case_path), "--work", str(nr_work), "--skip-pdf"],
        {"ADE_DISABLE_PYMUPDF": "1", "PATH": str(shim)},
    )
    nr_res = read(nr_work / "result.json") if (nr_work / "result.json").exists() else {}
    nr_index = read(nr_work / "paper_index.json") if (nr_work / "paper_index.json").exists() else {}
    nr_figs = nr_index.get("figures") or []
    nr_tabs = nr_index.get("tables") or []
    checks["text_only_no_renderer_ok_honest"] = bool(
        proc_nr.returncode == 0
        and nr_index.get("sections")
        and nr_figs and all(
            f.get("kind") == "unavailable" and f.get("asset_status") == "unavailable_no_renderer"
            and not f.get("asset") and f.get("page") and f.get("caption") for f in nr_figs
        )
        and "FIGURES_UNAVAILABLE_NO_RENDERER" in (nr_index.get("limits") or [])
        and nr_tabs and all(
            (t.get("table_mode") == "text_unavailable" and "TABLE_TEXT_UNAVAILABLE:%s" % t.get("id") in (nr_index.get("limits") or []))
            or t.get("table_mode") == "native_text" for t in nr_tabs
        )
        and nr_res.get("status") == "ok"
        and nr_res.get("pdf_path") == "not_generated"
        and nr_res.get("pdf_page_count") == 0
        and nr_res.get("export_unverified") is True
        and (nr_work / "deck.pptx").exists()
    )

    # 5) 合并单元格表：页面裁剪证据 image_crop，有效 deck status=ok，页面确有表格图像
    import pymupdf
    mt_dir = base / "merged_table_case"
    (mt_dir / "input").mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((56, 60), "Merged Table Regression Study", fontsize=16)
    page.insert_text((56, 85), "Abstract. This study evaluates merged-cell table extraction with 12 samples and 3 dose groups.", fontsize=10)
    page.insert_text((56, 110), "1 Introduction", fontsize=12)
    page.insert_text((56, 128), "Photocatalytic materials are widely studied for pollutant degradation. The degradation efficiency reaches 92.4% within 60 min under visible light.", fontsize=10)
    page.insert_text((56, 150), "2 Methods", fontsize=12)
    page.insert_text((56, 168), "Samples were prepared at 300 C and 400 C. Table 1 lists the merged-cell measurements for 3 groups.", fontsize=10)
    page.insert_text((56, 200), "Table 1 Merged cell probe 2026", fontsize=11)
    x0, x1, y0, y1 = 60, 460, 215, 290
    for y in (215, 240, 265, 290):
        page.draw_line((x0, y), (x1, y), width=1)
    for x in (60, 260, 460):
        page.draw_line((x, y0), (x, y1), width=1)
    page.draw_rect(pymupdf.Rect(256, 243, 264, 287), fill=(1, 1, 1), color=None)
    page.insert_text((70, 230), "Group", fontsize=10)
    page.insert_text((270, 230), "Value", fontsize=10)
    page.insert_text((70, 255), "A 12.3 mg/L", fontsize=10)
    page.insert_text((270, 255), "B 18.7 mg/L", fontsize=10)
    page.insert_text((70, 280), "merged row 12.4 mg/L", fontsize=10)
    page.insert_text((56, 330), "3 Results", fontsize=12)
    page.insert_text((56, 348), "The removal rate increased from 71.5% to 98.6% as dosage rose from 0.2 to 0.5 g/L. Stability remained at 91.3% after 3 cycles.", fontsize=10)
    page.insert_text((56, 380), "4 Conclusion", fontsize=12)
    page.insert_text((56, 398), "Merged-cell tables are preserved as page crop evidence with 98.6% removal and 3 cycles.", fontsize=10)
    doc.save(str(mt_dir / "input" / "merged.pdf"))
    doc.close()
    mt_case = dict(src_case)
    for k in ("paper", "material", "template"):
        mt_case.pop(k, None)
    mt_case["case_id"] = "v0713_merged"
    mt_case["material_path"] = "input/merged.pdf"
    mt_case["template"] = str(fixtures / "template.pptx")
    mt_case["deck"] = dict(src_case.get("deck") or {})
    mt_case["deck"]["max_pages"] = 8
    mt_case["deck"]["min_evidence_pages"] = 2
    mt_case_path = mt_dir / "case.json"
    mt_case_path.write_text(json.dumps(mt_case, ensure_ascii=False, indent=2), encoding="utf-8")
    mt_work = base / "merged_table_work"
    proc_mt = run_proc([str(PIPE), "--case", str(mt_case_path), "--work", str(mt_work), "--skip-pdf"])
    mt_res = read(mt_work / "result.json") if (mt_work / "result.json").exists() else {}
    mt_index = read(mt_work / "paper_index.json") if (mt_work / "paper_index.json").exists() else {}
    mt_tables = [t for t in (mt_index.get("tables") or []) if t.get("table_mode") == "image_crop"]
    pic_hashes = {}
    try:
        from pptx import Presentation
        mprs = Presentation(str(mt_work / "deck.pptx"))
        for pidx, slide in enumerate(mprs.slides, start=1):
            hs = set()
            for shape in slide.shapes:
                try:
                    hs.add(hashlib.sha256(shape.image.blob).hexdigest())
                except Exception:
                    pass
            pic_hashes[pidx] = hs
    except Exception:
        pic_hashes = {}
    checks["merged_table_image_crop_and_ok"] = bool(
        proc_mt.returncode == 0
        and bool(mt_tables)
        and all(
            t.get("asset") and (mt_work / str(t.get("asset"))).exists()
            and t.get("asset_sha256") and t.get("bbox") and t.get("source_page")
            and any(t.get("asset_sha256") in pic_hashes.get(pidx, set()) for pidx in pic_hashes)
            for t in mt_tables
        )
        and "TABLE_CROP_AS_IMAGE" in (mt_index.get("limits") or [])
        and mt_res.get("status") == "ok"
        and mt_res.get("status_detail", {}).get("delivery_status") == "ok"
        and not mt_res.get("status_detail", {}).get("blocking_codes")
    )

    # 6) 任意中文短标题：translations.json 换英文成功、数字保持；丢数字时 NUMBER_LOST 拒绝
    baseline_work = base / "baseline_work"
    proc_base = run_proc([str(PIPE), "--case", str(src_case_path), "--work", str(baseline_work), "--skip-pdf"])
    base_ready = proc_base.returncode == 0 and (baseline_work / "deck.pptx").exists()
    trans_work = base / "trans_work"
    if trans_work.exists():
        shutil.rmtree(trans_work)
    shutil.copytree(baseline_work, trans_work)
    cn_title = "不同剂量组的炎症因子变化趋势（12 h，n=6）"
    en_title = "Trends of inflammatory factors across dose groups at 12 h (n=6)"
    ops_retitle = trans_work / "ops_retitle.json"
    ops_retitle.write_text(json.dumps([{"op": "retitle", "page": 2, "text": cn_title}], ensure_ascii=False), encoding="utf-8")
    rc_t1, pay_t1, _ = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(trans_work), "--ops", str(ops_retitle)])
    title_now, bullets_now, notes_now = page_texts(trans_work / "deck.pptx", 2)

    def _en_dummy(text):
        digits = re.findall(r"\d+(?:\.\d+)?", text or "")
        return ("English summary " + " ".join(digits)).strip()

    mapping_loss = {title_now: "Trends of inflammatory factors at 6 h (n=6)"}
    for b in bullets_now:
        mapping_loss[b] = _en_dummy(b)
    if notes_now.strip():
        mapping_loss[notes_now] = _en_dummy(notes_now)
    loss_work = base / "trans_loss_work"
    if loss_work.exists():
        shutil.rmtree(loss_work)
    shutil.copytree(trans_work, loss_work)
    (loss_work / "translations.json").write_text(json.dumps(mapping_loss, ensure_ascii=False), encoding="utf-8")
    ops_en = loss_work / "ops_en.json"
    ops_en.write_text(json.dumps([{"op": "change_language", "page": 2, "lang": "en"}], ensure_ascii=False), encoding="utf-8")
    _, pay_loss, _ = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(loss_work), "--ops", str(ops_en)])

    mapping = {title_now: en_title}
    for b in bullets_now:
        mapping[b] = _en_dummy(b)
    if notes_now.strip():
        mapping[notes_now] = _en_dummy(notes_now)
    (trans_work / "translations.json").write_text(json.dumps({"translations": mapping}, ensure_ascii=False), encoding="utf-8")
    ops_trans = trans_work / "ops_trans.json"
    ops_trans.write_text(json.dumps([{"op": "change_language", "page": 2, "lang": "en"}], ensure_ascii=False), encoding="utf-8")
    _, pay_en, _ = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(trans_work), "--ops", str(ops_trans)])
    title_after, _, _ = page_texts(trans_work / "deck.pptx", 2)
    checks["translation_arbitrary_title_numbers"] = bool(
        base_ready
        and rc_t1 == 0 and bool(pay_t1.get("applied")) and title_now == cn_title
        and not pay_loss.get("applied") and pay_loss.get("rejected")
        and str(pay_loss["rejected"][0].get("reason", "")).startswith("NUMBER_LOST")
        and bool(pay_en.get("applied")) and not pay_en.get("rejected")
        and title_after == en_title
        and "12" in title_after and "6" in title_after
    )

    # 7) 字符串 edits / 英文自然语言指令 / 低置信跳过且不影响其他编辑
    nl_case = dict(src_case)
    nl_case["case_id"] = "v0713_string_edits"
    nl_case["edits"] = [
        "retitle slide 2 to Methods Overview",
        {"page": 2, "instruction": "compress slide 2 to 80 chars max 3 bullets"},
        {"page": 4, "command": "set speaker notes for slide 4 to explain data trends"},
        {"command": "swap pages 5 and 6"},
        "please make it pop",
    ]
    nl_case_path = base / "case_nl.json"
    nl_case_path.write_text(json.dumps(nl_case, ensure_ascii=False, indent=2), encoding="utf-8")
    nl_work = base / "nl_work"
    proc_nl = run_proc([str(PIPE), "--case", str(nl_case_path), "--work", str(nl_work), "--skip-pdf"])
    nl_res = read(nl_work / "result.json") if (nl_work / "result.json").exists() else {}
    nl_ea = nl_res.get("edit_apply") or {}
    nl_applied = nl_ea.get("applied_entries") or []
    nl_rejected = nl_ea.get("rejected") or []
    nl_codes = [e.get("op") for e in nl_applied]
    checks["string_edits_english_nl"] = bool(
        proc_nl.returncode == 0
        and nl_res.get("status") == "ok"
        and nl_ea.get("requested") == 5
        and nl_ea.get("applied") == 4
        and nl_codes == ["retitle", "compress", "set_notes", "swap_pages"]
        and len(nl_rejected) == 1
        and nl_rejected[0].get("reason") == "SKIPPED_LOW_CONFIDENCE"
        and bool(nl_rejected[0].get("alternatives"))
        and "EDIT_OPTIONAL_REJECTED" in {w.get("code") for w in (nl_res.get("warnings") or [])}
        and nl_res.get("edits_rejected") == 1
    )

    # 8) set_audience：不丢数字、不删科学限定语；无给定 bullets 仅写备注，给定 bullets 重写并保留数字
    aud_work = base / "audience_work"
    if aud_work.exists():
        shutil.rmtree(aud_work)
    shutil.copytree(baseline_work, aud_work)
    t2_before, b2_before, _ = page_texts(aud_work / "deck.pptx", 2)
    t3_before, b3_before, _ = page_texts(aud_work / "deck.pptx", 3)
    nums_before = re.findall(r"\d+(?:\.\d+)?", t3_before + " " + " ".join(b3_before))
    ops_aud = aud_work / "ops_aud.json"
    ops_aud.write_text(json.dumps([
        {"op": "set_audience", "page": 2, "audience": "工业界研发"},
        {"op": "set_audience", "page": 3, "audience": "本科生", "bullets": ["面向本科生：" + x for x in b3_before]},
    ], ensure_ascii=False), encoding="utf-8")
    _, pay_aud, _ = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(aud_work), "--ops", str(ops_aud)])
    t2_after, b2_after, notes2_after = page_texts(aud_work / "deck.pptx", 2)
    t3_after, b3_after, _ = page_texts(aud_work / "deck.pptx", 3)
    nums_after = re.findall(r"\d+(?:\.\d+)?", t3_after + " " + " ".join(b3_after))
    aud_plan = read(aud_work / "page_plan.json") if (aud_work / "page_plan.json").exists() else {}
    aud_pages = {p.get("index"): p for p in (aud_plan.get("pages") or [])}
    aud_applied = pay_aud.get("applied") or []
    nums2_before = re.findall(r"\d+(?:\.\d+)?", t2_before + " " + " ".join(b2_before))
    nums2_after = re.findall(r"\d+(?:\.\d+)?", t2_after + " " + " ".join(b2_after))
    checks["set_audience_preserves_numbers"] = bool(
        not pay_aud.get("rejected")
        and len(aud_applied) == 2
        and all(e.get("numbers_preserved") is True for e in aud_applied)
        and any(e.get("audience_tag") == "工业界研发" and e.get("bullets_rewritten") is False and e.get("body_updated") is True for e in aud_applied)
        and any(e.get("audience_tag") == "本科生" and e.get("bullets_rewritten") is True for e in aud_applied)
        and t2_after == t2_before
        and b2_after != b2_before
        and any("工业界研发" in x for x in b2_after)
        and b2_after[1:] == b2_before[1:]
        and b2_after[0].endswith(b2_before[0])
        and nums2_after == nums2_before
        and nums_after == nums_before
        and (aud_pages.get(2) or {}).get("audience_tag") == "工业界研发"
        and (aud_pages.get(3) or {}).get("audience_tag") == "本科生"
        and "工业界研发" in notes2_after
    )

    # 9) 必需编辑失败 -> partial/EDIT_REQUIRED_FAILED；可选编辑低置信拒绝 -> ok + warnings
    req_case = dict(src_case)
    req_case["case_id"] = "v0713_required_fail"
    req_case["edits"] = [{"op": "retitle", "page": 99, "text": "不存在的页", "required": True}]
    req_case_path = base / "case_required_fail.json"
    req_case_path.write_text(json.dumps(req_case, ensure_ascii=False, indent=2), encoding="utf-8")
    req_work = base / "required_fail_work"
    proc_req = run_proc([str(PIPE), "--case", str(req_case_path), "--work", str(req_work), "--skip-pdf"])
    req_res = read(req_work / "result.json") if (req_work / "result.json").exists() else {}
    opt_case = dict(src_case)
    opt_case["case_id"] = "v0713_optional_skip"
    opt_case["edits"] = ["please make it pop"]
    opt_case_path = base / "case_optional_skip.json"
    opt_case_path.write_text(json.dumps(opt_case, ensure_ascii=False, indent=2), encoding="utf-8")
    opt_work = base / "optional_skip_work"
    proc_opt = run_proc([str(PIPE), "--case", str(opt_case_path), "--work", str(opt_work), "--skip-pdf"])
    opt_res = read(opt_work / "result.json") if (opt_work / "result.json").exists() else {}
    checks["required_edit_partial_optional_ok"] = bool(
        proc_req.returncode == 0
        and req_res.get("status") == "partial"
        and "EDIT_REQUIRED_FAILED" in (req_res.get("status_detail") or {}).get("blocking_codes", [])
        and proc_opt.returncode == 0
        and opt_res.get("status") == "ok"
        and not (opt_res.get("status_detail") or {}).get("blocking_codes")
        and any((w.get("code") in ("EDIT_OPTIONAL_REJECTED", "EDIT_OPS_REJECTED")) for w in (opt_res.get("warnings") or []))
    )
    return checks


def v0714_regressions_check(fixtures, out):
    """v0.7.14 回归：starting_deck-only 无 PDF 入口、page=None set_audience、显式 set_audience trace 允许集合。"""
    from pptx import Presentation
    base = out / "v0714_regressions"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True, exist_ok=True)
    deck_src = fixtures / "starting_deck" / "bad_deck_8p.pptx"
    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"

    def run_pipe(case_path, work, extra_args=None):
        args = [str(PIPE), "--case", str(case_path), "--work", str(work), "--skip-pdf"]
        if extra_args:
            args += extra_args
        proc = subprocess.run([sys.executable] + args, capture_output=True, text=True, encoding="utf-8", env=env)
        result = read(work / "result.json") if (work / "result.json").exists() else {}
        return proc.returncode, result, (proc.stdout or "") + "\n" + (proc.stderr or "")

    def slide_text(pptx_path, page_no):
        prs = Presentation(str(pptx_path))
        slide = prs.slides[page_no - 1]
        title = ""
        body = ""
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            if sh.name in ("Title 1", "Title 2", "T_title", "T_title_fallback"):
                title = sh.text_frame.text.strip()
            elif sh.name in ("T_body", "Content Placeholder 2", "T_body_fallback", "T_sub_fallback"):
                body = sh.text_frame.text.strip()
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        return title, body, notes

    checks = {}

    # 1) starting_deck-only（无 paper PDF、无 template；用别名 source_deck）：
    #    英文 NL 改标题 + 显式 set_audience + 英文 NL 备注 + 无页号 NL set_audience 全部生效
    d0_dir = base / "d0_starting_deck_only"
    d0_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(deck_src, d0_dir / "source_deck.pptx")
    d0_case = {
        "case_id": "v0714_d0_starting_only",
        "source_deck": "source_deck.pptx",
        "deck": {"max_pages": 8, "target_pages": 8, "lang": "zh", "audience": "group_meeting"},
        "apply_edits": True,
        "edits": [
            "retitle slide 2 to Methods Overview 2026",
            {
                "op": "set_audience",
                "page": 4,
                "audience": "undergraduate",
                "bullets": [
                    "本科生版：最优条件下降解率 96.4%，TOC 去除率 78.2%。",
                    "对照 P25 的降解率为 61.3%，差异显著。",
                    "5 次循环后活性保持 90.2%。",
                ],
            },
            "set speaker notes for slide 3 to explain data trends",
            "change audience to undergraduate",
        ],
    }
    d0_case_path = d0_dir / "case.json"
    d0_case_path.write_text(json.dumps(d0_case, ensure_ascii=False, indent=2), encoding="utf-8")
    d0_work = base / "d0_work"
    d0_rc, d0_res, d0_text = run_pipe(d0_case_path, d0_work)
    d0_applied = (d0_res.get("edit_apply") or {}).get("applied_entries") or []
    d0_rejected = (d0_res.get("edit_apply") or {}).get("rejected") or []
    d0_nl = next((e for e in d0_applied if e.get("index") == 4), {})
    d0_trace = d0_res.get("edit_trace") or {}
    try:
        t2, b2, _ = slide_text(d0_work / "deck.pptx", 2)
        t4, b4, _ = slide_text(d0_work / "deck.pptx", 4)
    except Exception:
        t2 = b2 = t4 = b4 = ""
    checks["starting_deck_only_no_pdf_alias_ok"] = bool(
        d0_rc == 0
        and "PDF_INPUT_NOT_FOUND" not in d0_text
        and d0_res.get("status") == "ok"
        and (d0_res.get("edit_apply") or {}).get("applied") == 4
        and not d0_rejected
        and d0_res.get("edit_trace_ok") is True
        and d0_res.get("shape_isolation_ok") is True
        and d0_trace.get("ok") is True
        and d0_trace.get("shape_isolation_ok") is True
        and t2 == "Methods Overview 2026"
        and "本科生" in b4 and "96.4" in b4 and "61.3" in b4 and "90.2" in b4
    )
    checks["nl_set_audience_page_none_resolved"] = bool(
        d0_nl.get("op") == "set_audience"
        and isinstance(d0_nl.get("page"), int)
        and d0_nl.get("page") == 2
        and d0_nl.get("target_pages") == [2]
        and d0_nl.get("page_selection") == "first_content_page_with_body_placeholder"
        and d0_nl.get("body_updated") is True
        and "undergraduate" in b2
        and "300" in b2 and "120" in b2
        and d0_nl.get("numbers_preserved") is True
        and not any("AttributeError" in str(r.get("reason")) for r in d0_rejected)
    )

    # 2) starting_deck-only 的必需/可选编辑语义
    req_case = {
        "case_id": "v0714_d0_required_fail",
        "starting_deck": "source_deck.pptx",
        "deck": {"max_pages": 8, "target_pages": 8, "lang": "zh"},
        "apply_edits": True,
        "edits": [{"op": "retitle", "page": 99, "text": "Missing page", "required": True}],
    }
    req_dir = base / "d0_required"
    req_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(deck_src, req_dir / "source_deck.pptx")
    req_path = req_dir / "case.json"
    req_path.write_text(json.dumps(req_case, ensure_ascii=False, indent=2), encoding="utf-8")
    req_rc, req_res, req_text = run_pipe(req_path, base / "d0_required_work")
    checks["starting_deck_only_required_edit_partial"] = bool(
        req_rc == 0
        and "PDF_INPUT_NOT_FOUND" not in req_text
        and req_res.get("status") == "partial"
        and any(f.get("code") == "EDIT_REQUIRED_FAILED" for f in (req_res.get("failures") or []))
        and req_res.get("edit_trace_ok") is True
    )
    opt_case = {
        "case_id": "v0714_d0_optional_skip",
        "starting_deck": "source_deck.pptx",
        "deck": {"max_pages": 8, "target_pages": 8, "lang": "zh"},
        "apply_edits": True,
        "edits": ["please make it pop"],
    }
    opt_dir = base / "d0_optional"
    opt_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(deck_src, opt_dir / "source_deck.pptx")
    opt_path = opt_dir / "case.json"
    opt_path.write_text(json.dumps(opt_case, ensure_ascii=False, indent=2), encoding="utf-8")
    opt_rc, opt_res, opt_text = run_pipe(opt_path, base / "d0_optional_work")
    checks["starting_deck_only_optional_skip_ok"] = bool(
        opt_rc == 0
        and "PDF_INPUT_NOT_FOUND" not in opt_text
        and opt_res.get("status") == "ok"
        and (opt_res.get("edit_apply") or {}).get("applied") == 0
        and any(r.get("reason") == "SKIPPED_LOW_CONFIDENCE" for r in ((opt_res.get("edit_apply") or {}).get("rejected") or []))
        and not any(f.get("code") == "EDIT_REQUIRED_FAILED" for f in (opt_res.get("failures") or []))
    )

    # 3) 显式 set_audience 正文改写：trace 允许集合生效、unexpected 为空、不是整体关闭隔离
    exp_dir = base / "explicit_audience"
    exp_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(deck_src, exp_dir / "source_deck.pptx")
    exp_case = {
        "case_id": "v0714_explicit_set_audience",
        "starting_deck": "source_deck.pptx",
        "deck": {"max_pages": 8, "target_pages": 8, "lang": "zh"},
        "apply_edits": True,
        "edits": [{
            "op": "set_audience",
            "page": 3,
            "audience": "本科生",
            "bullets": [
                "面向本科生：BET 比表面积由 48.6 提高到 112.4 m2/g。",
                "这一页保留数字与单位，并压缩长句。",
            ],
        }],
    }
    exp_path = exp_dir / "case.json"
    exp_path.write_text(json.dumps(exp_case, ensure_ascii=False, indent=2), encoding="utf-8")
    exp_work = base / "explicit_audience_work"
    exp_rc, exp_res, _ = run_pipe(exp_path, exp_work)
    exp_trace = exp_res.get("edit_trace") or {}
    exp_row = (exp_trace.get("rows") or [{}])[0]
    exp_codes = {f.get("code") for f in (exp_res.get("failures") or [])}
    checks["explicit_set_audience_trace_ok"] = bool(
        exp_rc == 0
        and exp_res.get("edits_applied") == 1
        and exp_res.get("edits_rejected") == 0
        and exp_res.get("edit_trace_ok") is True
        and exp_res.get("shape_isolation_ok") is True
        and exp_trace.get("ok") is True
        and exp_trace.get("shape_isolation_ok") is True
        and exp_row.get("shape_isolation_ok") is True
        and exp_row.get("expected_targets")
        and exp_row.get("actual_changed")
        and all(v == [] for v in (exp_row.get("unexpected") or {}).values())
        and "EDIT_TRACE_FAILED" not in exp_codes
        and "AUDIT_WARNING:EDIT_TRACE_FAILED" not in (exp_res.get("limits") or [])
        and not any("UNEXPECTED_SHAPE" in str(f) for f in (exp_trace.get("failures") or []))
    )

    # 4) 三条编辑隔离：非目标页 XML 字节不变
    iso_dir = base / "three_edits"
    iso_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(deck_src, iso_dir / "source_deck.pptx")
    iso_case = {
        "case_id": "v0714_three_edits",
        "starting_deck": "source_deck.pptx",
        "deck": {"max_pages": 8, "target_pages": 8, "lang": "zh"},
        "apply_edits": True,
        "edits": [
            {"op": "retitle", "page": 2, "text": "方法细节与流程"},
            {"op": "compress", "page": 3, "max_chars": 50, "max_bullets": 2},
            {"op": "set_notes", "page": 1, "transition": "先讲背景", "emphasis": "强调 12 例样本", "backup": "保留原始记录"},
        ],
    }
    iso_path = iso_dir / "case.json"
    iso_path.write_text(json.dumps(iso_case, ensure_ascii=False, indent=2), encoding="utf-8")
    iso_work = base / "three_edits_work"
    iso_rc, iso_res, _ = run_pipe(iso_path, iso_work)
    try:
        before_prs = Presentation(str(iso_work / "snapshots" / "deck_v1.pptx"))
        after_prs = Presentation(str(iso_work / "deck.pptx"))
        before_xml = [s.part.blob for s in before_prs.slides]
        after_xml = [s.part.blob for s in after_prs.slides]
        untouched = [before_xml[i] == after_xml[i] for i in (3, 4, 5, 6, 7)]
    except Exception:
        untouched = [False]
    checks["three_edits_trace_and_non_target_bytes"] = bool(
        iso_rc == 0
        and iso_res.get("edits_applied") == 3
        and iso_res.get("edits_rejected") == 0
        and iso_res.get("edit_trace_ok") is True
        and iso_res.get("shape_isolation_ok") is True
        and all(untouched)
    )

    # 5) 示例证据包内一致性：examples/result_evidence.json 只含包内相对路径，声明与内容/hash 一致
    import hashlib as _hashlib
    import re as _re
    ev_path = ROOT / "examples" / "result_evidence.json"
    ev_ok = False
    ev_detail = {}
    try:
        ev = read(ev_path)
        ev_idx = ev.get("evidence_index") or {}
        ev_assertions = (ev.get("independent_assertions") or {}).get("assertions") or []

        def _walk_strings(obj):
            if isinstance(obj, dict):
                for vv in obj.values():
                    yield from _walk_strings(vv)
            elif isinstance(obj, list):
                for vv in obj:
                    yield from _walk_strings(vv)
            elif isinstance(obj, str):
                yield obj

        ev_strings = list(_walk_strings(ev))
        _hp = "/" + "home" + "/"
        _tp = "/" + "tmp" + "/"
        external_hits = [
            x for x in ev_strings
            if _hp in x or _tp in x or _re.search(r"(?:^|[\s\"':=,(])(?:file://|/(?:Users|root|mnt|opt|var)/)", x)
        ]
        ev_inputs = [p for a in ev_assertions for p in (a.get("inputs") or [])]
        inputs_relative = bool(ev_inputs) and all(
            isinstance(p, str) and p and not p.startswith("/") and "\\" not in p and ".." not in p.split("/")
            and not _re.match(r"^[A-Za-z]:", p)
            for p in ev_inputs
        )
        ev_hashes = ev_idx.get("key_file_sha256") or {}
        hashes_match = bool(ev_hashes) and all(
            (ROOT / rel).is_file()
            and _hashlib.sha256((ROOT / rel).read_bytes()).hexdigest() == digest
            for rel, digest in ev_hashes.items()
        )
        ev_commands = ev_idx.get("commands") or []
        commands_relative = bool(ev_commands) and all(
            isinstance(c, str) and c and not c.startswith("/") and _hp not in c and _tp not in c
            for c in ev_commands
        )
        ev_note = str(ev_idx.get("note") or "")
        ev_ok = bool(
            ev_path.exists()
            and ev_idx.get("version") == "v0.7.15"
            and ev_idx.get("package_internal") is True
            and ("不引用包外" in ev_note and "包内" in ev_note)
            and not external_hits
            and inputs_relative
            and len(ev_inputs) >= 20
            and hashes_match
            and commands_relative
            and ev.get("version") == "v0.7.15"
            and ev.get("case_id") == "evidence_v0.7.15"
            and (ev.get("independent_assertions") or {}).get("passed") == 10
            and (ev.get("independent_assertions") or {}).get("failed") == 0
            and len(ev_assertions) == 10
            and all(a.get("ok") is True for a in ev_assertions)
        )
        ev_detail = {
            "version": ev.get("version"),
            "case_id": ev.get("case_id"),
            "package_internal": ev_idx.get("package_internal"),
            "inputs_count": len(ev_inputs),
            "inputs_relative": inputs_relative,
            "external_hits": len(external_hits),
            "key_file_hashes_ok": hashes_match,
            "commands_relative": commands_relative,
            "assertions_passed": (ev.get("independent_assertions") or {}).get("passed"),
            "assertions_failed": (ev.get("independent_assertions") or {}).get("failed"),
        }
    except Exception as exc:
        ev_detail = {"error": ("%s: %s" % (type(exc).__name__, exc))[:300]}
    checks["evidence_package_internal_consistent"] = ev_ok
    return checks


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--fixtures", default="selftest/_fixtures")
    ap.add_argument("--out", default="selftest/_run/selftest")
    args = ap.parse_args()
    fixtures = Path(args.fixtures).resolve()
    out = Path(args.out).resolve()
    ok, fixture_info = ensure_fixtures(fixtures)
    if not ok:
        print(json.dumps({"passed": 0, "failed": 1, "determinism": False, "error": fixture_info}, ensure_ascii=False))
        return 1
    out.mkdir(parents=True, exist_ok=True)

    cases = [
        ("case_exp_12p.json", "group_meeting", 8, True),
        ("case_review_10p.json", "review", 10, False),
        ("case_theory_14p.json", "midterm", 12, False),
        ("edge_page_limit_4.json", "defense", 4, False),
    ]
    results = []
    for name, profile, cap, use_pdf in cases:
        checks, payload, err, work = run_case(fixtures, out, name, profile, cap, use_pdf)
        results.append({"case": name, "profile": profile, "checks": checks, "summary": payload, "stderr": err})

    # 回退：把第一例退到 v1，快照哈希必须与 v1 完全一致
    first = out / cases[0][0].replace(".json", "")
    results.append(extended_boundary_checks(fixtures, out, first))
    results.append(page_count_mismatch_check(fixtures, out, first))
    v1 = read(first / "snapshots" / "state_v1.json")
    code, payload, err = call([str(DIFF), "--work", str(first), "--revert", "1"])
    reverted = read(first / "deck_snapshot.json")
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(fixtures / "cases" / cases[0][0]), "--work", str(first)])
    reverted_result = read(first / "result.json") if (first / "result.json").exists() else {}
    rev_audit = reverted_result.get("history_audit") or {}
    rev_rows = rev_audit.get("reverts_recorded") or []
    checks = {
        "revert_ok": bool(payload.get("ok")),
        "snapshot_identical": reverted["sha256"] == v1["sha256"],
        "page_count_same": reverted["page_count"] == v1["page_count"],
        "master_unchanged": reverted["master_sha256"] == v1["master_sha256"],
        "revert_recorded_new_version": bool(rev_rows) and rev_rows[-1].get("matches_version") == 1
        and rev_rows[-1].get("revert_snapshot_matches_target") is True,
        "history_chain_after_revert_ok": bool(rev_audit.get("chain_ok")),
        "page_source_after_revert_pptx": reverted_result.get("page_count_source") == "pptx"
        and rev_audit.get("versions_count", 0) >= 3,
    }
    results.append({"case": "revert_to_v1", "checks": checks, "summary": payload, "stderr": err})

    # 边界：加密材料必须失败但 result.json 合法
    edge = out / "edge_encrypted_pdf"
    if edge.exists():
        shutil.rmtree(edge)
    code, payload, err, edge_work = run_case(fixtures, out, "edge_encrypted_pdf.json", "group_meeting", 0, False)
    result = read(edge_work / "result.json") if (edge_work / "result.json").exists() else {}
    required = (read(fixtures / "cases" / "edge_encrypted_pdf.json").get("output_contract") or {}).get("required_fields") or []
    artifacts = result.get("artifacts") or {}
    checks = {
        "status_failed": result.get("status") == "failed",
        "failure_code_present": bool(result.get("failures")) and any(f.get("code") == "PDF_ENCRYPTED" for f in result.get("failures", [])),
        "guard_ok": bool(payload.get("guard")),
        "required_non_null": bool(required) and all(result.get(k) is not None for k in required),
        "sentinel_paths": result.get("pptx_path") == "not_generated" and result.get("pdf_path") == "not_generated",
        "pages_zero": result.get("page_count") == 0
        and result.get("planned_page_count") == 0
        and result.get("pdf_page_count") == 0
        and result.get("page_count_source") == "none"
        and result.get("pages") == [],
        "abort_limit": any(str(x).startswith("no_deck_generated:") for x in (result.get("limits") or [])),
        "no_artifacts_dangling": all(v is None or Path(v).exists() for v in artifacts.values()),
        "no_deck_files": not (edge_work / "deck.pptx").exists() and not (edge_work / "deck.pdf").exists(),
    }
    results.append({"case": "edge_encrypted_pdf", "checks": checks, "summary": payload, "stderr": err})

    results.append(starting_deck_edits_check(fixtures, out))
    results.append(starting_deck_12p_check(fixtures, out))
    results.append(starting_deck_1p_check(fixtures, out))
    default_base = out / "starting_deck_12p"
    default_case = default_base / "case_starting_deck_12p_default_edits.json"
    default_work = default_base / "default_edits"
    results.append(page_gold_negative_check(fixtures, out, default_work))
    results.append(manual_baseline_check(fixtures, out, default_case, default_work))
    results.append(chart_four_checks_case(fixtures, out))
    new_checks = v0713_regressions_check(fixtures, out)
    results.append({"case": "v0713_regressions", "checks": new_checks, "summary": {}, "stderr": ""})
    new_checks_14 = v0714_regressions_check(fixtures, out)
    results.append({"case": "v0714_regressions", "checks": new_checks_14, "summary": {}, "stderr": ""})

    # 确定性：同一 case 再跑一次，结构快照哈希必须一致
    checks, payload, err, again = run_case(fixtures, out, cases[0][0], cases[0][1], 8, False)
    base_snap = read(first / "snapshots" / "state_v1.json")
    again_snap = read(again / "snapshots" / "state_v1.json") if (again / "snapshots" / "state_v1.json").exists() else {}
    determinism = base_snap.get("sha256") == again_snap.get("sha256")
    results.append(results_determinism := {
            "case": "determinism_rerun",
            "checks": {"snapshot_identical": determinism, "pages_same": base_snap.get("page_count") == again_snap.get("page_count")},
            "summary": payload,
            "stderr": err,
        })

    # 单页编辑隔离 + 逐条回溯：三条指令各记一版，逐版证明只有目标页变了
    iso_work = out / "isolation_perop"
    if iso_work.exists():
        shutil.rmtree(iso_work)
    code, payload, err = call([str(PIPE), "--case", str(fixtures / "cases" / cases[0][0]), "--work", str(iso_work), "--profile", "group_meeting", "--skip-pdf"])
    ops_path = iso_work / "ops.json"
    ops_path.write_text(
        json.dumps(
            [
                {"op": "retitle", "page": 3, "text": "2 材料与制备方法"},
                {"op": "expand", "page": 2, "max_bullets": 5, "add_bullets": ["降解率按公式计算"]},
                {"op": "set_notes", "page": 1, "transition": "开场说明汇报范围", "emphasis": "只讲有数据支撑的部分", "backup": "细节见论文正文"},
            ],
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    code, edit_payload, err = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(iso_work), "--ops", str(ops_path), "--per-op"])
    targets = [("3", 1), ("2", 2), ("1", 3)]
    versions = edit_payload.get("versions") or []
    start = versions[0] - 1 if versions else 1
    iso_checks = {"edit_applied": len(edit_payload.get("applied", [])) == 3 and not edit_payload.get("rejected")}
    for target, (page, _ver) in enumerate(targets, start=1):
        before, after = start + target - 1, start + target
        code, iso_payload, err = call([str(DIFF), "--work", str(iso_work), "--from", str(before), "--to", str(after), "--isolation", page])
        iso_checks["isolation_p%d" % target] = bool(iso_payload.get("ok"))
    code, trace_payload, err = call([str(ROOT / "scripts" / "trace_check.py"), "--work", str(iso_work)])
    iso_checks["trace_ok"] = bool(trace_payload.get("ok"))
    iso_checks["trace_shape_isolation_ok"] = bool(trace_payload.get("shape_isolation_ok"))
    trace_report = read(iso_work / "trace_report.json") if (iso_work / "trace_report.json").exists() else {}
    rows = trace_report.get("rows") or []
    iso_checks["shape_isolation_rows_have_shapes"] = len(rows) >= 3 and all(
        isinstance(r.get("shape_isolation"), dict) and r.get("shape_isolation_ok") is True for r in rows
    )
    iso_checks["retitle_only_title_changed"] = any(
        details.get("unexpected_shapes") == [] and any("T_title" in n or "Title" in n for n in details.get("changed_shapes", []))
        for r in rows for details in (r.get("shape_isolation") or {}).values()
        if "retitle" in (details.get("ops") or [])
    )
    results.append({"case": "isolation_and_trace", "checks": iso_checks, "summary": {"edit": edit_payload, "trace": trace_payload}, "stderr": err})

    # 自然语言 → 9 种结构化指令：全覆盖解析 + 低置信度拒绝 + 端到端可回溯
    nl_work = out / "nl_instruction"
    if nl_work.exists():
        shutil.rmtree(nl_work)
    call([str(PIPE), "--case", str(fixtures / "cases" / cases[0][0]), "--work", str(nl_work), "--profile", "group_meeting", "--skip-pdf"])
    nl_cases = [
        ("把第 2 页标题改成“机制：氧空位促进电荷分离”", "retitle"),
        ("把第 3 页压缩到 30 字、最多 3 条", "compress"),
        ("第 4 页加一条：稳定性测试显示 5 次循环后仍保持 92%", "expand"),
        ("第 1 页备注写：先讲背景，再给数据", "set_notes"),
        ("把第 5 页移到第 2 页", "move_page"),
        ("按 1,3,2 重排", "reorder"),
        ("删掉第 4 页", "delete_page"),
        ("第 4 页插入柱状图，锚点 fig:2", "insert_chart"),
        ("第 2 页切换成英文", "change_language"),
    ]
    nl_checks, nl_rows = {}, []
    for text, expected in nl_cases:
        parsed = nl_parse.parse(text, 8)
        ok = bool(parsed.get("op")) and parsed["op"]["op"] == expected and not parsed.get("reject_code") and parsed["confidence"] >= 0.7
        nl_checks["parse_" + expected] = ok
        nl_rows.append({"instruction": text, "expected": expected, "parsed": parsed, "ok": ok})
    low = nl_parse.parse("随便改好看点", 8)
    nl_checks["low_confidence_rejected"] = low.get("reject_code") == "LOW_CONFIDENCE" and bool(low.get("alternatives"))
    out_of_range = nl_parse.parse("把第 99 页标题改成“越界”", 8)
    nl_checks["page_out_of_range_rejected"] = out_of_range.get("reject_code") == "PAGE_OUT_OF_RANGE"
    code, nl_edit, err = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(nl_work), "--instruction", "把第 2 页标题改成“自然语言解析测试”"])
    nl_checks["nl_edit_applied"] = bool(nl_edit.get("applied")) and not nl_edit.get("rejected")
    applied0 = (nl_edit.get("applied") or [{}])[0]
    nl_checks["trace_fields_present"] = bool(applied0.get("instruction")) and bool(applied0.get("element")) and applied0.get("page") == 2
    code, trace_payload, err = call([str(ROOT / "scripts" / "trace_check.py"), "--work", str(nl_work)])
    nl_checks["trace_ok"] = bool(trace_payload.get("ok"))
    results.append({"case": "nl_instruction_parse", "checks": nl_checks, "summary": {"rows": nl_rows, "low": low, "out_of_range": out_of_range, "edit": nl_edit, "trace": trace_payload}, "stderr": err})

    passed = sum(1 for r in results if all(r["checks"].values()))
    failed = len(results) - passed
    report = {"passed": passed, "failed": failed, "determinism": determinism, "fixtures": fixture_info, "results": results}
    (out / "test_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps({"passed": passed, "failed": failed, "determinism": determinism}, ensure_ascii=False))
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())