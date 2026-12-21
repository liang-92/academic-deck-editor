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

    # 2) fake_office_renderer 桩：不得冒充真实渲染证明，必须 partial + 哨兵。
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
    checks["stub_renderer_partial_not_proof"] = (
        sres.get("status") == "partial"
        and any(f.get("code") == "RENDERER_STUB_UNVERIFIED" for f in sres.get("failures", []))
        and sres.get("renderer_is_stub") is True
        and sres.get("pdf_path") == "not_generated" and sres.get("pdf_page_count") == 0
        and "NO_REAL_RENDERER" in (sres.get("limits") or [])
        and "RENDERER_STUB_UNVERIFIED" in (sres.get("limits") or [])
        and s_guard_code == 0 and bool(s_guard_payload.get("ok"))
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
    ut = [t for t in tidx.get("tables", []) if t.get("kind") == "table_unsupported"]
    checks["merged_table_explicit_unsupported"] = (
        bool(ut)
        and any("MERGED" in r for t in ut for r in (t.get("unsupported_reasons") or []))
        and any(f.get("code") == "TABLE_UNSUPPORTED" for f in (tidx.get("failures") or []))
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
    code, payload, err = call([str(PIPE), "--case", str(case_path), "--work", str(base), "--profile", "group_meeting", "--skip-pdf"])
    ops_missing = base / "ops_missing_unit.json"
    ops_missing.write_text(json.dumps([{"op": "insert_chart", "page": 2, "anchor": "fig:1", "unit": ""}], ensure_ascii=False), encoding="utf-8")
    rc1, miss, err1 = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(base), "--ops", str(ops_missing)])
    ops_ok = base / "ops_ok.json"
    ops_ok.write_text(json.dumps([{"op": "insert_chart", "page": 2, "anchor": "fig:3", "unit": "%"}], ensure_ascii=False), encoding="utf-8")
    rc2, okp, err2 = call([str(ROOT / "scripts" / "edit_page.py"), "--work", str(base), "--ops", str(ops_ok)])
    call([str(ROOT / "scripts" / "make_result.py"), "--case", str(case_path), "--work", str(base)])
    result = read(base / "result.json") if (base / "result.json").exists() else {}
    chart_log = read(base / "chart_check.json") if (base / "chart_check.json").exists() else []
    entry = chart_log[0] if chart_log else {}
    checks_map = entry.get("checks") or {}
    checks = {
        "pipeline_ok": code == 0,
        "missing_unit_rejected": bool(miss.get("rejected")) and miss["rejected"][0].get("reason") == "UNIT_MISSING",
        "ok_insert_applied": bool(okp.get("applied")) and not okp.get("rejected"),
        "chart_log_written": len(chart_log) == 1,
        "four_checks_all_true": all(checks_map.get(k) is True for k in ("anchor_exists", "asset_exists", "number_unique", "unit_present", "citation_ok")),
        "chart_audit_all_four": bool((result.get("chart_audit") or {}).get("all_four_checks_pass")),
        "chart_audit_count_one": (result.get("chart_audit") or {}).get("count") == 1,
        "caption_has_unit_and_source": "单位：%" in (entry.get("caption") or "") and "页" in (entry.get("caption") or ""),
    }
    return {"case": "chart_four_checks", "checks": checks, "summary": {"miss": miss, "ok": okp}, "stderr": err + err1 + err2}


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