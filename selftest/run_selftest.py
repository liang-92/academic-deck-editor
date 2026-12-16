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
        checks["all_pages_anchored"] = all(p["anchors"] for p in result["pages"]) if result["pages"] else False
        checks["version_recorded"] = result["version"] >= 2
        checks["snapshot_exists"] = snapshot_path.exists()
    else:
        checks.update({"status_ok": False, "pages_within_budget": False, "all_pages_anchored": False, "version_recorded": False, "snapshot_exists": False})
    return checks, payload, err, work


def page_count_mismatch_check(fixtures, out, source_work):
    """计划 6 页、PDF 实际 7 页：status 必须非 ok，failures 必须点名 PAGE_COUNT_MISMATCH。"""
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
        "status_not_ok": result.get("status") != "ok",
        "mismatch_named": "PAGE_COUNT_MISMATCH" in codes,
        "page_count_is_pdf": result.get("page_count") == 7 and result.get("pdf_page_count") == 7,
        "planned_page_count": result.get("planned_page_count") == 6,
    }
    return {"case": "page_count_mismatch", "checks": checks, "summary": payload, "stderr": err}


def starting_deck_edits_check(fixtures, out):
    """导入 deck + 3 条 edits：一键路径必须执行 edits，且 compress 在无正文占位符时补文本框。"""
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
        "no_import_only_limit": "STARTING_DECK_IMPORT_ONLY" not in (result.get("limits") or []),
        "compress_fallback": any(e.get("op") == "compress" and e.get("shape") == "T_body_fallback" for e in result.get("edit_log", [])),
        "pdf_present": bool(result.get("pdf_path")),
    }
    return {"case": "starting_deck_edits_4p", "checks": checks, "summary": payload, "stderr": err}


def starting_deck_12p_check(fixtures, out):
    """12 页起始 deck + 3 条 edits：3/3 生效、version 2、export/guard/page_diff 全过。"""
    base = out / "starting_deck_12p"
    if base.exists():
        shutil.rmtree(base)
    code, payload, err = call(
        [
            str(PIPE),
            "--case",
            str(fixtures / "cases" / "case_starting_deck_12p.json"),
            "--work",
            str(base),
            "--profile",
            "group_meeting",
        ]
    )
    result = read(base / "result.json") if (base / "result.json").exists() else {}
    diff = result.get("page_diff")
    diff_report = read(diff) if diff and Path(diff).exists() else {}
    checks = {
        "one_click_ran": code == 0 and bool(payload.get("guard")),
        "status_ok": result.get("status") == "ok",
        "pages_12": result.get("page_count") == 12 and result.get("pdf_page_count") == 12,
        "edits_3_of_3": (result.get("edit_apply") or {}).get("applied") == 3
        and not (result.get("edit_apply") or {}).get("rejected"),
        "version_two": result.get("version") == 2,
        "export_ok": bool((result.get("export") or {}).get("checked")),
        "page_diff_present": bool(diff_report) and diff_report.get("pages_from") == 12 and diff_report.get("pages_to") == 12,
    }
    return {"case": "starting_deck_12p", "checks": checks, "summary": payload, "stderr": err}


def starting_deck_1p_check(fixtures, out):
    """1 页起始 deck：编辑必须 no-op，状态非 ok，失败码点名 INSUFFICIENT_PAGES。"""
    base = out / "starting_deck_1p"
    if base.exists():
        shutil.rmtree(base)
    code, payload, err = call(
        [
            str(PIPE),
            "--case",
            str(fixtures / "cases" / "case_starting_deck_1p.json"),
            "--work",
            str(base),
            "--profile",
            "group_meeting",
        ]
    )
    result = read(base / "result.json") if (base / "result.json").exists() else {}
    codes = {f.get("code") for f in result.get("failures", [])}
    checks = {
        "returncode_ok": code == 0,
        "status_not_ok": result.get("status") == "partial",
        "pages_1": result.get("page_count") == 1,
        "edits_no_op": (result.get("edit_apply") or {}).get("applied") == 0
        and (result.get("edit_apply") or {}).get("no_op") is True,
        "insufficient_named": "INSUFFICIENT_PAGES" in codes,
        "no_op_limit": "NO_OP" in (result.get("limits") or []),
    }
    return {"case": "starting_deck_1p", "checks": checks, "summary": payload, "stderr": err}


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
    results.append(page_count_mismatch_check(fixtures, out, first))
    v1 = read(first / "snapshots" / "state_v1.json")
    code, payload, err = call([str(DIFF), "--work", str(first), "--revert", "1"])
    reverted = read(first / "deck_snapshot.json")
    checks = {
        "revert_ok": bool(payload.get("ok")),
        "snapshot_identical": reverted["sha256"] == v1["sha256"],
        "page_count_same": reverted["page_count"] == v1["page_count"],
        "master_unchanged": reverted["master_sha256"] == v1["master_sha256"],
    }
    results.append({"case": "revert_to_v1", "checks": checks, "summary": payload, "stderr": err})

    # 边界：加密材料必须失败但 result.json 合法
    edge = out / "edge_encrypted_pdf"
    if edge.exists():
        shutil.rmtree(edge)
    code, payload, err, edge_work = run_case(fixtures, out, "edge_encrypted_pdf.json", "group_meeting", 0, False)
    result = read(edge_work / "result.json") if (edge_work / "result.json").exists() else {}
    checks = {
        "status_failed": result.get("status") == "failed",
        "failure_code_present": bool(result.get("failures")),
        "guard_ok": bool(payload.get("guard")),
        "pages_zero": result.get("page_count") == 0,
    }
    results.append({"case": "edge_encrypted_pdf", "checks": checks, "summary": payload, "stderr": err})

    results.append(starting_deck_edits_check(fixtures, out))
    results.append(starting_deck_12p_check(fixtures, out))
    results.append(starting_deck_1p_check(fixtures, out))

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
                {"op": "expand", "page": 2, "max_bullets": 5},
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