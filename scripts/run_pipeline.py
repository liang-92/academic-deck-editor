"""题 B 一键流水线：材料索引 → 场景骨架 → 局部编辑 → 导出核对 → 逐页 diff → result.json → 契约守卫。

用法：
    python scripts/run_pipeline.py --case case.json --work work [--profile group_meeting] [--skip-pdf]
返回：
    stdout 一行 JSON {status, pages, version, export_ok, guard}
退出码：
    0 合法；2 解析失败或契约不通过
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import write_json

HERE = Path(__file__).resolve().parent


def call(script, args):
    proc = subprocess.run([sys.executable, str(HERE / script)] + args, capture_output=True, text=True, encoding="utf-8")
    lines = [l for l in (proc.stdout or "").strip().splitlines() if l.strip()]
    payload = lines[-1] if lines else "{}"
    try:
        parsed = json.loads(payload)
    except json.JSONDecodeError:
        parsed = {"raw": payload}
    if proc.returncode not in (0, 1, 3, 4):
        sys.stderr.write((proc.stderr or "")[-1500:] + "\n")
    return proc.returncode, parsed


def demo_ops(work):
    """默认编辑序列：补备注 → 压缩第 2 页 → 给方法页插一张示意图。"""
    plan = common.read_json(work / "page_plan.json")
    index = common.read_json(work / "paper_index.json")
    ops = [
        {
            "op": "set_notes",
            "page": 1,
            "transition": "开场先交代汇报场景，不急着念标题。",
            "emphasis": "强调这一版按场景做了取舍，页数受控。",
            "backup": "被追问取舍依据时回到材料索引。",
        }
    ]
    if len(plan["pages"]) >= 2:
        ops.append({"op": "compress", "page": 2, "max_chars": 40, "max_bullets": 3})
    used = {a for p in plan["pages"] for a in p.get("anchor_ids", [])}
    candidates = [f for f in index["figures"] if f["id"] not in used and f.get("asset")]
    method_page = next((p for p in plan["pages"] if p["role"] == "method"), None)
    if candidates and method_page is not None:
        ops.append({"op": "insert_chart", "page": method_page["index"], "anchor": candidates[0]["id"], "unit": ""})
    return ops


def abort(case, work, reason):
    result = {
        "case_id": case["case_id"],
        "task": case.get("task", "academic_deck_editor"),
        "status": "failed",
        "pptx_path": None,
        "pdf_path": None,
        "page_count": 0,
        "version": 0,
        "pages": [],
        "artifacts": {"paper_index": str(work / "paper_index.json")},
        "failures": [{"code": reason, "detail": "解析阶段终止，未生成演示稿"}],
        "uncertainties": ["未进入生成阶段，页面级信息不可用"],
        "limits": ["PIPELINE_ABORTED"],
        "versions": [],
    }
    write_json(work / "result.json", result)
    return result


def run_import(case, case_path, work, args, base_args):
    """导入已有 deck：先保留版式与页序，再执行 case["edits"] 的内容编辑。"""
    rc, build = call("starting_deck.py", base_args + ["--out", str(work / "deck.pptx")])
    if rc != 0:
        abort(case, work, "STARTING_DECK_FAILED")
        call("contract_guard.py", ["--case", str(case_path), "--result", str(work / "result.json")])
        print(json.dumps({"status": "failed", "pages": 0, "reason": "STARTING_DECK_FAILED"}, ensure_ascii=False))
        return 2

    call("deck_state.py", ["record", "--pptx", str(work / "deck.pptx"), "--work", str(work), "--label", "v1 导入 deck"])
    ops = case.get("edits") or []
    imported_pages = len((common.read_json(work / "page_plan.json") or {}).get("pages") or [])
    edit_summary = {"requested": len(ops), "applied": 0, "rejected": [], "version": 1}
    if ops and imported_pages < 2:
        write_json(work / "edits.json", ops)
        edit_summary = {
            "requested": len(ops),
            "applied": 0,
            "rejected": [
                {"op": op.get("op"), "page": op.get("page"), "reason": "INSUFFICIENT_PAGES", "action": "no_op"}
                for op in ops
            ],
            "version": 1,
            "no_op": True,
            "reason": "INSUFFICIENT_PAGES:%d" % imported_pages,
        }
    elif ops:
        write_json(work / "edits.json", ops)
        edit_rc, edit_payload = call("edit_page.py", ["--work", str(work), "--ops", str(work / "edits.json")])
        edit_summary = {
            "requested": len(ops),
            "applied": len(edit_payload.get("applied", [])),
            "rejected": edit_payload.get("rejected", []),
            "version": edit_payload.get("version"),
            "returncode": edit_rc,
        }
    if args.skip_pdf:
        write_json(work / "export_verify.json", {"ok": False, "reason": "NO_RENDERER:skipped", "pages": 0})
    else:
        call("export_verify.py", ["--work", str(work), "--pptx", str(work / "deck.pptx"), "--pdf", str(work / "deck.pdf")])
    call("fit_check.py", ["--work", str(work)])
    versions = len(common.read_json(work / "history.json").get("versions", []))
    if versions >= 2:
        call("page_diff.py", ["--work", str(work), "--from", str(versions - 1), "--to", str(versions)])
    call("make_result.py", base_args + ["--out", str(work / "result.json")])
    result = common.read_json(work / "result.json")
    result["edit_apply"] = edit_summary
    if versions >= 2:
        diff_path = work / ("diff_v%d_v%d.json" % (versions - 1, versions))
        result["page_diff"] = str(diff_path) if diff_path.exists() else None
    if edit_summary.get("no_op"):
        result["no_op"] = True
        result.setdefault("failures", []).append(
            {"code": "INSUFFICIENT_PAGES", "detail": "起始 deck 只有 %d 页；%d 条编辑全部 no-op，未静默修改" % (imported_pages, len(ops))}
        )
        result["status"] = "partial"
        for code in ("INSUFFICIENT_PAGES", "NO_OP"):
            if code not in (result.get("limits") or []):
                result.setdefault("limits", []).append(code)
    elif ops:
        if edit_summary["rejected"]:
            result.setdefault("failures", []).append(
                {"code": "EDIT_OPS_REJECTED", "detail": "%d/%d 条编辑未生效" % (len(edit_summary["rejected"]), len(ops))}
            )
            result["status"] = "partial"
            if "EDIT_OPS_REJECTED" not in (result.get("limits") or []):
                result.setdefault("limits", []).append("EDIT_OPS_REJECTED")
        elif edit_summary["applied"] != len(ops) or edit_summary.get("returncode") not in (0, None):
            result.setdefault("failures", []).append(
                {"code": "EDIT_PIPELINE_FAILED", "detail": "申请 %d 条，实际生效 %d 条，rc=%s" % (len(ops), edit_summary["applied"], edit_summary.get("returncode"))}
            )
            result["status"] = "partial"
            if "EDIT_PIPELINE_FAILED" not in (result.get("limits") or []):
                result.setdefault("limits", []).append("EDIT_PIPELINE_FAILED")
    elif "STARTING_DECK_IMPORT_ONLY" not in (result.get("limits") or []):
        result.setdefault("limits", []).append("STARTING_DECK_IMPORT_ONLY")
    write_json(work / "result.json", result)
    result["edits_requested"] = edit_summary["requested"]
    result["edits_applied"] = edit_summary["applied"]
    result["edits_rejected"] = len(edit_summary["rejected"])
    result["export_ok"] = bool(common.read_json(work / "export_verify.json").get("ok"))
    write_json(work / "result.json", result)
    rc, guard = call("contract_guard.py", ["--case", str(case_path), "--result", str(work / "result.json"), "--index", str(work / "paper_index.json")])
    result["guard"] = bool(guard.get("ok"))
    write_json(work / "result.json", result)
    summary = {
        "status": result["status"],
        "pages": result["page_count"],
        "layout_changes": result.get("import", {}).get("layout_changes") if result.get("import") else None,
        "content_pass": result.get("import", {}).get("content_signature_pass") if result.get("import") else None,
        "edits_requested": edit_summary["requested"],
        "edits_applied": edit_summary["applied"],
        "edits_rejected": len(edit_summary["rejected"]),
        "export_ok": bool(common.read_json(work / "export_verify.json").get("ok")),
        "guard": bool(guard.get("ok")),
        "errors": guard.get("errors", []),
    }
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if (guard.get("ok") and result["status"] in ("ok", "partial")) else 2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--profile", default=None)
    ap.add_argument("--skip-pdf", action="store_true")
    args = ap.parse_args()

    case_path = Path(args.case).resolve()
    case = common.load_case(case_path)
    work = Path(args.work).resolve()
    work.mkdir(parents=True, exist_ok=True)
    base_args = ["--case", str(case_path), "--work", str(work)]

    if case.get("starting_deck"):
        return run_import(case, case_path, work, args, base_args)

    rc, idx = call("material_index.py", base_args)
    if rc != 0 or not idx.get("ok", False):
        reason = idx.get("reason") or "INDEX_FAILED"
        abort(case, work, reason)
        rc2, guard = call("contract_guard.py", ["--case", str(case_path), "--result", str(work / "result.json")])
        print(json.dumps({"status": "failed", "pages": 0, "reason": reason, "guard": guard.get("ok", False)}, ensure_ascii=False))
        return 0 if guard.get("ok") else 2

    profile = args.profile or case["deck"].get("audience") or "group_meeting"
    rc, sk = call("deck_skeleton.py", base_args + ["--profile", profile])
    if rc != 0:
        abort(case, work, "SKELETON_FAILED")
        print(json.dumps({"status": "failed", "pages": 0, "reason": "SKELETON_FAILED"}, ensure_ascii=False))
        return 2

    ops = case.get("edits") or demo_ops(work)
    ops_path = work / "ops.json"
    write_json(ops_path, ops)
    rc, edited = call("edit_page.py", ["--work", str(work), "--ops", str(ops_path)])

    if args.skip_pdf:
        write_json(work / "export_verify.json", {"ok": False, "reason": "NO_RENDERER:skipped", "pages": 0})
    else:
        call("export_verify.py", ["--work", str(work), "--pptx", str(work / "deck.pptx"), "--pdf", str(work / "deck.pdf")])

    call("fit_check.py", ["--work", str(work)])
    versions = len(common.read_json(work / "history.json").get("versions", []))
    if versions >= 2:
        call("page_diff.py", ["--work", str(work), "--from", str(versions - 1), "--to", str(versions)])
    call("make_result.py", base_args + ["--out", str(work / "result.json")])
    rc, guard = call("contract_guard.py", ["--case", str(case_path), "--result", str(work / "result.json"), "--index", str(work / "paper_index.json")])

    result = common.read_json(work / "result.json")
    verify = common.read_json(work / "export_verify.json") if (work / "export_verify.json").exists() else {"ok": False, "reason": "NO_RENDERER:missing"}
    summary = {
        "status": result["status"],
        "pages": result["page_count"],
        "version": result["version"],
        "edited": len(edited.get("applied", [])),
        "rejected": len(edited.get("rejected", [])),
        "export_ok": bool(verify.get("ok")),
        "guard": bool(guard.get("ok")),
        "errors": guard.get("errors", []),
    }
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if (guard.get("ok") and result["status"] in ("ok", "partial")) else 2


if __name__ == "__main__":
    sys.exit(main())