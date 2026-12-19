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
        "pptx_path": common.NOT_GENERATED,
        "pdf_path": common.NOT_GENERATED,
        "page_count": 0,
        "planned_page_count": 0,
        "pdf_page_count": 0,
        "page_count_source": "none",
        "version": 0,
        "pages": [],
        # artifacts 只引用真实存在的文件；解析期失败不伪造 deck/pdf/索引引用。
        "artifacts": {},
        "failures": [{"code": reason, "detail": "解析阶段终止，未生成演示稿"}],
        "uncertainties": ["未进入生成阶段，页面级信息不可用"],
        "limits": ["PIPELINE_ABORTED", "no_deck_generated:%s" % reason],
        "versions": [],
    }
    for extra in ("paper_index",):
        cand = work / ("%s.json" % extra)
        if cand.exists():
            result["artifacts"][extra] = str(cand)
    write_json(work / "result.json", result)
    return result


def run_ops(work, ops):
    """显式执行一组编辑指令并返回计数；空列表直接返回当前版本，不报错。"""
    if not ops:
        history = common.read_json(work / "history.json") if (work / "history.json").exists() else {}
        return {"requested": 0, "applied": 0, "rejected": [], "version": len(history.get("versions", [])) or 1, "returncode": 0, "no_op": True}
    write_json(work / "edits.json", ops)
    edit_rc, edit_payload = call("edit_page.py", ["--work", str(work), "--ops", str(work / "edits.json")])
    return {
        "requested": len(ops),
        "applied": len(edit_payload.get("applied", [])),
        "rejected": edit_payload.get("rejected", []),
        "version": edit_payload.get("version"),
        "returncode": edit_rc,
        "no_op": bool(edit_payload.get("no_op")),
    }


def record_edit_issues(result, edit_summary):
    """记录编辑未全生效的原因（保留 failures/limits 显式记录，不把预期拒绝冒充 applied）。"""
    requested = int(edit_summary.get("requested") or 0)
    rejected = edit_summary.get("rejected") or []
    if not requested:
        return
    if rejected:
        result.setdefault("failures", []).append(
            {"code": "EDIT_OPS_REJECTED", "detail": "%d/%d 条编辑未生效" % (len(rejected), requested)}
        )
        if "EDIT_OPS_REJECTED" not in (result.get("limits") or []):
            result.setdefault("limits", []).append("EDIT_OPS_REJECTED")
    elif edit_summary.get("applied") != requested or edit_summary.get("returncode") not in (0, None):
        result.setdefault("failures", []).append(
            {
                "code": "EDIT_PIPELINE_FAILED",
                "detail": "申请 %d 条，实际生效 %d 条，rc=%s" % (requested, edit_summary.get("applied", 0), edit_summary.get("returncode")),
            }
        )
        if "EDIT_PIPELINE_FAILED" not in (result.get("limits") or []):
            result.setdefault("limits", []).append("EDIT_PIPELINE_FAILED")


def finish_with_guard(case_path, work, result, index_path=None):
    """先写契约字段并跑守卫，再把 guard 审计标记写回并复跑守卫确认最终文件兼容契约。"""
    cmd = ["--case", str(case_path), "--result", str(work / "result.json")]
    if index_path is not None:
        cmd += ["--index", str(index_path)]
    write_json(work / "result.json", result)
    rc, guard = call("contract_guard.py", cmd)
    if not guard.get("ok"):
        result["guard"] = False
        write_json(work / "result.json", result)
        return rc, guard
    result["guard"] = True
    write_json(work / "result.json", result)
    rc2, final_guard = call("contract_guard.py", cmd)
    result["guard"] = bool(final_guard.get("ok"))
    write_json(work / "result.json", result)
    return rc2, final_guard


def run_import(case, case_path, work, args, base_args):
    """导入已有 deck：保留版式与页序；case["edits"] 非空时默认执行内容编辑并记录，空或缺失则只导入。"""
    rc, build = call("starting_deck.py", base_args + ["--out", str(work / "deck.pptx")])
    if rc != 0:
        abort(case, work, "STARTING_DECK_FAILED")
        call("contract_guard.py", ["--case", str(case_path), "--result", str(work / "result.json")])
        print(json.dumps({"status": "failed", "pages": 0, "reason": "STARTING_DECK_FAILED"}, ensure_ascii=False))
        return 2

    call("deck_state.py", ["record", "--pptx", str(work / "deck.pptx"), "--work", str(work), "--label", "v1 导入 deck"])
    raw_ops = case.get("edits") or []
    # 恢复第一轮默认能力：edits 非空就执行；显式 apply_edits=true 兼容，显式 false 可主动关闭。
    run_edits = bool(raw_ops) and bool(case.get("apply_edits", True))
    if run_edits:
        edit_summary = run_ops(work, raw_ops)
    else:
        edit_summary = {"requested": 0, "applied": 0, "rejected": [], "version": 1}
    if args.skip_pdf:
        write_json(work / "export_verify.json", {"ok": False, "reason": "NO_RENDERER:skipped", "pages": 0})
    else:
        call("export_verify.py", ["--work", str(work), "--pptx", str(work / "deck.pptx"), "--pdf", str(work / "deck.pdf")])
    call("fit_check.py", ["--work", str(work)])
    versions = len(common.read_json(work / "history.json").get("versions", []))
    if versions >= 2:
        call("page_diff.py", ["--work", str(work), "--from", str(versions - 1), "--to", str(versions)])
    call("trace_check.py", ["--work", str(work)])
    call("page_gold_check.py", ["--case", str(case_path), "--work", str(work)])
    call("make_result.py", base_args + ["--out", str(work / "result.json")])
    result = common.read_json(work / "result.json")
    result["edit_apply"] = edit_summary
    if versions >= 2:
        diff_path = work / ("diff_v%d_v%d.json" % (versions - 1, versions))
        result["page_diff"] = str(diff_path) if diff_path.exists() else None
    if run_edits:
        record_edit_issues(result, edit_summary)
    elif "STARTING_DECK_IMPORT_ONLY" not in (result.get("limits") or []):
        result.setdefault("limits", []).append("STARTING_DECK_IMPORT_ONLY")
    result["edits_requested"] = edit_summary["requested"]
    result["edits_applied"] = edit_summary["applied"]
    result["edits_rejected"] = len(edit_summary.get("rejected", []))
    result["export_ok"] = bool(common.read_json(work / "export_verify.json").get("ok"))
    rc, guard = finish_with_guard(case_path, work, result, index_path=work / "paper_index.json")
    summary = {
        "status": result["status"],
        "pages": result["page_count"],
        "layout_changes": result.get("import", {}).get("layout_changes") if result.get("import") else None,
        "content_pass": result.get("import", {}).get("content_signature_pass") if result.get("import") else None,
        "edits_requested": edit_summary["requested"],
        "edits_applied": edit_summary["applied"],
        "edits_rejected": len(edit_summary.get("rejected", [])),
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

    # edits 缺省时沿用默认演示编辑；显式空列表 [] 视为“零条编辑”，不报错也不硬加默认操作。
    if "edits" in case:
        ops = case.get("edits") or []
    else:
        ops = demo_ops(work)
    edited = run_ops(work, ops)

    if args.skip_pdf:
        write_json(work / "export_verify.json", {"ok": False, "reason": "NO_RENDERER:skipped", "pages": 0})
    else:
        call("export_verify.py", ["--work", str(work), "--pptx", str(work / "deck.pptx"), "--pdf", str(work / "deck.pdf")])

    call("fit_check.py", ["--work", str(work)])
    versions = len(common.read_json(work / "history.json").get("versions", []))
    if versions >= 2:
        call("page_diff.py", ["--work", str(work), "--from", str(versions - 1), "--to", str(versions)])
    call("trace_check.py", ["--work", str(work)])
    call("page_gold_check.py", ["--case", str(case_path), "--work", str(work)])
    call("make_result.py", base_args + ["--out", str(work / "result.json")])
    result = common.read_json(work / "result.json")
    if ops:
        record_edit_issues(result, edited)
        if "EDIT_OPS_REJECTED" in (result.get("limits") or []) or "EDIT_PIPELINE_FAILED" in (result.get("limits") or []):
            write_json(work / "result.json", result)
    else:
        if "NO_EDITS_REQUESTED" not in (result.get("limits") or []):
            result.setdefault("limits", []).append("NO_EDITS_REQUESTED")
            write_json(work / "result.json", result)
    result["edits_requested"] = edited["requested"]
    result["edits_applied"] = edited["applied"]
    result["edits_rejected"] = len(edited.get("rejected", []))
    result["export_ok"] = bool(common.read_json(work / "export_verify.json").get("ok"))
    rc, guard = finish_with_guard(case_path, work, result, index_path=work / "paper_index.json")

    verify = common.read_json(work / "export_verify.json") if (work / "export_verify.json").exists() else {"ok": False, "reason": "NO_RENDERER:missing"}
    summary = {
        "status": result["status"],
        "pages": result["page_count"],
        "version": result["version"],
        "edited": edited.get("applied", 0),
        "rejected": len(edited.get("rejected", [])),
        "export_ok": bool(verify.get("ok")),
        "guard": bool(guard.get("ok")),
        "errors": guard.get("errors", []),
    }
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if (guard.get("ok") and result["status"] in ("ok", "partial")) else 2


if __name__ == "__main__":
    sys.exit(main())