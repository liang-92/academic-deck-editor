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
import os
import shutil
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
        import insert_chart
        anchors = index.get("anchors") or {}
        for figure in candidates:
            anchor = anchors.get(figure["id"]) or {}
            unit = insert_chart.infer_unit(anchor, figure)
            if unit:
                ops.append({"op": "insert_chart", "page": method_page["index"],
                            "anchor": figure["id"], "unit": unit})
                break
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


def collect_case_ops(case):
    """case 的 edits/ops/instructions 统一收集（可为字符串/对象数组）；键存在但为空视为零编辑。"""
    for key in ("edits", "ops", "instructions"):
        if key in case and case.get(key) is not None:
            raw = case.get(key)
            if isinstance(raw, list):
                return list(raw)
            if isinstance(raw, dict):
                return [raw]
            if isinstance(raw, str):
                return [raw]
            return []
    return []


def prepare_translations(case, case_dir, work):
    """把 case 声明的 translations/translation_map 文件或字典写入 work/translations.json。"""
    target = work / "translations.json"
    data = {}
    if target.exists():
        try:
            old = common.read_json(target)
            if isinstance(old, (dict, list)):
                data = old
        except Exception:
            data = {}
    for key in ("translations", "translation_map"):
        val = case.get(key)
        if isinstance(val, dict):
            data = val
        elif isinstance(val, str) and val.strip():
            raw = Path(val)
            cands = [raw] if raw.is_absolute() else [case_dir / raw, case_dir / "input" / raw, case_dir.parent / "input" / raw]
            for cand in cands:
                if cand.is_file():
                    try:
                        loaded = common.read_json(cand)
                        if isinstance(loaded, dict):
                            data = loaded.get("translations") if isinstance(loaded.get("translations"), dict) else loaded
                    except Exception:
                        pass
                    break
    if data:
        write_json(target, data)


def _required_positions(case, ops):
    req = case.get("required_edits")
    positions = set()
    if req is True:
        positions.add("*")
    elif isinstance(req, (int,)):
        positions.add(int(req))
    elif isinstance(req, list):
        for item in req:
            if isinstance(item, int):
                positions.add(item)
            elif isinstance(item, str):
                positions.add(("match", item))
            elif isinstance(item, dict):
                positions.add(("dict", item))
    pg = case.get("page_gold") or {}
    if isinstance(pg, dict):
        for key in ("required_edits", "required_ops"):
            sub = pg.get(key)
            if isinstance(sub, list):
                for item in sub:
                    if isinstance(item, int):
                        positions.add(item)
                    elif isinstance(item, str):
                        positions.add(("match", item))
                    elif isinstance(item, dict):
                        positions.add(("dict", item))
        if pg.get("enforce_edits") is True:
            positions.add("*")
    flags = []
    for i, op in enumerate(ops, start=1):
        is_req = "*" in positions or i in positions
        if isinstance(op, dict) and op.get("required") is True:
            is_req = True
        instr = op if isinstance(op, str) else (op.get("instruction") if isinstance(op, dict) else "")
        for pos in positions:
            if isinstance(pos, tuple) and pos[0] == "match" and isinstance(op, dict):
                token = str(pos[1])
                if token == op.get("op") or (instr and token in str(instr)):
                    is_req = True
            if isinstance(pos, tuple) and pos[0] == "match" and isinstance(op, str):
                if str(pos[1]) in op:
                    is_req = True
            if isinstance(pos, tuple) and pos[0] == "dict":
                spec = pos[1]
                if isinstance(op, dict):
                    if all(op.get(k) == v for k, v in spec.items() if k in ("op", "page", "anchor", "instruction")):
                        if any(k in spec for k in ("op", "page", "anchor", "instruction")):
                            is_req = True
        flags.append(bool(is_req))
    return flags


def run_ops(work, ops, case=None):
    """显式执行一组编辑指令并返回计数；空列表直接返回当前版本，不报错。"""
    if not ops:
        history = common.read_json(work / "history.json") if (work / "history.json").exists() else {}
        return {"requested": 0, "applied": 0, "rejected": [], "required_requested": 0, "required_applied": 0,
                "version": len(history.get("versions", [])) or 1, "returncode": 0, "no_op": True}
    write_json(work / "edits.json", ops)
    edit_rc, edit_payload = call("edit_page.py", ["--work", str(work), "--ops", str(work / "edits.json")])
    flags = _required_positions(case or {}, ops)
    applied_list = edit_payload.get("applied", []) or []
    rejected_list = edit_payload.get("rejected", []) or []
    for entry in applied_list + rejected_list:
        if isinstance(entry, dict):
            idx = entry.get("index")
            if idx is None:
                # 兜底按顺序匹配
                entry["required"] = bool(entry.get("required"))
            else:
                entry["required"] = bool(flags[idx - 1]) if 1 <= idx <= len(flags) else bool(entry.get("required"))
    req_total = sum(1 for f in flags if f)
    req_applied = sum(1 for e in applied_list if isinstance(e, dict) and e.get("required"))
    return {
        "requested": len(ops),
        "applied": len(applied_list),
        "rejected": rejected_list,
        "applied_entries": applied_list,
        "required_requested": req_total,
        "required_applied": req_applied,
        "version": edit_payload.get("version"),
        "returncode": edit_rc,
        "no_op": bool(edit_payload.get("no_op")),
    }


def write_edit_summary(work, edit_summary):
    """把本轮编辑请求/生效/拒绝摘要写入工作目录，供 make_result 区分交付硬缺陷与审计告警。"""
    write_json(
        work / "edit_apply_summary.json",
        {
            "requested": int(edit_summary.get("requested") or 0),
            "applied": int(edit_summary.get("applied") or 0),
            "rejected": edit_summary.get("rejected") or [],
            "required_requested": int(edit_summary.get("required_requested") or 0),
            "required_applied": int(edit_summary.get("required_applied") or 0),
            "applied_entries": edit_summary.get("applied_entries") or [],
            "returncode": edit_summary.get("returncode"),
            "no_op": bool(edit_summary.get("no_op")),
            "version": edit_summary.get("version"),
        },
    )


def record_edit_issues(result, edit_summary):
    """记录编辑未全生效的原因（保留 failures/limits 显式记录，不把预期拒绝冒充 applied）。"""
    requested = int(edit_summary.get("requested") or 0)
    rejected = edit_summary.get("rejected") or []
    if not requested:
        return
    if rejected:
        entry = {"code": "EDIT_OPS_REJECTED", "detail": "%d/%d 条编辑未生效" % (len(rejected), requested)}
        if not any(f.get("code") == "EDIT_OPS_REJECTED" for f in (result.get("failures") or [])):
            result.setdefault("failures", []).append(entry)
        if "EDIT_OPS_REJECTED" not in (result.get("limits") or []):
            result.setdefault("limits", []).append("EDIT_OPS_REJECTED")
        if not any(f.get("code") == "EDIT_OPS_REJECTED" for f in (result.get("audit_failures") or [])):
            result.setdefault("audit_failures", []).append(entry)
        if not any(w.get("code") == "EDIT_OPS_REJECTED" for w in (result.get("warnings") or [])):
            result.setdefault("warnings", []).append(entry)
    elif edit_summary.get("applied") != requested or edit_summary.get("returncode") not in (0, None):
        entry = {
            "code": "EDIT_PIPELINE_FAILED",
            "detail": "申请 %d 条，实际生效 %d 条，rc=%s" % (requested, edit_summary.get("applied", 0), edit_summary.get("returncode")),
        }
        if not any(f.get("code") == "EDIT_PIPELINE_FAILED" for f in (result.get("failures") or [])):
            result.setdefault("failures", []).append(entry)
        if "EDIT_PIPELINE_FAILED" not in (result.get("limits") or []):
            result.setdefault("limits", []).append("EDIT_PIPELINE_FAILED")
        if not any(f.get("code") == "EDIT_PIPELINE_FAILED" for f in (result.get("audit_failures") or [])):
            result.setdefault("audit_failures", []).append(entry)
        if not any(w.get("code") == "EDIT_PIPELINE_FAILED" for w in (result.get("warnings") or [])):
            result.setdefault("warnings", []).append(entry)
    detail = result.get("status_detail") or {}
    if detail:
        detail["failure_codes"] = [f.get("code") for f in (result.get("failures") or [])]
        detail["audit_failure_codes"] = sorted(
            {f.get("code") for f in (result.get("audit_failures") or []) if isinstance(f, dict) and f.get("code")}
        )
        detail["warning_codes"] = sorted(
            {w.get("code") for w in (result.get("warnings") or []) if isinstance(w, dict) and w.get("code")}
        )
        if result.get("audit_failures"):
            detail["audit_status"] = "warnings"



def deliver_outputs(work, explicit_out=None):
    out = explicit_out or os.environ.get("ADE_OUTPUT_DIR") or os.environ.get("OUTPUT_DIR")
    out_dir = Path(out).resolve() if out else (Path("/app/output") if Path("/app/output").is_dir() else None)
    if out_dir is None:
        return None
    out_dir.mkdir(parents=True, exist_ok=True)
    for name in ("deck.pptx", "result.json", "deck.pdf", "paper_index.json", "page_plan.json"):
        src = work / name
        if src.exists() and src.is_file():
            dst = out_dir / name
            if src.resolve() != dst.resolve():
                shutil.copy2(src, dst)
    return str(out_dir)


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
    prepare_translations(case, case_path.parent, work)
    raw_ops = collect_case_ops(case)
    # 默认能力：edits/ops/instructions 非空就执行；显式 apply_edits=false 可主动关闭。
    run_edits = bool(raw_ops) and bool(case.get("apply_edits", True))
    if run_edits:
        edit_summary = run_ops(work, raw_ops, case=case)
    else:
        edit_summary = {"requested": 0, "applied": 0, "rejected": [], "required_requested": 0, "required_applied": 0, "version": 1}
    write_edit_summary(work, edit_summary)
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
    deliver_outputs(work, getattr(args, "output", None))
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if (guard.get("ok") and result["status"] in ("ok", "partial")) else 2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", default=None)
    ap.add_argument("--work", default=None)
    ap.add_argument("--profile", default=None)
    ap.add_argument("--output", default=None)
    ap.add_argument("--skip-pdf", action="store_true")
    args = ap.parse_args()

    case_path = common.discover_case_path(args.case)
    work = Path(args.work).resolve() if args.work else Path("/app/work")
    try:
        work.mkdir(parents=True, exist_ok=True)
    except Exception:
        work = Path.cwd() / "work"
        work.mkdir(parents=True, exist_ok=True)
    if case_path is None:
        result = {
            "case_id": "unknown", "task": "academic_deck_editor", "status": "failed",
            "pptx_path": common.NOT_GENERATED, "pdf_path": common.NOT_GENERATED,
            "page_count": 0, "planned_page_count": 0, "pdf_page_count": 0,
            "page_count_source": "none", "version": 0, "pages": [], "artifacts": {},
            "failures": [{"code": "CASE_NOT_FOUND", "detail": "未提供 --case，且 /input/case.json 与 /input/input/case.json 均不存在"}],
            "uncertainties": ["未进入生成阶段，页面级信息不可用"],
            "limits": ["PIPELINE_ABORTED", "no_deck_generated:CASE_NOT_FOUND"], "versions": [],
        }
        write_json(work / "result.json", result)
        deliver_outputs(work, args.output)
        print(json.dumps({"status": "failed", "reason": "CASE_NOT_FOUND", "ok": False}, ensure_ascii=False))
        return 2
    args.case = str(case_path)
    case = common.load_case(case_path)
    work.mkdir(parents=True, exist_ok=True)
    try:
        common.normalize_case_inputs(case, case_path)
    except common.InputResolutionError as exc:
        result = abort(case, work, exc.code)
        result["failures"] = [{"code": exc.code, "detail": exc.detail, "candidates": exc.candidates}]
        write_json(work / "result.json", result)
        deliver_outputs(work, args.output)
        print(json.dumps({"status": "failed", "reason": exc.code, "candidates": exc.candidates, "ok": False}, ensure_ascii=False))
        return 2
    prepare_translations(case, case_path.parent, work)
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

    # edits/ops/instructions 缺省时沿用默认演示编辑；显式空列表 [] 视为“零条编辑”。
    if any(k in case and case.get(k) is not None for k in ("edits", "ops", "instructions")):
        ops = collect_case_ops(case)
    else:
        ops = demo_ops(work)
    edited = run_ops(work, ops, case=case)
    write_edit_summary(work, edited)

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
    result["edit_apply"] = edited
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
    deliver_outputs(work, getattr(args, "output", None))
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if (guard.get("ok") and result["status"] in ("ok", "partial")) else 2


if __name__ == "__main__":
    sys.exit(main())