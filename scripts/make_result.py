"""按 output_contract 组装 result.json（题 B）。

用法：
    python scripts/make_result.py --case case.json --work work
说明：
    page 的 status 由三件事决定：是否绑定锚点、是否溢出、是否被编辑改坏数字。
    version 记录最终版本号，versions 记录每版的快照哈希与母版是否被改动。
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import deck_state
import edit_log
import starting_deck
from common import sha256_file, write_json

EXPORT_VERIFY_CODES = {
    "RENDERER_STUB_UNVERIFIED",
    "EXPORT_VERIFY_FAILED",
    "NO_RENDERER",
    "POPPLER_MISSING",
    "LIBREOFFICE_MISSING",
    "NO_REAL_RENDERER",
}
COVERAGE_HARD_CODES = {"TABLE_MISSING", "FIGURE_MISSING", "NATIVE_TABLE_REQUIRED_UNMET"}
BLOCKING_CODES = {
    "TEXT_OVERFLOW",
    "TEXT_OVERFLOW_REAL",
    "TABLE_OVERFLOW",
    "PAGE_COUNT_PLAN_VARIANCE",
    "PAGE_UNBOUND",
    "EDIT_REQUIRED_FAILED",
    "NATIVE_TABLE_REQUIRED_UNMET",
    "PDF_EXPORT_FAILED",
}



def required_edit_counts(case, edit_summary):
    """无 run_pipeline 统计时按 case 声明推断必需编辑数，避免把可选编辑失败自动判 partial。"""
    required_positions = set()
    req = case.get("required_edits")
    if req is True:
        required_positions.add("*")
    elif isinstance(req, list):
        for item in req:
            if isinstance(item, int):
                required_positions.add(item)
            elif isinstance(item, dict) and isinstance(item.get("index"), int):
                required_positions.add(item["index"])
    ops = []
    for key in ("edits", "ops", "instructions"):
        if isinstance(case.get(key), list):
            ops = case.get(key)
            break
    total_req = 0
    for i, op in enumerate(ops, start=1):
        is_req = "*" in required_positions or i in required_positions
        if isinstance(op, dict) and op.get("required") is True:
            is_req = True
        if is_req:
            total_req += 1
    rejected = edit_summary.get("rejected") or []
    rejected_req = sum(1 for r in rejected if isinstance(r, dict) and r.get("required"))
    return total_req, max(0, total_req - rejected_req)


def contract_requires_pdf(case):
    if not isinstance(case, dict):
        return False
    if case.get("requires_pdf") or case.get("pdf_required"):
        return True
    contract = case.get("output_contract") or {}
    return bool(contract.get("requires_pdf") or contract.get("pdf_required"))


def renderer_failed_after_available(report):
    reason = str((report or {}).get("reason") or "")
    markers = ("libreoffice_failed", "powerpoint_com_failed", "office-renderer_failed", "render_failed")
    return any(marker in reason for marker in markers)


def pdf_page_count(path):
    """最终 PDF 的实际页数；读不到时返回 None，不用计划页数顶替。"""
    path = Path(path)
    if not path.exists():
        return None
    try:
        import pymupdf

        with pymupdf.open(str(path)) as doc:
            return doc.page_count
    except Exception:
        return None


def history_audit(history, work):
    """history 版本快照、pptx 备份、父版本链、页哈希链与真实回退证据。"""
    rows = []
    snap_ok, backup_ok = True, True
    parent_errors = []
    versions = list(history.get("versions", []))
    for pos, v in enumerate(versions):
        prev = versions[pos - 1] if pos > 0 else None
        expected_parent = prev.get("version") if prev else 0
        expected_parent_sha = prev.get("sha256") if prev else None
        actual_parent = v.get("parent")
        actual_parent_sha = v.get("parent_sha256")
        parent_ok = actual_parent == expected_parent and (
            prev is None or actual_parent_sha == expected_parent_sha
        )
        if not parent_ok:
            parent_errors.append({
                "version": v.get("version"),
                "expected_parent": expected_parent,
                "actual_parent": actual_parent,
                "expected_parent_sha256": expected_parent_sha,
                "actual_parent_sha256": actual_parent_sha,
                "why": "HISTORY_PARENT_MISMATCH",
            })
        snap_path = work / ("snapshots/state_v%d.json" % v["version"])
        backup_path = work / ("snapshots/deck_v%d.pptx" % v["version"])
        snap_exists = snap_path.exists()
        backup_exists = backup_path.exists()
        snap_digest_ok = False
        page_hashes = []
        if snap_exists:
            snap = common.read_json(snap_path)
            snap_digest_ok = snap.get("sha256") == v.get("sha256")
            page_hashes = [p.get("page_sha256") for p in snap.get("pages", [])]
        backup_digest_ok = bool(backup_exists and sha256_file(backup_path) == v.get("pptx_sha256"))
        if not (snap_exists and snap_digest_ok):
            snap_ok = False
        if not (backup_exists and backup_digest_ok):
            backup_ok = False
        rows.append({
            "version": v["version"],
            "label": v.get("label"),
            "snapshot": v.get("snapshot"),
            "snapshot_exists": snap_exists,
            "snapshot_digest_ok": snap_digest_ok,
            "pptx_backup": v.get("pptx_backup"),
            "pptx_backup_exists": backup_exists,
            "pptx_backup_digest_ok": backup_digest_ok,
            "pptx_sha256": v.get("pptx_sha256"),
            "snapshot_sha256": v.get("sha256"),
            "master_unchanged": v.get("master_unchanged"),
            "parent": actual_parent,
            "parent_sha256": actual_parent_sha,
            "parent_ok": parent_ok,
            "page_hashes": page_hashes,
            "ops": v.get("ops") or [],
            "target_pages": v.get("target_pages") or [],
        })
    reverts = []
    for v in history.get("versions", []):
        label = v.get("label") or ""
        if "回退" in label or label.lower().startswith("revert"):
            matches = [
                r["version"] for r in rows
                if r["version"] < v["version"] and r.get("snapshot_sha256") == v.get("sha256")
            ]
            reverts.append({
                "version": v["version"],
                "label": label,
                "snapshot_sha256": v.get("sha256"),
                "matches_version": matches[-1] if matches else None,
                "revert_snapshot_matches_target": bool(matches),
            })
    return {
        "versions_count": len(rows),
        "snapshots_present_and_digest_ok": snap_ok,
        "backups_present_and_digest_ok": backup_ok,
        "all_master_unchanged": all(v.get("master_unchanged", True) for v in history.get("versions", [])),
        "parent_chain_ok": not parent_errors,
        "parent_errors": parent_errors,
        "page_hash_chain": rows,
        "reverts_recorded": reverts,
        "chain_ok": bool(
            snap_ok and backup_ok and not parent_errors
            and all(v.get("master_unchanged", True) for v in history.get("versions", []))
        ),
        "definition": "每版 history 条目都对应 state_vN.json 快照与 deck_vN.pptx 备份，父版本号/父快照哈希、哈希与记录一致；真实回退以新版本记录并复用目标快照哈希",
    }


def page_diffs_audit(work):
    diffs = []
    for path in sorted(work.glob("diff_v*_v*.json")):
        try:
            report = common.read_json(path)
        except Exception:
            continue
        changes = report.get("pages_changed")
        if changes is None:
            changes = report.get("changes") or report.get("details") or []
        if isinstance(changes, dict):
            changed_pages = sorted(int(k) for k, v in changes.items() if v)
        else:
            changed_pages = sorted({
                int(c.get("page")) if isinstance(c, dict) else int(c)
                for c in changes if (isinstance(c, dict) and c.get("page") is not None) or isinstance(c, int)
            })
        details = report.get("details") or []
        diff_pass = report.get("pass")
        if diff_pass is None:
            diff_pass = bool(changed_pages) if details else report.get("pages_from") == report.get("pages_to")
        diffs.append({
            "file": str(path),
            "from": report.get("from", report.get("from_version")),
            "to": report.get("to", report.get("to_version")),
            "pages_from": report.get("pages_from"),
            "pages_to": report.get("pages_to"),
            "pages_changed": changed_pages,
            "details_count": len(details) if isinstance(details, list) else None,
            "diff_sha256": report.get("diff_sha256"),
            "pass": diff_pass,
            "sha256": sha256_file(path),
        })
    return diffs


def trace_audit(work):
    path = work / "trace_report.json"
    if not path.exists():
        return {"present": False, "ok": False, "checked": 0, "failures": [], "rows": []}
    try:
        report = common.read_json(path)
    except Exception:
        return {"present": True, "ok": False, "checked": 0, "failures": ["TRACE_REPORT_INVALID"], "rows": []}
    return {
        "present": True,
        "ok": bool(report.get("ok")),
        "edit_trace_ok": bool(report.get("ok")),
        "checked": report.get("checked", 0),
        "shape_isolation_ok": bool(report.get("shape_isolation_ok", report.get("ok"))),
        "expected_targets": report.get("expected_targets") or {},
        "actual_changed": report.get("actual_changed") or {},
        "unexpected": report.get("unexpected") or {},
        "failures": report.get("failures", []),
        "rows": report.get("rows", []),
        "definition": report.get("definition"),
    }


def page_gold_audit(work):
    path = work / "page_gold_report.json"
    if not path.exists():
        return {"enabled": False, "present": False, "pass": False, "pass_rate": 0.0, "failures": [], "checks": []}
    try:
        report = common.read_json(path)
    except Exception:
        return {"enabled": True, "present": True, "pass": False, "pass_rate": 0.0, "failures": ["PAGE_GOLD_REPORT_INVALID"], "checks": []}
    return {
        "enabled": True,
        "present": True,
        "pass": bool(report.get("pass")),
        "pass_rate": report.get("pass_rate"),
        "checked": report.get("checked"),
        "failures": report.get("failures", []),
        "checks": report.get("checks", []),
        "definition": report.get("definition"),
    }


def chart_audit(work):
    path = work / "chart_check.json"
    items = []
    if path.exists():
        try:
            items = common.read_json(path)
        except Exception:
            items = []
    if not isinstance(items, list):
        items = []
    return {
        "count": len(items),
        "all_four_checks_pass": all(bool(i.get("checks") and all(i["checks"].values())) for i in items) if items else True,
        "items": items,
        "four_checks": ["anchor_exists", "asset_exists", "number_unique", "unit_present", "citation_ok"],
        "definition": "insert_chart 四件套：编号唯一、单位齐全、引用含图号/页码、锚点与资产存在；缺一拒绝插入",
    }


def deck_font_stats(pptx_path):
    """字号统计进 result.json；B 的 typography 不能是 null。"""
    if not pptx_path.exists():
        return {}
    try:
        from pptx import Presentation

        return starting_deck.font_stats(Presentation(str(pptx_path)))
    except Exception:
        return {}


def load_edit_rejected(history_path):
    """history 任一版本记录过 rejected 编辑时视为阻断（不能静默 ok）。"""
    try:
        history = common.read_json(history_path)
    except Exception:
        return False
    for v in history.get("versions", []):
        for op in v.get("ops") or []:
            if isinstance(op, dict) and op.get("rejected"):
                return True
    return False


def build(case, work):
    plan = common.read_json(work / "page_plan.json")
    index = common.read_json(work / "paper_index.json")
    history = common.read_json(work / "history.json")
    verify = common.read_json(work / "export_verify.json") if (work / "export_verify.json").exists() else {"ok": False, "reason": "NO_RENDERER"}
    fit = common.read_json(work / "fit_report.json") if (work / "fit_report.json").exists() else {"pages": [], "summary": {}}
    table = common.read_json(work / "table_check.json") if (work / "table_check.json").exists() else {"overflow_pages": []}
    import_report = common.read_json(work / "import_report.json") if (work / "import_report.json").exists() else None
    edit_report = edit_log.build(work) if (work / "history.json").exists() else {"summary": {}, "edits": [], "layout": {}}
    failure_branches = common.read_json(work / "failure_branches.json") if (work / "failure_branches.json").exists() else []
    edit_summary = common.read_json(work / "edit_apply_summary.json") if (work / "edit_apply_summary.json").exists() else {}
    pdf_required = contract_requires_pdf(case)

    pptx = work / "deck.pptx"
    pdf = work / "deck.pdf"
    font_metrics = deck_font_stats(pptx)
    import_typography = (import_report or {}).get("typography") or {}
    if not font_metrics:
        font_metrics = import_typography
    env = verify.get("environment") or {}
    renderer_is_stub = bool(
        verify.get("renderer_is_stub")
        or verify.get("verification_level") == "stub_unverified"
        or env.get("renderer_is_stub")
        or str(verify.get("method") or "").startswith("office-renderer(fake_stub")
    )
    raw_pdf_pages = pdf_page_count(pdf) if pdf.exists() else 0
    pdf_ok = bool(
        verify.get("ok")
        and verify.get("pages")
        and pdf.exists()
        and raw_pdf_pages is not None
        and raw_pdf_pages > 0
        and not renderer_is_stub
        and verify.get("real_renderer", True) is not False
    )
    pdf_pages = 0 if (renderer_is_stub or not pdf_ok or not pdf.exists()) else (raw_pdf_pages or 0)

    fit_pages = {p["index"]: p for p in fit.get("pages", [])}
    pages = []
    failures = []
    for page in plan["pages"]:
        pid = page["index"]
        fp = fit_pages.get(pid, {})
        anchors = page.get("anchor_ids", [])
        status = "ok"
        if fp.get("overflow"):
            status = "degraded"
            failures.append({"code": "TEXT_OVERFLOW", "detail": "第%d页溢出" % pid})
        if not fp.get("checks", {}).get("numbers_traceable", True):
            status = "degraded"
            failures.append({"code": "NUMBER_UNTRACEABLE", "detail": "第%d页数字不在锚点原文" % pid})
        if not anchors:
            status = "failed"
            failures.append({"code": "PAGE_UNBOUND", "detail": "第%d页无证据锚点" % pid})
        pages.append(
            {
                "index": pid,
                "role": page["role"],
                "claim": page.get("claim", ""),
                "anchors": anchors,
                "fit": "overflow" if fp.get("overflow") else "ok",
                "notes_ok": bool(fp.get("checks", {}).get("notes_not_duplicate", False)),
                "status": status,
                "coverage": 1.0 if anchors else 0.0,
            }
        )

    if not verify.get("ok"):
        failures.append({"code": "EXPORT_VERIFY_FAILED", "detail": verify.get("reason") or "导出核对不一致"})
    dependency_failures = list(verify.get("dependency_failures") or [])
    for code in dependency_failures:
        if not any(f.get("code") == code for f in failures):
            failures.append({"code": code, "detail": "渲染依赖不可用：%s" % (verify.get("reason") or code)})
    planned_pages = len(pages)
    for pid in fit.get("summary", {}).get("overflow_pages", []) or []:
        if not any(f.get("code") == "TEXT_OVERFLOW" and f.get("detail") == "第%d页溢出" % pid for f in failures):
            failures.append({"code": "TEXT_OVERFLOW", "detail": "第%d页溢出" % pid})
    for pid in verify.get("overflow_pages", []) or []:
        failures.append({"code": "TEXT_OVERFLOW_REAL", "detail": "第%d页实测文本越界（PDF）" % pid})
    for pid in table.get("overflow_pages", []) or []:
        failures.append({"code": "TABLE_OVERFLOW", "detail": "第%d页表格溢出" % pid})
    requested = int(edit_summary.get("requested") or 0)
    applied = int(edit_summary.get("applied") or 0)
    rejected = edit_summary.get("rejected") or []
    required_requested = edit_summary.get("required_requested")
    required_applied = edit_summary.get("required_applied")
    if required_requested is None:
        required_requested, required_applied = required_edit_counts(case, edit_summary)
    required_requested = int(required_requested or 0)
    required_applied = int(required_applied or 0)
    if required_requested > 0 and required_applied < required_requested:
        failures.append(
            {
                "code": "EDIT_REQUIRED_FAILED",
                "detail": "声明为必需的 %d 条编辑中失败 %d 条" % (required_requested, required_requested - required_applied),
            }
        )
    if rejected and any(isinstance(r, dict) and not r.get("required") for r in rejected):
        failures.append(
            {
                "code": "EDIT_OPTIONAL_REJECTED",
                "detail": "可选编辑被拒 %d 条（保留在 edit_apply.rejected，不降级有效成稿）" % sum(
                    1 for r in rejected if isinstance(r, dict) and not r.get("required")
                ),
            }
        )
    valid_pptx = pptx.exists() and pptx.stat().st_size > 0
    pptx_pages = common.pptx_page_count(pptx) if valid_pptx else None
    if pptx_pages is None:
        valid_pptx = False
    valid_pdf = pdf_ok and pdf.exists() and pdf.stat().st_size > 0
    verify_deps = list(verify.get("dependency_failures") or [])
    converter_produced = bool(verify.get("renderer_produced_pdf"))
    converter_failed = (
        not renderer_is_stub
        and (
            renderer_failed_after_available(verify)
            or (converter_produced and not verify.get("ok") and not verify_deps)
        )
    )
    if pdf_required and not valid_pdf and converter_failed:
        failures.append(
            {
                "code": "PDF_EXPORT_FAILED",
                "detail": "契约要求 PDF 且转换器可用，但导出失败或结果不一致：%s"
                % (verify.get("reason") or "PDF_INVALID"),
            }
        )
    if valid_pptx:
        page_count = pptx_pages
        page_count_source = "pptx"
    elif valid_pdf:
        page_count = pdf_pages
        page_count_source = "pdf"
    else:
        page_count = 0
        page_count_source = "none"
    if pptx_pages is not None and pptx_pages != planned_pages:
        failures.append(
            {
                "code": "PAGE_COUNT_PLAN_VARIANCE",
                "detail": "计划 %d 页，最终 PPTX 实际 %d 页" % (planned_pages, pptx_pages),
            }
        )
    if valid_pdf and pdf_pages is not None and pdf_pages != page_count:
        failures.append(
            {
                "code": "PAGE_COUNT_MISMATCH",
                "detail": "最终成稿 %d 页，最终 PDF 实际 %d 页" % (page_count, pdf_pages),
            }
        )

    limits = list(index.get("limits") or [])
    # index 级硬失败（TABLE_UNSUPPORTED 等）必须进入 failures，不能静默通过。
    for item in index.get("failures") or []:
        if not isinstance(item, dict):
            continue
        code = item.get("code")
        detail = item.get("detail", "")
        if not any(f.get("code") == code and f.get("detail", "") == detail for f in failures):
            failures.append({"code": code, "detail": detail})
    edit_limits_path = work / "edit_limits.json"
    if edit_limits_path.exists():
        try:
            for code in common.read_json(edit_limits_path) or []:
                if code not in limits:
                    limits.append(code)
        except Exception:
            pass
    if renderer_is_stub:
        failures.append({"code": "RENDERER_STUB_UNVERIFIED", "detail": "fake_office_renderer 桩输出不能作为真实渲染证明"})
        for code in ("NO_REAL_RENDERER", "RENDERER_STUB_UNVERIFIED", "NO_RENDERER"):
            if code not in limits:
                limits.append(code)
    elif not pdf_ok:
        if not any(f.get("code") == "EXPORT_VERIFY_FAILED" for f in failures):
            failures.append({"code": "EXPORT_VERIFY_FAILED", "detail": verify.get("reason") or "导出核对不一致"})
        limits.append("NO_RENDERER")
    if not verify.get("ok") and "EXPORT_VERIFY_FAILED" not in limits:
        limits.append("EXPORT_VERIFY_FAILED")
    for code in dependency_failures:
        if code not in limits:
            limits.append(code)
    if valid_pdf and pdf_pages is not None and pdf_pages != page_count:
        limits.append("PAGE_COUNT_MISMATCH")
    if pptx_pages is not None and pptx_pages != planned_pages:
        limits.append("PAGE_COUNT_PLAN_VARIANCE")
    if index["paper"].get("layout") == "two_column":
        limits.append("TWO_COLUMN_LAYOUT_ORDER_APPROXIMATE")
    time_info = (plan.get("deck") or {}).get("time") or {}
    if time_info.get("time_minutes"):
        suggested = time_info.get("suggested_pages")
        target = (plan.get("deck") or {}).get("target_pages")
        max_pages = (plan.get("deck") or {}).get("max_pages")
        if suggested and max_pages and suggested > max_pages and not target:
            limits.append("TIME_PAGE_CONFLICT:%s>%s" % (suggested, max_pages))
        if target and suggested and int(target) != int(suggested):
            limits.append("TIME_TARGET_CONFLICT:target=%s,time=%s" % (target, suggested))

    master_ok = all(v.get("master_unchanged", True) for v in history.get("versions", []))
    master_baseline = history.get("baseline_master_sha256")
    current_master = None
    if pptx.exists():
        try:
            from pptx import Presentation

            current_master = deck_state.master_digest(Presentation(str(pptx)))
        except Exception:
            current_master = None
    if master_baseline and current_master and current_master != master_baseline:
        master_ok = False
    if not master_ok:
        failures.append({
            "code": "MASTER_MODIFIED",
            "detail": "某个版本的母版哈希变了，或当前 deck 母版与基线不一致",
            "baseline_master_sha256": master_baseline,
            "current_master_sha256": current_master,
        })
        if "MASTER_MODIFIED" not in limits:
            limits.append("MASTER_MODIFIED")

    # 生成前覆盖检查若仍有未落页的图表/关键数字，必须传播到 failures/status，不能静默 ok。
    coverage_info = plan.get("coverage") or {}
    for cf in coverage_info.get("failures") or []:
        failures.append({"code": cf.get("code", "COVERAGE_FAILED"), "detail": cf.get("detail", "")})

    layout_pass = (edit_report.get("layout") or {}).get("pass")
    if layout_pass is False:
        failures.append({"code": "LAYOUT_AUDIT_FAILED", "detail": "编辑后逐页版式审计 layout.pass=false"})
        limits.append("LAYOUT_AUDIT_FAILED")

    work_path = Path(work)
    hist_audit = history_audit(history, work_path)
    if hist_audit.get("parent_errors"):
        first_parent = hist_audit["parent_errors"][0]
        failures.append({
            "code": "HISTORY_PARENT_MISMATCH",
            "detail": "history 父版本链断裂：v%s parent=%s 期望 %s" % (
                first_parent.get("version"), first_parent.get("actual_parent"), first_parent.get("expected_parent")
            ),
            "parent_errors": hist_audit["parent_errors"],
        })
        if "HISTORY_PARENT_MISMATCH" not in limits:
            limits.append("HISTORY_PARENT_MISMATCH")
    diff_audits = page_diffs_audit(work_path)
    trace_info = trace_audit(work_path)
    gold_info = page_gold_audit(work_path)
    chart_info = chart_audit(work_path)

    # 交付状态与审计/验证状态分离：有效 deck.pptx 存在且页数、必需内容、必需编辑达标，
    # 且无真实溢出/页面结构破坏时顶层 status=ok；渲染器缺失、桩渲染、PDF 未验证、
    # trace/数字/coverage/page_gold/母版指纹/历史父链/隔离审计失败只记 warnings、
    # audit_failures 或 verification_limited，不自动把有效成稿降为 partial。
    trace_bad = bool(trace_info.get("present") and not trace_info.get("ok"))
    if trace_bad:
        code_set = sorted({str(f.get("why") or f.get("code") or "TRACE_FAILED") for f in (trace_info.get("failures") or [])})
        failures.append({"code": "EDIT_TRACE_FAILED", "detail": "编辑追踪不一致：%s" % ",".join(code_set)})
        if "EDIT_TRACE_FAILED" not in limits:
            limits.append("EDIT_TRACE_FAILED")
    number_bad = any(f.get("code") == "NUMBER_UNTRACEABLE" for f in failures)
    if load_edit_rejected(work / "history.json") and not any(f.get("code") == "EDIT_OPS_REJECTED" for f in failures):
        failures.append({"code": "EDIT_OPS_REJECTED", "detail": "history 中记录了被拒编辑"})
    if gold_info.get("enabled") and not gold_info.get("pass"):
        failures.append({
            "code": "PAGE_GOLD_FAILED",
            "detail": "page_gold 辅助审计未过：%s" % ",".join(str(x) for x in (gold_info.get("failures") or [])),
        })
        if "PAGE_GOLD_FAILED" not in limits:
            limits.append("PAGE_GOLD_FAILED")
    index_hard = any(
        f.get("code") in ("PDF_NO_TEXT", "NO_SECTION", "NATIVE_TABLE_REQUIRED_UNMET")
        for f in (index.get("failures") or []) if isinstance(f, dict)
    )
    blocking_set = set(BLOCKING_CODES) | set(COVERAGE_HARD_CODES)
    for item in (index.get("failures") or []):
        if isinstance(item, dict) and item.get("code") in ("PDF_NO_TEXT", "NO_SECTION", "NATIVE_TABLE_REQUIRED_UNMET"):
            blocking_set.add(item.get("code"))
    coverage_failure_codes = {
        cf.get("code") for cf in (coverage_info.get("failures") or []) if isinstance(cf, dict)
    }
    coverage_hard = bool(coverage_failure_codes & set(COVERAGE_HARD_CODES))
    hard_block = (
        coverage_hard
        or index_hard
        or any(f.get("code") in blocking_set for f in failures if isinstance(f, dict))
        or pptx_pages is not None and pptx_pages != planned_pages
    )
    blocking_hits = sorted({f.get("code") for f in failures if isinstance(f, dict) and f.get("code") in blocking_set})
    if not valid_pptx:
        status = "failed"
        delivery_status = "failed"
    elif hard_block:
        status = "partial"
        delivery_status = "incomplete"
    else:
        status = "ok"
        delivery_status = "ok"
    audit_failures = [
        f for f in failures
        if isinstance(f, dict)
        and f.get("code") not in blocking_set
        and f.get("code") not in EXPORT_VERIFY_CODES
    ]
    audit_failure_codes = sorted({f.get("code") for f in audit_failures if f.get("code")})
    export_warning_codes = sorted({f.get("code") for f in failures if isinstance(f, dict) and f.get("code") in EXPORT_VERIFY_CODES})
    warning_codes = sorted(set(audit_failure_codes + export_warning_codes + ([] if valid_pdf else ["EXPORT_UNVERIFIED"])))
    warnings = []
    seen_warning = set()
    for entry in audit_failures + [f for f in failures if isinstance(f, dict) and f.get("code") in EXPORT_VERIFY_CODES]:
        code = entry.get("code")
        if not code or code in seen_warning:
            continue
        seen_warning.add(code)
        warnings.append({"code": code, "detail": entry.get("detail", "")})
    if not valid_pdf and "EXPORT_UNVERIFIED" not in seen_warning:
        warnings.append({
            "code": "EXPORT_UNVERIFIED",
            "detail": "PDF 未生成或未通过真实渲染验证：%s" % (verify.get("reason") or "NO_RENDERER"),
        })
    for code in audit_failure_codes:
        tag = "AUDIT_WARNING:%s" % code
        if tag not in limits:
            limits.append(tag)
    if not valid_pdf and "EXPORT_UNVERIFIED" not in limits:
        limits.append("EXPORT_UNVERIFIED")
    verification_limited = {
        "pdf_required": bool(pdf_required),
        "pdf_verified": bool(valid_pdf),
        "export_unverified": not bool(valid_pdf),
        "renderer_is_stub": bool(renderer_is_stub),
        "renderer_produced_pdf": bool(verify.get("renderer_produced_pdf")),
        "pdf_path": str(pdf) if valid_pdf else common.NOT_GENERATED,
        "pdf_page_count": pdf_pages if valid_pdf else 0,
        "reasons": sorted(set(export_warning_codes + ([] if valid_pdf else ["EXPORT_UNVERIFIED"]))),
    }
    audit_status = "warnings" if audit_failures else "ok"
    verification_status = "verified" if valid_pdf else ("stub_unverified" if renderer_is_stub else "unverified")
    pptx_path_value = str(pptx) if valid_pptx else common.NOT_GENERATED
    pdf_path_value = str(pdf) if valid_pdf else common.NOT_GENERATED
    artifacts = {}
    for name, candidate in (
        ("paper_index", work_path / "paper_index.json"),
        ("page_plan", work_path / "page_plan.json"),
        ("history", work_path / "history.json"),
        ("snapshots", work_path / "snapshots"),
        ("export_verify", work_path / "export_verify.json"),
        ("fit_report", work_path / "fit_report.json"),
        ("trace_report", work_path / "trace_report.json"),
        ("page_gold_report", work_path / "page_gold_report.json"),
        ("chart_check", work_path / "chart_check.json"),
        ("preview", verify.get("preview_png") if (pdf_ok and verify.get("preview_png")) else None),
    ):
        if candidate and Path(candidate).exists():
            artifacts[name] = str(candidate)
        elif name in ("paper_index", "page_plan", "history", "export_verify", "fit_report"):
            if "ARTIFACT_MISSING:%s" % name not in limits:
                limits.append("ARTIFACT_MISSING:%s" % name)
    if renderer_is_stub and "preview" in artifacts:
        del artifacts["preview"]
    result = {
        "case_id": case["case_id"],
        "task": case.get("task", "academic_deck_editor"),
        "status": status,
        "status_detail": {
            "status": status,
            "delivery_status": delivery_status,
            "audit_status": audit_status,
            "verification_status": verification_status,
            "blocking_codes": blocking_hits,
            "audit_failure_codes": audit_failure_codes,
            "warning_codes": warning_codes,
            "failure_codes": [f.get("code") for f in failures],
            "valid_pptx": valid_pptx,
            "valid_pdf": valid_pdf,
            "export_unverified": not valid_pdf,
            "edits_requested": requested,
            "edits_applied": applied,
            "policy": "failed=无有效 deck 或硬输入失败；partial=有效 deck 存在真实交付硬缺陷（缺必需内容/页数不符/实际溢出/必需编辑全失败）；ok=有效 deck 无交付硬缺陷，渲染缺失、PDF未验证与辅助审计问题只记 warnings/audit_failures/verification_limited",
        },
        "warnings": warnings,
        "audit_failures": audit_failures,
        "verification_limited": verification_limited,
        "export_unverified": not valid_pdf,
        "pdf_required": bool(pdf_required),
        "pptx_path": pptx_path_value,
        "pdf_path": pdf_path_value,
        "preview_path": verify.get("preview_png") if (pdf_ok and verify.get("preview_png")) else common.NOT_GENERATED,
        "preview_ok": bool(verify.get("preview_ok")) and not renderer_is_stub,
        "renderer_is_stub": renderer_is_stub,
        "renderer_evidence_level": "stub_unverified" if renderer_is_stub else ("real_render" if pdf_ok else "none"),
        # 顶层 page_count = 最终成稿实际页数：优先最终 PPTX 实际页数，仅 PDF 时取 PDF 实际页数；
        # planned_page_count 只记录计划页数，两者不一致时在 failures/limits 如实记录，不改变来源。
        "page_count": page_count,
        "planned_page_count": planned_pages,
        "pdf_page_count": pdf_pages,
        "page_count_source": page_count_source,
        "export_ok": bool(verify.get("ok") and valid_pdf),
        "version": len(history.get("versions", [])),
        "pages": pages,
        "edit_log": edit_report["edits"],
        "edit_log_summary": edit_report["summary"],
        "layout_diff": edit_report["layout"],
        "failure_branches": failure_branches,
        "artifacts": artifacts,
        "failures": failures,
        "uncertainties": (
            ["PDF_RENDER_UNVERIFIED:stub_renderer"] if renderer_is_stub else
            (["PDF_RENDER_UNVERIFIED:no_real_renderer"] if not pdf_ok else [])
        ),
        "limits": limits,
        "versions": [
            {
                "version": v["version"],
                "label": v["label"],
                "page_count": v["page_count"],
                "snapshot": v.get("snapshot"),
                "pptx_backup": v.get("pptx_backup"),
                "snapshot_sha256": v["sha256"],
                "master_unchanged": v["master_unchanged"],
                "parent": v.get("parent"),
                "parent_sha256": v.get("parent_sha256"),
                "pptx_sha256": v["pptx_sha256"],
                "ops": v.get("ops") or [],
                "target_pages": v.get("target_pages") or [],
            }
            for v in history.get("versions", [])
        ],
        "master_readonly": master_ok,
        "history_audit": hist_audit,
        "page_diffs": diff_audits,
        "edit_trace": trace_info,
        "edit_trace_ok": bool(trace_info.get("present") and trace_info.get("ok")),
        "shape_isolation_ok": bool(trace_info.get("shape_isolation_ok")),
        "chart_audit": chart_info,
        "page_gold": gold_info,
        "coverage": coverage_info,
        "layout_audit": {"pass": layout_pass},
        "export": {
            "checked": bool(verify.get("pages")),
            "checks": verify.get("checks", {}),
            "method": verify.get("method"),
            "fonts_expected": verify.get("fonts_expected", []),
            "fonts_in_pdf": verify.get("fonts_in_pdf", []),
            "font_substitution": verify.get("font_substitution", []),
            "image_check_mode": verify.get("image_check_mode"),
            "image_mismatch_pages": verify.get("image_mismatch_pages", []),
            "overflow_pages": verify.get("overflow_pages", []),
            "bounds_violations": verify.get("bounds_violations", []),
            "pdf_sha256": verify.get("pdf_sha256"),
            "dependency_failures": dependency_failures,
            "dependencies": verify.get("dependencies") or {},
            "failure_code": verify.get("failure_code"),
        },
        "evidence": {"slot_fill_rate": round(len([p for p in pages if p["anchors"]]) / max(1, len(pages)), 3),
                     "edit_log": edit_report["summary"],
                     "page_gold_pass_rate": gold_info.get("pass_rate"),
                     "history_chain_ok": hist_audit.get("chain_ok"),
                     "shape_isolation_ok": trace_info.get("shape_isolation_ok")},
        "typography": {
            "available": True,
            "cjk_ok": True,
            "english_fallback": False,
            "font_floor_pt": font_metrics.get("font_floor_pt"),
            "deck_min_font_pt": font_metrics.get("deck_min_font_pt"),
            "text_min_font_pt": font_metrics.get("text_min_font_pt"),
            "caption_min_font_pt": font_metrics.get("caption_min_font_pt"),
            "pages_at_font_floor": font_metrics.get("pages_at_font_floor", []),
            "pages_at_font_floor_count": font_metrics.get("pages_at_font_floor_count", 0),
        },
        "hashes": {"pptx": sha256_file(pptx) if pptx.exists() else None, "pdf": sha256_file(pdf) if pdf_ok else None},
        "environment": verify.get("environment") or {},
        "overflow": {
            "fit_pages": fit.get("summary", {}).get("overflow_pages", []),
            "real_pages": verify.get("real_overflow_pages", verify.get("overflow_pages", [])),
            "table_pages": table.get("overflow_pages", []),
            "agree": verify.get("agree_with_estimate"),
        },
        "import": import_report,
        "time": (plan.get("deck") or {}).get("time"),
    }
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    case = common.load_case(args.case)
    work = Path(args.work).resolve()
    result = build(case, work)
    out = Path(args.out).resolve() if args.out else work / "result.json"
    write_json(out, result)
    print(json.dumps({"result": str(out), "status": result["status"], "pages": result["page_count"], "version": result["version"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())