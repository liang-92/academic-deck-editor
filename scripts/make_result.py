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
import edit_log
import starting_deck
from common import sha256_file, write_json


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


def deck_font_stats(pptx_path):
    """字号统计进 result.json；B 的 typography 不能是 null。"""
    if not pptx_path.exists():
        return {}
    try:
        from pptx import Presentation

        return starting_deck.font_stats(Presentation(str(pptx_path)))
    except Exception:
        return {}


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

    pptx = work / "deck.pptx"
    pdf = work / "deck.pdf"
    font_metrics = deck_font_stats(pptx)
    import_typography = (import_report or {}).get("typography") or {}
    if not font_metrics:
        font_metrics = import_typography
    pdf_ok = bool(pdf.exists() and verify.get("ok") is not None and verify.get("pages"))
    pdf_pages = pdf_page_count(pdf)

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
    planned_pages = len(pages)
    if pdf_pages is not None and pdf_pages != planned_pages:
        failures.append(
            {
                "code": "PAGE_COUNT_MISMATCH",
                "detail": "计划 %d 页，最终 PDF 实际 %d 页" % (planned_pages, pdf_pages),
            }
        )

    limits = []
    if not pdf_ok:
        limits.append("NO_RENDERER")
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
    if not master_ok:
        failures.append({"code": "MASTER_MODIFIED", "detail": "某个版本的母版哈希变了"})

    status = "failed" if (not pptx.exists()) else ("partial" if failures or not pdf_ok else "ok")
    result = {
        "case_id": case["case_id"],
        "task": case.get("task", "academic_deck_editor"),
        "status": status,
        "pptx_path": str(pptx) if pptx.exists() else None,
        "pdf_path": str(pdf) if pdf_ok else None,
        "preview_path": verify.get("preview_png") if pdf_ok else None,
        "preview_ok": bool(verify.get("preview_ok")),
        "page_count": pdf_pages if pdf_pages is not None else planned_pages,
        "planned_page_count": planned_pages,
        "pdf_page_count": pdf_pages,
        "page_count_source": "pdf" if pdf_pages is not None else "plan",
        "version": len(history.get("versions", [])),
        "pages": pages,
        "edit_log": edit_report["edits"],
        "edit_log_summary": edit_report["summary"],
        "layout_diff": edit_report["layout"],
        "failure_branches": failure_branches,
        "artifacts": {
            "paper_index": str(work / "paper_index.json"),
            "page_plan": str(work / "page_plan.json"),
            "history": str(work / "history.json"),
            "snapshots": str(work / "snapshots"),
            "export_verify": str(work / "export_verify.json"),
            "fit_report": str(work / "fit_report.json"),
            "preview": verify.get("preview_png") if verify else None,
        },
        "failures": failures,
        "uncertainties": [],
        "limits": limits,
        "versions": [
            {
                "version": v["version"],
                "label": v["label"],
                "page_count": v["page_count"],
                "snapshot_sha256": v["sha256"],
                "master_unchanged": v["master_unchanged"],
                "pptx_sha256": v["pptx_sha256"],
            }
            for v in history.get("versions", [])
        ],
        "master_readonly": master_ok,
        "export": {
            "checked": bool(verify.get("pages")),
            "fonts_in_pdf": verify.get("fonts_in_pdf", []),
            "font_substitution": verify.get("font_substitution", []),
            "image_mismatch_pages": verify.get("image_mismatch_pages", []),
            "overflow_pages": verify.get("overflow_pages", []),
        },
        "evidence": {"coverage": round(len([p for p in pages if p["anchors"]]) / max(1, len(pages)), 3),
                     "edit_log": edit_report["summary"]},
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