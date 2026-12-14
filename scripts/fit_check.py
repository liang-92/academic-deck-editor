"""第四步：溢出与内容核对，产出 fit_report.json。

核对项：文本框溢出、数字可回溯、备注不抄正文、要点数与长度、图件与图注在位、
可选的 PDF 渲染核对（文字块越界、字体名、图片对象计数）。

用法：
    python scripts/fit_check.py --work work [--pdf work/deck.pdf] [--strict]
返回：
    stdout 一行 JSON {pages, overflow_pages, number_bad, notes_bad, pdf_checked, status}
退出码：
    0 核对完成；3 --strict 下存在溢出页
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import TextMeasurer, overlap_pairs, sha256_json, write_json

INSET_X = 7.2
INSET_Y = 7.2
LINE_FACTOR = 1.30


def text_shapes(snapshot):
    for page in snapshot["pages"]:
        for sh in page["shapes"]:
            if sh.get("text") and any(t.strip() for t in sh["text"]):
                yield page["index"], sh


def measure_snapshot(snapshot, measurer=None):
    measurer = measurer or TextMeasurer()
    results = {}
    for page in snapshot["pages"]:
        worst = {"shape": None, "ratio": 0.0, "need": 0.0, "have": 0.0}
        for sh in page["shapes"]:
            if not sh.get("text"):
                continue
            sizes = sh.get("font_sizes") or [18]
            size = max(sizes)
            width = max(20.0, sh["width"] - 2 * INSET_X)
            height = max(14.0, sh["height"] - 2 * INSET_Y)
            need = 0.0
            for line in sh["text"]:
                need += measurer.lines_needed(line or " ", size, width) * size * LINE_FACTOR
            need += max(0, len(sh["text"]) - 1) * 6.0
            ratio = need / height if height else 0.0
            if ratio > worst["ratio"]:
                worst = {"shape": sh["name"], "ratio": round(ratio, 3), "need": round(need, 1), "have": round(height, 1)}
        results[page["index"]] = {"overflow": worst["ratio"] > 1.0, "worst": worst}
    return results


SKIP_TEXT_SHAPES = {"T_footer", "T_caption"}


def content_shapes(page):
    for sh in page["shapes"]:
        if sh["name"] in SKIP_TEXT_SHAPES:
            continue
        if sh.get("text") and any(t.strip() for t in sh["text"]):
            yield sh


def content_checks(plan, index, snapshot):
    import_mode = plan.get("mode") == "starting_deck"
    allowed = common.citation_numbers(index)
    anchors = index["anchors"]
    out = {}
    plan_pages = {p["index"]: p for p in plan["pages"]}
    for page in snapshot["pages"]:
        pid = page["index"]
        spec = plan_pages.get(pid, {})
        text = " ".join(t for sh in content_shapes(page) for t in sh.get("text", []))
        bullets = spec.get("bullets", [])
        anchor_ids = spec.get("anchor_ids", [])
        anchor_texts = [anchors[a]["text"] for a in anchor_ids if a in anchors]
        _, unmatched = common.number_consistency(text, anchor_texts, allowed)
        notes = page.get("notes", "")
        notes_dup = overlap_pairs(notes, " ".join(spec.get("title", "") + " " + " ".join(bullets)), 12) > 0 if notes else False
        has_picture = any("PICTURE" in str(sh.get("type", "")) for sh in page["shapes"])
        figure = spec.get("figure") or {}
        checks = {
            "bullets_le_5": len(bullets) <= 5,
            "bullet_len_ok": all(len(b) <= 62 for b in bullets),
            "claim_len_ok": len(spec.get("claim", "")) <= 40,
            "numbers_traceable": len(unmatched) == 0,
            "unmatched_numbers": unmatched,
            "notes_present": bool(notes.strip()),
            "notes_not_duplicate": not notes_dup,
            "anchor_present": bool(anchor_ids) and all(a in anchors for a in anchor_ids),
            "figure_ok": (not figure) or has_picture,
        }
        checks["ok"] = all(
            checks[k] for k in ("bullets_le_5", "bullet_len_ok", "claim_len_ok", "numbers_traceable", "notes_present", "notes_not_duplicate", "anchor_present", "figure_ok")
        )
        if import_mode:
            checks["notes_present"] = True
            checks["notes_not_duplicate"] = True
            checks["ok"] = all(
                checks[k] for k in ("bullets_le_5", "bullet_len_ok", "claim_len_ok", "numbers_traceable", "anchor_present", "figure_ok")
            )
        out[pid] = checks
    return out


def pdf_checks(pdf_report, fit_report):
    if not pdf_report or not pdf_report.get("ok"):
        return {"checked": False, "reason": (pdf_report or {}).get("reason", "no_pdf")}
    overflow_pages = sorted({b["page"] for b in pdf_report.get("overflow_blocks", [])})
    return {
        "checked": True,
        "pages": pdf_report.get("pages"),
        "fonts": pdf_report.get("fonts", []),
        "image_pages": len([i for i in pdf_report.get("images_per_page", []) if i > 0]),
        "overflow_pages": overflow_pages,
    }


def run(work, pdf_report=None, measurer=None):
    snapshot = common.read_json(work / "deck_snapshot.json")
    plan = common.read_json(work / "page_plan.json")
    index = common.read_json(work / "paper_index.json")
    if measurer is None:
        build = work / "build_report.json"
        font_file = None
        if build.exists():
            typo = common.read_json(build).get("typography") or {}
            font_file = typo.get("font_file")
        measurer = TextMeasurer(font_file)
    fits = measure_snapshot(snapshot, measurer)
    checks = content_checks(plan, index, snapshot)
    pages = []
    for pid in sorted(fits):
        pages.append(
            {
                "index": pid,
                "overflow": fits[pid]["overflow"],
                "ratio": fits[pid]["worst"]["ratio"],
                "worst_shape": fits[pid]["worst"]["shape"],
                "checks": checks[pid],
                "status": "ok" if (not fits[pid]["overflow"] and checks[pid]["ok"]) else "degraded",
            }
        )
    overflow_pages = [p["index"] for p in pages if p["overflow"]]
    number_bad = [p["index"] for p in pages if not p["checks"]["numbers_traceable"]]
    notes_bad = [p["index"] for p in pages if not p["checks"]["notes_not_duplicate"] or not p["checks"]["notes_present"]]
    report = {
        "pdf": pdf_checks(pdf_report, {"pages": pages}),
        "pages": pages,
        "summary": {
            "pages": len(pages),
            "overflow_pages": overflow_pages,
            "overflow_rate": round(len(overflow_pages) / max(1, len(pages)), 3),
            "number_bad_pages": number_bad,
            "notes_bad_pages": notes_bad,
            "degraded_pages": [p["index"] for p in pages if p["status"] != "ok"],
            "snapshot_sha256": snapshot.get("sha256"),
        },
    }
    report["sha256"] = sha256_json(report["summary"])
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()

    work = Path(args.work).resolve()
    pdf_report = None
    if args.pdf:
        pdf_report = common.read_json(Path(args.pdf).resolve())
    report = run(work, pdf_report)
    write_json(work / "fit_report.json", report)
    s = report["summary"]
    print(
        json.dumps(
            {
                "pages": s["pages"],
                "overflow_pages": s["overflow_pages"],
                "number_bad": s["number_bad_pages"],
                "notes_bad": s["notes_bad_pages"],
                "pdf_checked": report["pdf"]["checked"],
                "status": "ok" if not s["degraded_pages"] else "degraded",
            },
            ensure_ascii=False,
        )
    )
    if args.strict and s["overflow_pages"]:
        return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())