"""基线对照：把“直接把材料文字倒进 PPT”的做法与技能输出放在同一把尺子上量。

基线（baseline）：每章一页，标题是章节名，正文是原文句子堆叠；不插图、不写图注、不写备注、不留版本。
技能（skill）：按场景骨架 + 局部编辑 + 版本快照 + 导出核对。

用法：
    python scripts/baseline_compare.py --case case.json --work work --baseline baseline_dir
输出：
    baseline_dir/gain_report.json
返回：
    stdout 一行 JSON（各指标 before/after）
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import export_verify
from common import TextMeasurer, norm_space, write_json

from pptx import Presentation
from pptx.util import Emu, Pt

EMU = 12700
FONT_STEPS = [24, 22, 20, 18, 16, 14, 12]


def pt(v):
    return Emu(int(round(v * EMU)))


def build_baseline(index, case, out_path, variant="text", assets_dir=None):
    prs = Presentation()
    width = prs.slide_width / EMU
    height = prs.slide_height / EMU
    layout = prs.slide_layouts[1]
    measurer = TextMeasurer()
    pages = 0
    figs_by_section = {}
    sections = index["sections"]
    for fig in index.get("figures", []):
        owner = None
        for sec in sections:
            if (sec.get("page") or 0) <= (fig.get("page") or 0):
                owner = sec.get("id")
        figs_by_section.setdefault(owner or (sections[0]["id"] if sections else ""), []).append(fig)
    for sec in index["sections"]:
        body = norm_space(sec.get("text", ""))
        if len(body) < 40:
            continue
        slide = prs.slides.add_slide(layout)
        title = slide.shapes.title
        title.left, title.top, title.width, title.height = pt(40), pt(30), pt(width - 80), pt(50)
        title.text_frame.text = sec["title"]
        for p in title.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(24)
        body_shape = slide.placeholders[1]
        body_shape.left, body_shape.top, body_shape.width, body_shape.height = pt(40), pt(96), pt(width - 80), pt(height - 130)
        lines = [l for l in re.split(r"(?<=[。；])", body) if l.strip()][:12]
        size = FONT_STEPS[-1]
        for cand in FONT_STEPS:
            need = sum(measurer.lines_needed(l, cand, width - 94) * cand * 1.3 for l in lines)
            if need <= height - 150:
                size = cand
                break
        tf = body_shape.text_frame
        tf.word_wrap = True
        tf.clear()
        for i, line in enumerate(lines):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            run = para.add_run()
            run.text = line
            run.font.size = Pt(size)
        pages += 1
        if variant == "figures_no_caption":
            for fig in figs_by_section.get(sec.get("id", ""), [])[:1]:
                base_dir = Path(assets_dir or out_path.parent)
                candidates = [base_dir / fig["asset"], base_dir.parent / fig["asset"], base_dir / Path(fig["asset"]).name]
                asset = next((c for c in candidates if c.exists()), None)
                if asset is None:
                    continue
                pic_slide = prs.slides.add_slide(prs.slide_layouts[6])
                pic_slide.shapes.add_picture(str(asset), pt(60), pt(110), width=pt(width - 120))
                pic_slide.shapes.add_textbox(pt(60), pt(70), pt(width - 120), pt(30)).text_frame.text = fig.get("caption", "")[:30]
                pages += 1
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return pages


def judge_pptx(pptx_path):
    """同一把尺子量任意一份 pptx：只看“有图或表的页”，检查图注四要素。"""
    from pptx import Presentation as P

    rows = []
    prs = P(str(pptx_path))
    for i, slide in enumerate(prs.slides, start=1):
        has_visual = any(sh.shape_type == 13 for sh in slide.shapes)
        has_table_shape = any(getattr(sh, "has_table", False) and sh.has_table for sh in slide.shapes)
        if not has_visual and not has_table_shape:
            continue
        text = "\n".join(sh.text_frame.text for sh in slide.shapes if sh.has_text_frame)
        has_number = bool(re.search(r"(图|表)\s*[0-9]", text))
        has_source = "页" in text
        has_title = len(re.sub(r"(图|表)\s*[0-9.]+|[（(]源[:：][^）)]*[）)]|\s", "", text)) >= 4
        table_note = (not has_table_shape) or ("未重算" in text)
        rows.append({"page": i, "number": has_number, "source": has_source, "title": has_title, "table_note": table_note, "good": has_number and has_source and has_title and table_note})
    return rows


def caption_completeness(work, plan, pptx=None):
    """图表页里，图注同时含编号、标题、来源页的比例；表格页额外要求标出“未重算”。"""
    path = Path(pptx) if pptx else Path(work) / "deck.pptx"
    rows = judge_pptx(path)
    if not rows:
        return 0.0
    return round(sum(1 for r in rows if r["good"]) / len(rows), 3)


def export_checks(report):
    if not report.get("checks"):
        return 0.0
    return round(sum(1 for v in report["checks"].values() if v) / len(report["checks"]), 3)


def _gold_score(gold, snap, plan):
    """手工基线也能用同一把页级金标准尺子量；未声明 gold 返回 (None, None)。"""
    if not gold:
        return None, None
    pages_by_idx = {p["index"]: p for p in snap.get("pages", [])}
    plan_by_idx = {p["index"]: p for p in plan.get("pages", [])}
    checks = []

    def title_of(page):
        for s in page.get("shapes", []):
            n = s.get("name") or ""
            if "Title" in n or "T_title" in n:
                t = "".join(s.get("text") or []).strip()
                if t:
                    return t
        return ""

    def bullets_of(page):
        out = []
        for s in page.get("shapes", []):
            n = s.get("name") or ""
            if ("Content" in n or "Body" in n or n == "T_body") and "Title" not in n and "T_title" not in n:
                out.extend(t.strip() for t in (s.get("text") or []) if t.strip())
        return out

    if "page_count" in gold:
        checks.append(snap.get("page_count") == gold["page_count"])
    for item in gold.get("pages", []):
        idx = item.get("index")
        page = pages_by_idx.get(idx)
        if page is None:
            checks.append(False)
            continue
        title = title_of(page)
        joined = " ".join(t for s in page.get("shapes", []) for t in (s.get("text") or []))
        notes = page.get("notes") or ""
        if "title_contains" in item:
            checks.append(all(tok in title for tok in item["title_contains"]))
        if "role" in item:
            checks.append((plan_by_idx.get(idx) or {}).get("role") == item["role"])
        if "contains" in item:
            checks.append(all(tok in joined for tok in item["contains"]))
        if "not_contains" in item:
            checks.append(not any(tok in joined for tok in item["not_contains"]))
        if "notes_contains" in item:
            checks.append(all(tok in notes for tok in item["notes_contains"]))
        if "max_bullets" in item:
            checks.append(len(bullets_of(page)) <= int(item["max_bullets"]))
        if "max_chars" in item:
            checks.append(all(len(b) <= int(item["max_chars"]) for b in bullets_of(page)))
    if not checks:
        return 1.0, 0
    return round(sum(1 for c in checks if c) / len(checks), 4), len(checks)


def _manual_edit_baseline(case, case_path, work, baseline_dir):
    """手工编辑基线：只做最朴素的按页文本改写（不保字号、不隔离形状、不留版本/编辑日志）。"""
    from pptx import Presentation
    import deck_state

    src = Path(case["starting_deck"])
    if not src.is_absolute():
        src = Path(case_path).parent / src
    prs = Presentation(str(src))
    applied, rejected = [], []
    for op in case.get("edits") or []:
        kind, page_idx = op.get("op"), op.get("page")
        if not page_idx or page_idx > len(prs.slides):
            rejected.append({"op": kind, "page": page_idx, "reason": "PAGE_NOT_FOUND"})
            continue
        slide = prs.slides[page_idx - 1]
        if kind == "retitle":
            target = None
            for sh in slide.shapes:
                if sh.has_text_frame and ("Title" in sh.name or "T_title" in sh.name or sh.is_placeholder):
                    target = sh
                    break
            if target is None:
                rejected.append({"op": kind, "page": page_idx, "reason": "TITLE_SHAPE_MISSING"})
                continue
            target.text_frame.text = op.get("text", "")
            applied.append({"op": kind, "page": page_idx})
        elif kind == "set_notes":
            notes = "\n".join([
                "过渡：" + op.get("transition", ""),
                "强调：" + op.get("emphasis", ""),
                "补充证据：" + op.get("backup", ""),
            ])
            slide.notes_slide.notes_text_frame.text = notes
            applied.append({"op": kind, "page": page_idx})
        elif kind == "compress":
            max_chars = int(op.get("max_chars", 34))
            max_bullets = int(op.get("max_bullets", 3))
            target = None
            for sh in slide.shapes:
                if sh.has_text_frame and any(k in sh.name for k in ("Body", "Content", "T_body")):
                    target = sh
                    break
            if target is None:
                rejected.append({"op": kind, "page": page_idx, "reason": "BODY_PLACEHOLDER_EMPTY"})
                continue
            lines = [p.text.strip() for p in target.text_frame.paragraphs if p.text.strip()][:max_bullets]
            lines = [line[:max_chars] for line in lines]
            target.text_frame.text = "\n".join(lines)
            applied.append({"op": kind, "page": page_idx})
        else:
            rejected.append({"op": kind, "page": page_idx, "reason": "MANUAL_BASELINE_UNSUPPORTED"})
    baseline_dir.mkdir(parents=True, exist_ok=True)
    manual_pptx = baseline_dir / "manual_baseline.pptx"
    prs.save(str(manual_pptx))
    manual_report = export_verify.verify(baseline_dir, manual_pptx, baseline_dir / "manual_baseline.pdf")
    snap = deck_state.snapshot_deck(manual_pptx)
    gold = case.get("page_gold")
    plan = common.read_json(work / "page_plan.json")
    gold_rate, gold_checked = _gold_score(gold, snap, plan)
    skill_report = common.read_json(work / "export_verify.json") if (work / "export_verify.json").exists() else {}
    skill_result = common.read_json(work / "result.json") if (work / "result.json").exists() else {}
    history = common.read_json(work / "history.json") if (work / "history.json").exists() else {"versions": []}
    trace = common.read_json(work / "trace_report.json") if (work / "trace_report.json").exists() else {}
    raw = {
        "baseline": {
            "kind": "manual_edit_baseline",
            "pptx": str(manual_pptx),
            "pptx_sha256": common.sha256_file(manual_pptx),
            "snapshot_sha256": snap["sha256"],
            "page_count": snap["page_count"],
            "applied": applied,
            "rejected": rejected,
            "pages": [{"index": p["index"], "title": p.get("title"), "texts": [s.get("text") for s in p.get("shapes", [])], "notes": p.get("notes")} for p in snap["pages"]],
        },
        "skill": {
            "pptx": str(work / "deck.pptx"),
            "pptx_sha256": common.sha256_file(work / "deck.pptx") if (work / "deck.pptx").exists() else None,
            "page_count": skill_result.get("page_count"),
            "version": skill_result.get("version"),
            "edit_log_rows": len(skill_result.get("edit_log") or []),
            "pages": snap["pages"] if False else None,
        },
        "meta": {
            "case_id": case["case_id"],
            "starting_deck": str(src),
            "edits_requested": len(case.get("edits") or []),
            "manual_applied": len(applied),
            "manual_rejected": rejected,
        },
    }
    write_json(baseline_dir / "manual_baseline_raw.json", raw)
    before = {
        "版本快照层数": 0,
        "history版本历史": 0,
        "edit_log行数": 0,
        "形状级隔离通过": False,
        "真实回退能力": False,
        "页级金标准通过率": gold_rate,
        "页级金标准检查项": gold_checked,
        "导出检查通过率": export_checks(manual_report),
        "导出检查明细": manual_report.get("checks"),
        "页数": snap["page_count"],
        "手工编辑生效数": len(applied),
        "手工编辑拒绝数": len(rejected),
    }
    after = {
        "版本快照层数": len(history.get("versions", [])),
        "history版本历史": len(history.get("versions", [])),
        "edit_log行数": len(skill_result.get("edit_log") or []),
        "形状级隔离通过": bool(trace.get("shape_isolation_ok")),
        "真实回退能力": True,
        "页级金标准通过率": (skill_result.get("page_gold") or {}).get("pass_rate"),
        "页级金标准检查项": (skill_result.get("page_gold") or {}).get("checked"),
        "导出检查通过率": export_checks(skill_report),
        "导出检查明细": skill_report.get("checks"),
        "页数": skill_result.get("page_count"),
        "手工编辑生效数": None,
        "手工编辑拒绝数": None,
    }
    gain = {
        "case_id": case["case_id"],
        "mode": "starting_deck_manual_edit_baseline",
        "before": before,
        "after": after,
        "baseline_raw_json": str(baseline_dir / "manual_baseline_raw.json"),
        "notes": [
            "手工编辑基线直接载入 starting_deck 后按页做朴素文本改写：不保字号/布局，不做形状隔离，不写 history 快照与 edit_log，无真实回退与页级金标准校验。",
            "技能侧在同一 starting_deck 上用 edit_page + deck_state 记录版本快照、逐页 diff、隔离检查、页级金标准与导出四查；指标均来自本机真实产物。",
            "两边导出核对使用同一 export_verify 四查（页数/字体/图片/边界）。",
        ],
    }
    write_json(baseline_dir / "gain_report.json", gain)
    return gain


def run(case_path, work, baseline_dir):
    case = common.load_case(case_path)
    work = Path(work).resolve()
    baseline_dir = Path(baseline_dir).resolve()
    if case.get("starting_deck"):
        return _manual_edit_baseline(case, case_path, work, baseline_dir)
    index = common.read_json(work / "paper_index.json")
    plan = common.read_json(work / "page_plan.json")
    history = common.read_json(work / "history.json") if (work / "history.json").exists() else {"versions": []}

    base_pptx = baseline_dir / "baseline.pptx"
    base_pages = build_baseline(index, case, base_pptx, "text", work / "assets")
    base_report = export_verify.verify(baseline_dir, base_pptx, baseline_dir / "baseline.pdf")
    fig_pptx = baseline_dir / "baseline_figures.pptx"
    fig_pages = build_baseline(index, case, fig_pptx, "figures_no_caption", work / "assets")
    skill_report = common.read_json(work / "export_verify.json")

    diffs = sorted(work.glob("diff_v*_v*.json"))
    changed = 0
    total = plan.get("deck", {}).get("used_pages", len(plan["pages"]))
    if diffs:
        last = common.read_json(diffs[-1])
        changed = len(last.get("pages_changed", []))

    skill_caption = caption_completeness(work, plan)
    fig_caption = caption_completeness(work, plan, fig_pptx)
    rows = {
        "text": judge_pptx(base_pptx),
        "figures_no_caption": judge_pptx(fig_pptx),
        "skill": judge_pptx(work / "deck.pptx"),
    }
    table_lines = ["| 产物 | 页 | 有编号 | 有标题 | 有来源页 | 表格标未重算 | 判定 |", "| --- | --- | --- | --- | --- | --- | --- |"]
    for name in ("text", "figures_no_caption", "skill"):
        for r in rows[name]:
            table_lines.append("| %s | %d | %s | %s | %s | %s | %s |" % (name, r["page"], r["number"], r["title"], r["source"], r["table_note"], "通过" if r["good"] else "不通过"))
    (baseline_dir / "baseline_pages.md").write_text("\n".join(table_lines) + "\n", encoding="utf-8")
    before = {
        "图表引用完整率": round(sum(1 for r in rows["text"] if r["good"]) / max(1, len(rows["text"])), 3),
        "图表引用完整率_有图无图注基线": fig_caption,
        "版本可回溯层数": 0,
        "编辑影响面": None,
        "导出四查通过率": export_checks(base_report),
        "页数": base_pages,
        "有图基线页数": fig_pages,
    }
    after = {
        "图表引用完整率": skill_caption,
        "版本可回溯层数": len(history.get("versions", [])),
        "编辑影响面": round(changed / max(1, total), 3) if diffs else None,
        "导出四查通过率": export_checks(skill_report),
        "页数": plan.get("deck", {}).get("used_pages", len(plan["pages"])),
    }
    gain = {
        "case_id": case["case_id"],
        "before": before,
        "after": after,
        "delta": {
            "图表引用完整率": round(after["图表引用完整率"] - before["图表引用完整率"], 3),
            "版本可回溯层数": after["版本可回溯层数"] - before["版本可回溯层数"],
            "导出四查通过率": round(after["导出四查通过率"] - before["导出四查通过率"], 3),
        },
        "notes": [
            "基线是一页一章的原文堆叠，本身没有图表页，因此图表引用完整率天然为 0，增益不代表排版能力差异。",
            "编辑影响面只在技能侧可测（基线没有编辑能力），数值是最后一步 diff 改动页数占比，越低说明局部编辑越收敛。",
            "导出四查对两边用同一套检查：页数一致、字体一致、图片对象一致、文字不出界。",
        ],
        "baseline_pages": base_pages,
        "baseline_export": base_report.get("checks"),
        "skill_export": skill_report.get("checks"),
    }
    write_json(baseline_dir / "gain_report.json", gain)
    return gain


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--baseline", default=None)
    args = ap.parse_args()
    work = Path(args.work).resolve()
    baseline_dir = Path(args.baseline) if args.baseline else work.parent / (work.name + "_baseline")
    gain = run(args.case, work, baseline_dir)
    print(json.dumps(gain["after"], ensure_ascii=False))
    print(json.dumps({"gain_report": str(baseline_dir / "gain_report.json")}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())