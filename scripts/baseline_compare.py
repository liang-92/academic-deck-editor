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


def run(case_path, work, baseline_dir):
    case = common.load_case(case_path)
    work = Path(work).resolve()
    baseline_dir = Path(baseline_dir).resolve()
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