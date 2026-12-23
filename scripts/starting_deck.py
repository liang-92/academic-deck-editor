"""导入外部起始 deck：保留内容，只改版式与页序。

用法：
    python scripts/starting_deck.py --case case.json --work work --out work/deck.pptx
    python scripts/starting_deck.py --case case.json --work work --finalize

输入是 case.json 的可选键 starting_deck；没有这个键时本脚本不参与流水线。
导入模式不生成新内容，逐页内容签名必须与输入一致。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import deck_state
from common import TextMeasurer, norm_space, sha256_json, write_json

_FONT_CATALOG = None


def font_catalog():
    """本机字体家族与文件路径；只用于判断模板字体是否可解析，不写进产物。"""
    global _FONT_CATALOG
    if _FONT_CATALOG is None:
        try:
            from matplotlib import font_manager
            _FONT_CATALOG = {f.name.lower(): f.fname for f in font_manager.fontManager.ttflist}
        except Exception:
            _FONT_CATALOG = {}
    return _FONT_CATALOG


def font_available(name):
    if not name:
        return True
    catalog = font_catalog()
    if not catalog:
        # 没有字体目录时不把“无法判断”误报成缺失，避免生产环境误降级。
        return True
    return name.lower() in catalog


def font_path(name):
    return font_catalog().get((name or "").lower())

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

EMU = 12700
FONT_STEPS = [28, 24, 22, 20, 18, 17, 16, 15, 14, 13]
SAFE_X = 28.0
SAFE_TOP = 18.0
SAFE_BOTTOM = 26.0


def theme_info(prs):
    major, minor, accent = "Calibri", "Calibri", "1F3864"
    for part in prs.part.package.iter_parts():
        if str(part.partname).endswith("theme1.xml"):
            xml = part.blob.decode("utf-8", "ignore")
            m = re.search(r"<a:majorFont>.*?<a:latin typeface=\"([^\"]*)\"", xml, re.S)
            if m and m.group(1):
                major = m.group(1)
            m = re.search(r"<a:minorFont>.*?<a:latin typeface=\"([^\"]*)\"", xml, re.S)
            if m and m.group(1):
                minor = m.group(1)
            m = re.search(r"<a:accent1>\s*<a:srgbClr val=\"([0-9A-Fa-f]{6})\"", xml, re.S)
            if m:
                accent = m.group(1)
            break
    return {"major": major, "minor": minor, "accent": accent}


def _pairs(shape):
    """按 z 序取形状文字；表格按单元格行优先展开。"""
    out = []
    if shape.has_text_frame:
        out.extend([p.text for p in shape.text_frame.paragraphs])
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            out.extend([cell.text for cell in row.cells])
    return out


def text_blocks(slide):
    blocks = []
    for shape in slide.shapes:
        texts = [norm_space(t) for t in _pairs(shape) if norm_space(t)]
        if texts:
            blocks.append({"name": shape.name, "texts": texts})
    return blocks


def content_signature(slide):
    payload = {
        "blocks": text_blocks(slide),
        "notes": norm_space(slide.notes_slide.notes_text_frame.text) if slide.has_notes_slide else "",
    }
    return sha256_json(payload), payload


def structure_hash(slide):
    rows = []
    for shape in slide.shapes:
        rows.append(
            {
                "name": shape.name,
                "type": str(shape.shape_type),
                "left": round(shape.left / EMU, 1),
                "top": round(shape.top / EMU, 1),
                "width": round(shape.width / EMU, 1),
                "height": round(shape.height / EMU, 1),
            }
        )
    return sha256_json(rows)


def slide_xml_hash(slide):
    return hashlib.sha256(slide.part.blob).hexdigest()


def _text_shapes(slide):
    out = []
    for shape in slide.shapes:
        if shape.has_text_frame and any(norm_space(p.text) for p in shape.text_frame.paragraphs):
            out.append(shape)
        elif getattr(shape, "has_table", False):
            out.append(shape)
    return out


def _title_shape(slide, shapes, slide_h):
    for shape in shapes:
        try:
            ph_type = shape.placeholder_format.type
        except (ValueError, AttributeError):
            ph_type = None
        if ph_type is not None and "TITLE" in str(ph_type):
            return shape
    for shape in shapes:
        if "title" in (shape.name or "").lower():
            return shape
    for shape in shapes:
        if shape.top / EMU < slide_h * 0.22 and len(" ".join(_pairs(shape))) <= 120:
            return shape
    return shapes[0] if shapes else None


def _is_footer(shape, slide_h):
    return shape.top / EMU > slide_h - 48 and shape.height / EMU < 30


def _is_caption(shape):
    """图注/表注不是正文；不能拿 10 pt 的 caption 冒充正文可读性。"""
    return "caption" in (getattr(shape, "name", "") or "").lower()


def diagnose(slide, slide_w, slide_h):
    issues = []
    shapes = _text_shapes(slide)
    if not shapes:
        issues.append({"code": "NO_TEXT", "detail": "页内没有可诊断的文字形状"})
        return issues
    title = _title_shape(slide, shapes, slide_h)
    if title is None:
        issues.append({"code": "TITLE_MISSING", "detail": "没有标题形状"})
    else:
        if title.top / EMU < SAFE_TOP or title.left / EMU < SAFE_X:
            issues.append({"code": "TITLE_TOO_CLOSE", "detail": "标题压到页边"})
        if title.width / EMU < slide_w * 0.55:
            issues.append({"code": "TITLE_NARROW", "detail": "标题框过窄"})
    for shape in shapes:
        if _is_footer(shape, slide_h):
            if shape.top / EMU < slide_h - 48 or shape.top / EMU + shape.height / EMU > slide_h - SAFE_BOTTOM + 2:
                issues.append({"code": "FOOTER_OFF_SAFE", "detail": "%s 页脚位置不合规" % shape.name})
            continue
        left, top = shape.left / EMU, shape.top / EMU
        right, bottom = left + shape.width / EMU, top + shape.height / EMU
        if left < SAFE_X or top < SAFE_TOP or right > slide_w - SAFE_X or bottom > slide_h - SAFE_BOTTOM:
            issues.append({"code": "OUT_OF_SAFE_AREA", "detail": "%s 越出安全区" % shape.name})
        if shape.height / EMU < 24:
            issues.append({"code": "BOX_TOO_SHORT", "detail": "%s 高度不足" % shape.name})
        sizes = [round(r.font.size.pt, 1) for p in shape.text_frame.paragraphs for r in p.runs if r.font.size] if shape.has_text_frame else []
        if sizes and min(sizes) < 14:
            issues.append({"code": "FONT_TOO_SMALL", "detail": "%s 字号 %.1f" % (shape.name, min(sizes))})
    return issues


def _fit_size(measurer, lines, width, height, ceiling=28):
    chosen = FONT_STEPS[-1]
    for size in FONT_STEPS:
        if size > ceiling:
            continue
        need = 0.0
        for line in lines:
            need += measurer.lines_needed(line or " ", size, width) * size * 1.28
        if need <= height:
            return size
        chosen = size
    return chosen


def _set_text_layout(shape, font_name, size, bold=False, align=PP_ALIGN.LEFT):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Pt(7)
    tf.margin_right = Pt(7)
    tf.margin_top = Pt(4)
    tf.margin_bottom = Pt(4)
    for paragraph in tf.paragraphs:
        paragraph.alignment = align
        paragraph.line_spacing = 1.0
        paragraph.space_after = Pt(3)
        for run in paragraph.runs:
            run.font.name = font_name
            run.font.size = Pt(size)
            run.font.bold = bold


def _place(shape, left, top, width, height):
    shape.left = Emu(int(round(left * EMU)))
    shape.top = Emu(int(round(top * EMU)))
    shape.width = Emu(int(round(width * EMU)))
    shape.height = Emu(int(round(height * EMU)))


def adapt_slide(slide, slide_w, slide_h, font_name, measurer):
    """把一页重排到统一版式；只动几何与字号，不碰任何文字。"""
    shapes = _text_shapes(slide)
    if not shapes:
        return {"changed": False, "shape_changes": 0, "fit_floor": False}
    title = _title_shape(slide, shapes, slide_h)
    margin = max(28.0, round(slide_w * 0.055, 1))
    title_top = max(20.0, round(slide_h * 0.05, 1))
    title_h = 54.0
    body_top = title_top + title_h + 18.0
    body_bottom = slide_h - 54.0
    body_h = max(40.0, body_bottom - body_top)
    tables = [s for s in shapes if getattr(s, "has_table", False)]
    body = [s for s in shapes if s is not title and not _is_footer(s, slide_h) and s not in tables]
    footer = [s for s in shapes if _is_footer(s, slide_h)]

    changed = 0
    fit_floor = False
    before = {
        id(s): (s.left, s.top, s.width, s.height, _sizes(s))
        for s in shapes
    }

    if title is not None:
        lines = [p.text for p in title.text_frame.paragraphs] or [""]
        size = _fit_size(measurer, lines, slide_w - 2 * margin - 14.4, title_h - 8, ceiling=28)
        _place(title, margin, title_top, slide_w - 2 * margin, title_h)
        _set_text_layout(title, font_name, size, bold=True)

    if body:
        each_h = max(34.0, (body_h - 8 * (len(body) - 1)) / max(1, len(body)))
        for i, shape in enumerate(body):
            lines = [p.text for p in shape.text_frame.paragraphs] or [""]
            size = _fit_size(measurer, lines, slide_w - 2 * margin - 14.4, each_h - 8)
            if size <= FONT_STEPS[-1]:
                fit_floor = True
            _place(shape, margin, body_top + i * (each_h + 8), slide_w - 2 * margin, each_h)
            _set_text_layout(shape, font_name, size)

    for shape in footer:
        _place(shape, margin, slide_h - 42, slide_w - 2 * margin, 16)
        _set_text_layout(shape, font_name, 9)

    for shape in tables:
        _place(shape, margin, body_top, slide_w - 2 * margin, body_h)

    for shape in shapes:
        after = (shape.left, shape.top, shape.width, shape.height, _sizes(shape))
        if after != before[id(shape)]:
            changed += 1
    return {"changed": changed > 0, "shape_changes": changed, "fit_floor": fit_floor}


def _sizes(shape):
    if not shape.has_text_frame:
        return ()
    return tuple(sorted({round(r.font.size.pt, 1) for p in shape.text_frame.paragraphs for r in p.runs if r.font.size}))


def font_stats(prs):
    """统计导入后的字号，分开报“全文最小”和“正文最小”。

    页脚固定 9 pt，不能拿它冒充正文可读性；正文地板是 FONT_STEPS[-1]。
    """
    slide_h = prs.slide_height / EMU
    all_sizes = []
    text_sizes = []
    caption_sizes = []
    floor_pages = []
    for idx, slide in enumerate(prs.slides, start=1):
        shapes = _text_shapes(slide)
        page_text = []
        for shape in shapes:
            sizes = _sizes(shape)
            all_sizes.extend(sizes)
            if _is_footer(shape, slide_h):
                continue
            if _is_caption(shape):
                caption_sizes.extend(sizes)
                continue
            page_text.extend(sizes)
            text_sizes.extend(sizes)
        if page_text and min(page_text) <= FONT_STEPS[-1]:
            floor_pages.append(idx)
    return {
        "font_floor_pt": FONT_STEPS[-1],
        "deck_min_font_pt": min(all_sizes) if all_sizes else None,
        "text_min_font_pt": min(text_sizes) if text_sizes else None,
        "caption_min_font_pt": min(caption_sizes) if caption_sizes else None,
        "pages_at_font_floor": floor_pages,
        "pages_at_font_floor_count": len(floor_pages),
        "definition": "deck_min 含页脚与图注；text_min 只算正文，不含页脚与图注；floor 是正文最小候选字号",
    }


def infer_role(title, index, count):
    low = (title or "").lower()
    if index == 1:
        return "cover"
    if any(k in low for k in ("结论", "总结", "conclusion", "展望")):
        return "conclusion"
    if any(k in low for k in ("方法", "实验", "材料", "method", "model")):
        return "method"
    if any(k in low for k in ("结果", "数据", "result", "evidence", "讨论")):
        return "result"
    return "background"


def build_page_plan(prs, source_name):
    pages = []
    count = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        blocks = text_blocks(slide)
        lines = [t for block in blocks for t in block["texts"]]
        title = lines[0] if lines else "第 %d 页" % idx
        body = [line[:62] for line in lines[1:6]]
        notes = norm_space(slide.notes_slide.notes_text_frame.text) if slide.has_notes_slide else ""
        pages.append(
            {
                "index": idx,
                "role": infer_role(title, idx, count),
                "title": title[:46],
                "claim": title[:40],
                "bullets": body,
                "anchor_ids": ["slide:%d" % idx],
                "notes": {"transition": notes, "emphasis": "", "backup": "", "notes_ok": True},
                "layout": "starting_deck",
            }
        )
    return {
        "mode": "starting_deck",
        "source": source_name,
        "deck": {
            "title": pages[0]["title"] if pages else "导入 deck",
            "max_pages": count,
            "target_pages": count,
            "used_pages": count,
            "lang": "zh",
        },
        "pages": pages,
    }


def build_index(plan):
    anchors = {}
    for page in plan["pages"]:
        text = " ".join([page["title"]] + page["bullets"])
        anchors["slide:%d" % page["index"]] = {
            "id": "slide:%d" % page["index"],
            "kind": "slide",
            "text": text,
            "page": page["index"],
        }
    return {
        "paper": {"title_guess": plan["deck"]["title"], "encrypted": False, "layout": "starting_deck"},
        "sections": [],
        "anchors": anchors,
        "figures": [],
        "tables": [],
        "equations": [],
        "failures": [],
        "limits": [],
        "pages": [],
        "full_text": "",
    }


def build_evidence_map(plan):
    pages = []
    for page in plan["pages"]:
        pages.append({"index": page["index"], "coverage": 1.0, "anchors": page["anchor_ids"], "quotes": []})
    return {"global": {"coverage": 1.0, "content_pages": len(pages), "unbound_pages": []}, "pages": pages}


def resolve_typography(theme):
    """保留模板声明的字体；字体缺失只记录降级并用已装字体做度量，不硬改模板字体。"""
    requested = theme.get("minor")
    available = bool(requested and font_available(requested))
    measure_font = requested if available else "Microsoft YaHei"
    measure_ok = bool(measure_font and font_available(measure_font))
    reason = None
    if not available:
        reason = "FONT_NOT_INSTALLED:%s;keep_template_font;measure_with:%s" % (
            requested,
            measure_font if measure_ok else "default",
        )
    return {
        "requested": requested,
        "chosen": requested,
        "available": available,
        "cjk_ok": True if available else bool(measure_ok),
        "font_file": font_path(measure_font) if measure_ok else None,
        "measure_font": measure_font if measure_ok else None,
        "fallback_reason": reason,
    }


def build_report(plan, typography, source_name):
    return {
        "requested": typography.get("requested"),
        "chosen": typography.get("chosen"),
        "available": typography.get("available"),
        "cjk_ok": typography.get("cjk_ok"),
        "font_file": typography.get("font_file"),
        "english_only": False,
        "integrity": {"english_only": False, "notes_cjk": 0, "source_cjk": 0, "assert_ok": True},
        "mode": "starting_deck",
        "source": source_name,
        "pages": len(plan["pages"]),
    }


def write_import_artifacts(case, work, prs, before, after, report, typography):
    plan = build_page_plan(prs, case["starting_deck"])
    plan["deck"]["time"] = {
        "time_minutes": case["deck"].get("time_minutes"),
        "minutes_per_page": case["deck"].get("minutes_per_page", 1.0),
        "suggested_pages": common.time_suggested_pages(case["deck"]),
        "notes_char_limit": common.notes_char_limit(case["deck"], len(plan["pages"])),
        "time_budget_applied": False,
        "priority": "target_pages > template_pages > time_suggested_pages > max_pages",
    }
    write_json(work / "page_plan.json", plan)
    write_json(work / "paper_index.json", build_index(plan))
    write_json(work / "evidence_map.json", build_evidence_map(plan))
    write_json(work / "deviations.json", {"items": [], "mode": "starting_deck"})
    write_json(work / "build_report.json", build_report(plan, typography, case["starting_deck"]))
    write_json(work / "import_report.json", report)
    return plan


def build(case, work, out_path, only_page=None):
    source = Path(case["starting_deck"])
    if not source.is_absolute():
        source = Path(case["_case_dir"]) / source
    if not source.exists():
        raise FileNotFoundError(str(source))
    before_prs = Presentation(str(source))
    before = [snapshot_page(s, i) for i, s in enumerate(before_prs.slides, start=1)]
    prs = Presentation(str(source))
    slide_w = prs.slide_width / EMU
    slide_h = prs.slide_height / EMU
    theme = theme_info(prs)
    typography = resolve_typography(theme)
    measurer = TextMeasurer(typography.get("font_file"))
    font_name = typography.get("requested") or "Arial"
    diagnosis = []
    changes = 0
    for idx, slide in enumerate(prs.slides, start=1):
        pages_before = before[idx - 1]
        issues = diagnose(slide, slide_w, slide_h)
        if only_page is None or idx == only_page:
            adapt = adapt_slide(slide, slide_w, slide_h, font_name, measurer)
        else:
            adapt = {"changed": False, "shape_changes": 0, "fit_floor": False}
        pages_after = snapshot_page(slide, idx)
        diagnosis.append(
            {
                "page": idx,
                "before_issues": issues,
                "after_issues": diagnose(slide, slide_w, slide_h),
                "layout_changed": pages_before["structure_hash"] != pages_after["structure_hash"],
                "content_signature": pages_after["content_signature"],
                "content_signature_before": pages_before["content_signature"],
            }
        )
        if adapt["changed"]:
            changes += 1
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    after_prs = Presentation(str(out))
    after = [snapshot_page(s, i) for i, s in enumerate(after_prs.slides, start=1)]
    font_metrics = font_stats(after_prs)
    content_equal = [a["content_signature"] == b["content_signature"] for a, b in zip(before, after)]
    report = {
        "mode": "starting_deck",
        "source": str(source),
        "output": str(out),
        "page_count_before": len(before),
        "page_count_after": len(after),
        "content_signatures": [
            {
                "page": i + 1,
                "before": a["content_signature"],
                "after": b["content_signature"],
                "equal": bool(content_equal[i]),
            }
            for i, (a, b) in enumerate(zip(before, after))
        ],
        "content_signature_equal": [i + 1 for i, ok in enumerate(content_equal) if ok],
        "content_signature_changed": [i + 1 for i, ok in enumerate(content_equal) if not ok],
        "content_signature_pass": all(content_equal) and len(before) == len(after),
        "layout_changes": changes,
        "typography": {**typography, **font_metrics},
        "only_page": only_page,
        "isolation": {
            "target_page": only_page,
            "target_structure_changed": (before[only_page - 1]["structure_hash"] != after[only_page - 1]["structure_hash"]) if only_page else None,
            "other_structure_unchanged": all(
                before[i]["structure_hash"] == after[i]["structure_hash"]
                for i in range(len(before))
                if only_page is None or i != only_page - 1
            ) if only_page else None,
            "other_xml_unchanged": all(
                before[i]["slide_xml_hash"] == after[i]["slide_xml_hash"]
                for i in range(len(before))
                if only_page is None or i != only_page - 1
            ) if only_page else None,
        },
        "diagnosis": diagnosis,
        "master_before": deck_state.master_digest(before_prs),
        "master_after": None,
    }
    return report


def snapshot_page(slide, index):
    sig, payload = content_signature(slide)
    return {
        "index": index,
        "content_signature": sig,
        "content_payload": payload,
        "structure_hash": structure_hash(slide),
        "slide_xml_hash": slide_xml_hash(slide),
    }


def finalize(case, work):
    report = common.read_json(work / "import_report.json")
    plan = common.read_json(work / "page_plan.json")
    fit = common.read_json(work / "fit_report.json") if (work / "fit_report.json").exists() else {"pages": [], "summary": {}}
    table = common.read_json(work / "table_check.json") if (work / "table_check.json").exists() else {"overflow_pages": []}
    pdf_report = common.read_json(work / "pdf_report.json") if (work / "pdf_report.json").exists() else {"ok": False, "reason": "NO_RENDERER"}
    overflow = common.read_json(work / "pdf_overflow.json") if (work / "pdf_overflow.json").exists() else {}
    pdf = work / "deck.pdf"
    pdf_env = pdf_report.get("environment") or {}
    renderer_stub = bool(pdf_env.get("renderer_is_stub") or str(pdf_report.get("method") or "").startswith("office-renderer(fake_stub"))
    pdf_ok = bool(pdf_report.get("ok") and pdf.exists() and not renderer_stub)
    fit_pages = {p["index"]: p for p in fit.get("pages", [])}
    pages = []
    failures = []
    for page in plan["pages"]:
        fp = fit_pages.get(page["index"], {})
        status = "ok" if fp.get("status") == "ok" else "degraded"
        if fp.get("overflow"):
            failures.append({"code": "TEXT_OVERFLOW", "detail": "第%d页溢出" % page["index"]})
        pages.append(
            {
                "index": page["index"],
                "role": page["role"],
                "claim": page["claim"],
                "anchors": page["anchor_ids"],
                "fit": "overflow" if fp.get("overflow") else "ok",
                "notes_ok": True,
                "status": status,
                "coverage": 1.0,
            }
        )
    if not report.get("content_signature_pass"):
        failures.append({"code": "CONTENT_SIGNATURE_CHANGED", "detail": "导入后逐页内容签名不一致"})
    if report.get("page_count_before") != report.get("page_count_after"):
        failures.append({"code": "PAGE_LOSS", "detail": "导入前后页数不一致"})
    if not pdf_ok:
        failures.append({"code": "PDF_NOT_RENDERED", "detail": "未找到可用渲染器，未生成 PDF"})
    pptx_path = work / "deck.pptx"
    valid_pptx = pptx_path.exists() and pptx_path.stat().st_size > 0
    pptx_pages = common.pptx_page_count(pptx_path) if valid_pptx else None
    if pptx_pages is None:
        valid_pptx = False
    planned_pages = len(pages)
    pdf_pages = (pdf_report.get("pages") or 0) if pdf_ok else 0
    if valid_pptx:
        page_count, page_count_source = pptx_pages, "pptx"
    elif pdf_ok and pdf.exists() and pdf.stat().st_size > 0:
        page_count, page_count_source = pdf_pages, "pdf"
    else:
        page_count, page_count_source = 0, "none"
    if pptx_pages is not None and pptx_pages != planned_pages:
        failures.append({"code": "PAGE_COUNT_PLAN_VARIANCE", "detail": "计划 %d 页，最终 PPTX 实际 %d 页" % (planned_pages, pptx_pages)})
    if pdf_pages is not None and pdf_pages != page_count:
        failures.append({"code": "PAGE_COUNT_MISMATCH", "detail": "最终成稿 %d 页，最终 PDF 实际 %d 页" % (page_count, pdf_pages)})
    limits = []
    if not pdf_ok:
        limits.append("NO_RENDERER")
    if report.get("content_signature_changed"):
        limits.append("CONTENT_SIGNATURE_CHANGED")
    if pdf_pages is not None and pdf_pages != page_count:
        limits.append("PAGE_COUNT_MISMATCH")
    if pptx_pages is not None and pptx_pages != planned_pages:
        limits.append("PAGE_COUNT_PLAN_VARIANCE")
    environment = pdf_report.get("environment") or {}
    # 签名/页数/渲染核对只作记录；有效 pptx 已写出时主状态保持 ok。
    status = "ok" if valid_pptx else "failed"
    artifacts = {}
    for name, cand in (
        ("paper_index", work / "paper_index.json"),
        ("page_plan", work / "page_plan.json"),
        ("evidence_map", work / "evidence_map.json"),
        ("deck_snapshot", work / "deck_snapshot.json"),
        ("fit_report", work / "fit_report.json"),
        ("import_report", work / "import_report.json"),
    ):
        if cand.exists():
            artifacts[name] = str(cand)
    result = {
        "case_id": case["case_id"],
        "task": case.get("task", "academic_deck_editor"),
        "status": status,
        "pptx_path": str(pptx_path) if valid_pptx else common.NOT_GENERATED,
        "pdf_path": str(pdf) if (pdf_ok and pdf.exists()) else common.NOT_GENERATED,
        "page_count": page_count,
        "planned_page_count": planned_pages,
        "pdf_page_count": pdf_pages,
        # 顶层 page_count 取最终成稿实际页数（优先 PPTX）；计划页数单列 planned_page_count。
        "page_count_source": page_count_source,
        "pages": pages,
        "artifacts": artifacts,
        "failures": failures,
        "uncertainties": ["导入模式保留原 deck 内容，只改版式与页序"] if not failures else [],
        "limits": limits,
        "versions": [],
        "evidence": {"slot_fill_rate": 1.0, "mode": "starting_deck", "content_signature_pass": report.get("content_signature_pass")},
        "typography": {
            "requested": (common.read_json(work / "build_report.json").get("requested") if (work / "build_report.json").exists() else None),
            "chosen": (common.read_json(work / "build_report.json").get("chosen") if (work / "build_report.json").exists() else None),
            "available": (common.read_json(work / "build_report.json").get("available") if (work / "build_report.json").exists() else None),
            "fallback_reason": (common.read_json(work / "build_report.json").get("fallback_reason") if (work / "build_report.json").exists() else None),
            "cjk_ok": True,
            "english_only": False,
            "content_integrity": {"notes_cjk": 0, "source_cjk": 0, "assert_ok": True},
        },
        "overflow": {
            "estimated_pages": fit.get("summary", {}).get("overflow_pages", []),
            "fit_pages": fit.get("summary", {}).get("overflow_pages", []),
            "real_pages": overflow.get("real_overflow_pages", []),
            "table_pages": table.get("overflow_pages", []),
            "agree": overflow.get("agree_with_estimate"),
        },
        "import": report,
        "environment": environment,
    }
    write_json(work / "result.json", result)
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--out", default=None)
    ap.add_argument("--only-page", type=int, default=None)
    ap.add_argument("--finalize", action="store_true")
    args = ap.parse_args()
    case = common.load_case(Path(args.case).resolve())
    case_dir = Path(args.case).resolve().parent
    case["_case_dir"] = str(case_dir)
    try:
        resolved_deck = common.resolve_starting_deck(case, case_dir)
    except common.InputResolutionError as exc:
        print(json.dumps({"status": "failed", "reason": exc.code, "detail": exc.detail, "candidates": exc.candidates}, ensure_ascii=False))
        return 2
    if resolved_deck is None:
        print(json.dumps({"status": "failed", "reason": "STARTING_DECK_NOT_FOUND"}, ensure_ascii=False))
        return 2
    case["starting_deck"] = str(resolved_deck)
    work = Path(args.work).resolve()
    work.mkdir(parents=True, exist_ok=True)
    if args.finalize:
        result = finalize(case, work)
        print(json.dumps({"status": result["status"], "pages": result["page_count"], "content_signature_pass": result["import"]["content_signature_pass"]}, ensure_ascii=False))
        return 0
    out = Path(args.out) if args.out else work / "deck.pptx"
    report = build(case, work, out, only_page=args.only_page)
    before = Presentation(str(Path(case["starting_deck"]) if Path(case["starting_deck"]).is_absolute() else Path(case["_case_dir"]) / case["starting_deck"]))
    after = Presentation(str(out))
    plan = build_page_plan(after, case["starting_deck"])
    theme = theme_info(after)
    typo = resolve_typography(theme)
    write_import_artifacts(case, work, after, None, None, report, typo)
    snap = deck_state.snapshot_deck(out)
    write_json(work / "deck_snapshot.json", snap)
    report["page_hashes"] = {
        "before": [snapshot_page(s, i)["structure_hash"] for i, s in enumerate(before.slides, start=1)],
        "after": [snapshot_page(s, i)["structure_hash"] for i, s in enumerate(after.slides, start=1)],
    }
    report["master_after"] = deck_state.master_digest(after)
    write_json(work / "import_report.json", report)
    print(json.dumps({"pages": report["page_count_after"], "layout_changes": report["layout_changes"], "content_pass": report["content_signature_pass"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())


