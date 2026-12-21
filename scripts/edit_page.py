"""局部编辑：只动目标页的目标形状，母版只读；每次编辑后记录版本并做数字复核。

支持的操作（ops.json 为数组，按顺序执行）：
    {"op":"retitle","page":2,"text":"新的标题"}
    {"op":"compress","page":3,"max_chars":34,"max_bullets":3}
    {"op":"expand","page":3,"add_bullets":["..."]}
    {"op":"set_notes","page":1,"transition":"…","emphasis":"…","backup":"…"}
    {"op":"move_page","from":5,"to":2}
    {"op":"reorder","order":[1,3,2]}
    {"op":"delete_page","page":4}
    {"op":"insert_chart","page":4,"anchor":"fig:2","unit":"%"}
    {"op":"change_language","page":2,"lang":"en"}   # 整页翻译标题+正文+备注；无法完整翻译则 rejected

用法：
    python scripts/edit_page.py --work work --ops ops.json [--pptx work/deck.pptx]
返回：
    stdout 一行 JSON {applied, rejected, version, shapes_touched}
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from copy import deepcopy
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import deck_state
import insert_chart
import nl_parse
from common import norm_space, overlap_pairs, write_json

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

EMU = 12700


def slide_at(prs, index):
    for i, slide in enumerate(prs.slides, start=1):
        if i == index:
            return slide
    raise IndexError("页号越界：%d" % index)


def body_shape(slide):
    for sh in slide.shapes:
        if sh.name in ("T_body", "T_sub_fallback", "T_body_fallback") and sh.has_text_frame:
            return sh
    for sh in slide.placeholders:
        try:
            if sh.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE) and sh.has_text_frame:
                return sh
        except ValueError:
            continue
    return None


def title_shape(slide):
    for sh in slide.shapes:
        if sh.name == "T_title":
            return sh
    for sh in slide.placeholders:
        try:
            if sh.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) and sh.has_text_frame:
                return sh
        except ValueError:
            continue
    return None


def _run_has_script(run):
    rpr = run._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
    if rpr is None:
        rpr = run._r.get_or_add_rPr() if hasattr(run._r, "get_or_add_rPr") else None
    if rpr is None:
        return False
    return rpr.get("baseline") not in (None, "", "0")


def _note_script_flatten(work, shape, new_lines):
    """改写会重建段落：若原段含上/下标 run 且文本确实变化，写 limits 说明。"""
    if shape is None or not getattr(shape, "has_text_frame", False):
        return
    old_lines = [p.text for p in shape.text_frame.paragraphs]
    if old_lines == list(new_lines):
        return
    if any(_run_has_script(run) for para in shape.text_frame.paragraphs for run in para.runs):
        path = Path(work) / "edit_limits.json"
        items = common.read_json(path) if path.exists() else []
        if not isinstance(items, list):
            items = []
        if "SUPERSCRIPT_SUBSCRIPT_FLATTENED" not in items:
            items.append("SUPERSCRIPT_SUBSCRIPT_FLATTENED")
            write_json(path, items)


def rewrite(shape, lines, size=None):
    tf = shape.text_frame
    tf.word_wrap = True
    # 文字完全一致时不重建段落，保留原有 run 级样式（字号、颜色、上下标 baseline）。
    existing = [p.text for p in tf.paragraphs]
    if existing == list(lines):
        return
    base_rpr = None
    for para in tf.paragraphs:
        for run in para.runs:
            rpr = run._r.find(qn("a:rPr"))
            if rpr is not None:
                base_rpr = deepcopy(rpr)
                break
        if base_rpr is not None:
            break
    base_size = size
    base_space_after = None
    base_line_spacing = None
    for para in tf.paragraphs:
        if base_space_after is None and para.space_after is not None:
            base_space_after = para.space_after
        if base_line_spacing is None and para.line_spacing is not None:
            base_line_spacing = para.line_spacing
        if base_size is None:
            for run in para.runs:
                if run.font.size is not None:
                    base_size = run.font.size.pt
                    break
        if base_size is not None and base_space_after is not None and base_line_spacing is not None:
            break
    tf.clear()
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = base_space_after if base_space_after is not None else Pt(6)
        if base_line_spacing is not None:
            p.line_spacing = base_line_spacing
        run = p.add_run()
        run.text = line
        if base_rpr is not None:
            new_rpr = deepcopy(base_rpr)
            if size is not None:
                new_rpr.set("sz", str(int(round(size * 100))))
            elif base_size and new_rpr.get("sz") is None:
                new_rpr.set("sz", str(int(round(base_size * 100))))
            old_rpr = run._r.find(qn("a:rPr"))
            if old_rpr is not None:
                run._r.remove(old_rpr)
            run._r.insert(0, new_rpr)
        elif base_size:
            run.font.size = Pt(base_size)


def add_body_textbox(prs, slide, lines):
    """目标页没有正文占位符时，在标题下方补一个可编辑文本框，不跳过编辑。"""
    title = title_shape(slide)
    if title is not None:
        left = title.left
        top = title.top + title.height + Inches(0.15)
        width = title.width
    else:
        left = Inches(0.9)
        top = Inches(1.6)
        width = prs.slide_width - Inches(1.8)
    height = prs.slide_height - top - Inches(0.55)
    box = slide.shapes.add_textbox(left, top, width, height)
    box.name = "T_body_fallback"
    rewrite(box, lines, size=28)
    return box


def reorder_slides(prs, order):
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    if sorted(order) != list(range(1, len(ids) + 1)):
        raise ValueError("order 必须是 1..N 的排列")
    for element in ids:
        sldIdLst.remove(element)
    for idx in order:
        sldIdLst.append(ids[idx - 1])


def delete_slide(prs, index):
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    if not 1 <= index <= len(ids):
        raise IndexError("页号越界")
    rId = ids[index - 1].rId
    prs.part.drop_rel(rId)
    sldIdLst.remove(ids[index - 1])


def numbers_ok(text, anchor_texts, allowed):
    _, unmatched = common.number_consistency(text, anchor_texts, allowed)
    return not unmatched, unmatched



_NUM_TOKEN_RE = re.compile(r"\d+(?:\.\d+)?(?:\s*(?:%|mg/L|g/L|μg/L|ug/L|mL|L|mg|g|天|小时|分钟|倍|毫米|μm|nm|eV|℃|个|例|名|次|页|条))?")


def _safe_truncate(text, budget):
    """按 token 边界截断，不切断数字与单位，避免截出原文不存在的数字。"""
    s = norm_space(text)
    if budget <= 0:
        return ""
    if len(s) <= budget:
        return s
    cut = budget
    for m in _NUM_TOKEN_RE.finditer(s):
        if m.start() < cut < m.end():
            cut = m.start()
            break
    if cut <= 0:
        # 预算比首个数字 token 还短：去掉数字 token，保留其后的文字片段（若预算允许）
        return ""
    out = s[:cut].rstrip("，；、,;：:=+ ")
    return out


def _compress_bullets_to_budget(source, max_chars, max_bullets):
    """整页预算：len(bullets)<=max_bullets 且 sum(len(b))<=max_chars 同时满足。"""
    max_chars = int(max_chars)
    max_bullets = int(max_bullets)
    if max_chars < 4 or max_bullets < 1:
        return []
    src = [norm_space(b) for b in (source or []) if norm_space(b)]
    if not src:
        return []
    kept = src[:max_bullets]
    if sum(len(b) for b in kept) <= max_chars:
        return kept
    n = len(kept)
    # 先平均分配预算并做 token 安全截断，再把剩余预算顺序补给前几条。
    budgets = [max_chars // n] * n
    rem = max_chars - sum(budgets)
    for i in range(rem):
        budgets[i] += 1
    out = [_safe_truncate(b, budgets[i]) for i, b in enumerate(kept)]
    # 若某条截空了，把它的预算让给其他非空条；最后按实际总长继续扩展前缀。
    used = sum(len(x) for x in out)
    for i in range(n):
        if used >= max_chars:
            break
        extra = max_chars - used
        src_i = kept[i]
        if len(out[i]) < len(src_i):
            target_len = min(len(src_i), len(out[i]) + extra)
            grown = _safe_truncate(src_i, target_len)
            if len(grown) > len(out[i]):
                used += len(grown) - len(out[i])
                out[i] = grown
    out = [x for x in out if x]
    while sum(len(x) for x in out) > max_chars and out:
        # 极端 token 边界兜底：从最长条目末端按安全边界收缩
        idx = max(range(len(out)), key=lambda k: len(out[k]))
        out[idx] = _safe_truncate(out[idx], max(0, len(out[idx]) - 1))
        out = [x for x in out if x]
    return out


def _strip_unmatched_numbers(bullets, unmatched):
    """若截断后出现无法回指源锚点的数字，移除对应数字 token 后再复核。"""
    keys = set(unmatched or [])
    if not keys:
        return bullets
    out = []
    for b in bullets:
        spans = []
        for m in _NUM_TOKEN_RE.finditer(b):
            nks = common.number_keys(m.group(0))
            if any(k in keys for k in nks):
                spans.append((m.start(), m.end()))
        if not spans:
            out.append(b)
            continue
        res, last = [], 0
        for st, ed in spans:
            res.append(b[last:st])
            last = ed
        res.append(b[last:])
        cleaned = norm_space("".join(res))
        if cleaned:
            out.append(cleaned)
    return out


EN_TITLE_MAP = {
    "研究背景与科学问题": "Research Background and Scientific Questions",
    "研究方法与数据": "Research Methods and Data",
    "主要实验结果": "Key Experimental Results",
    "机制讨论与证据": "Mechanism Discussion and Evidence",
    "稳健性与验证": "Robustness and Validation",
    "局限与展望": "Limitations and Outlook",
    "结论与下一步": "Conclusions and Next Steps",
    "补充分析一": "Supplementary Analysis I",
    "补充分析二": "Supplementary Analysis II",
    "补充分析三": "Supplementary Analysis III",
}


def _has_cjk(text):
    return any("\u4e00" <= ch <= "\u9fff" for ch in (text or ""))


def _translate_to_en(text):
    """受控学术术语表翻译；无法完整翻译返回 None（调用方标 rejected/unsupported_translation）。"""
    s = norm_space(text)
    if not s:
        return ""
    if not _has_cjk(s):
        return s
    if s in EN_TITLE_MAP:
        return EN_TITLE_MAP[s]
    m = re.fullmatch(r"讲解备注：(.+?)（源页）。?", s)
    if m:
        title = m.group(1)
        en_title = EN_TITLE_MAP.get(title)
        if not en_title:
            return None
        return "Speaker notes: %s (source slide)." % en_title
    m = re.fullmatch(r"第(\d+)页要点：研究对象为评估体系，样本量 n=(\d+)。?", s)
    if m:
        return "Slide %s key point: the study evaluates an assessment system with sample size n=%s." % (m.group(1), m.group(2))
    m = re.fullmatch(r"关键结果：高剂量组响应为\s*([^，。]+)，较对照提升\s*([^。]+?)。?", s)
    if m:
        high, inc = m.group(1).strip(), m.group(2).strip()
        if not _has_cjk(high) and not _has_cjk(inc):
            return "Key result: high-dose response is %s, up %s versus control." % (high, inc)
    m = re.fullmatch(r"证据来源：图(\d+)\s*与表(\d+)；结论不超出数据。?", s)
    if m:
        return "Evidence: Figure %s and Table %s; conclusions stay within the data." % (m.group(1), m.group(2))
    # 通用短术语替换，仅当替换后无剩余 CJK 才视为已翻译。
    table = [
        ("研究对象", "study subject"), ("评估体系", "assessment system"), ("样本量", "sample size"),
        ("关键结果", "key result"), ("证据来源", "evidence source"), ("结论", "conclusion"),
        ("局限与展望", "limitations and outlook"), ("局限", "limitations"), ("展望", "outlook"),
        ("研究背景", "research background"), ("研究方法", "research methods"), ("实验结果", "experimental results"),
        ("源页", "source slide"), ("与", " and "), ("表", "Table "), ("图", "Figure "),
    ]
    out = s
    for zh, en in table:
        out = out.replace(zh, en)
    out = out.replace("；", "; ").replace("，", ", ").replace("。", ".")
    if _has_cjk(out):
        return None
    return norm_space(out)

def apply_ops(work, ops, pptx_path=None, per_op=False):
    work = Path(work)
    pptx_path = Path(pptx_path) if pptx_path else work / "deck.pptx"
    verification = deck_state.verify(pptx_path, work)
    if not verification.get("ok"):
        code = verification.get("failure_code") or "MASTER_MODIFIED"
        history = deck_state.load_history(work)
        current = len(history.get("versions", [])) or 1
        return {
            "applied": [],
            "rejected": [{"op": "*", "reason": code, "detail": verification.get("failure")}],
            "failure_code": code,
            "version": current,
            "shapes_touched": 0,
            "no_op": True,
        }
    plan = common.read_json(work / "page_plan.json")
    index = common.read_json(work / "paper_index.json")
    allowed = common.citation_numbers(index)
    prs = Presentation(str(pptx_path))

    applied, rejected = [], []
    shapes_touched = 0
    batch = []

    def canonical(op):
        kind, page = op.get("op"), op.get("page")
        if kind == "retitle":
            return "把第 %s 页标题改成“%s”" % (page, op.get("text", ""))
        if kind == "compress":
            return "把第 %s 页压缩到 %s 字、最多 %s 条" % (page, op.get("max_chars", 34), op.get("max_bullets", 3))
        if kind == "expand":
            return "第 %s 页加一条：%s" % (page, "；".join(op.get("add_bullets", [])))
        if kind == "set_notes":
            return "第 %s 页备注写：%s" % (page, op.get("transition", ""))
        if kind == "move_page":
            return "把第 %s 页移到第 %s 页" % (op.get("from"), op.get("to"))
        if kind == "reorder":
            return "按 %s 重排" % ",".join(str(v) for v in op.get("order", []))
        if kind == "delete_page":
            return "删掉第 %s 页" % page
        if kind == "insert_chart":
            return "第 %s 页插入图表，锚点 %s" % (page, op.get("anchor", ""))
        if kind == "change_language":
            return "第 %s 页切换成%s" % (page, "英文" if op.get("lang") == "en" else "中文")
        return str(kind)

    def mark(entry):
        entry["instruction"] = op.get("instruction") or canonical(op)
        entry["element"] = op.get("element") or nl_parse.ELEMENT.get(op.get("op"), "页")
        applied.append(entry)

    def commit(reason):
        prs.save(str(pptx_path))
        targets = sorted({item.get("page") for item in batch if item.get("page")})
        return deck_state.record(work, pptx_path, reason, {"ops": list(batch), "target_pages": targets})

    for op in ops:
        kind = op.get("op")
        page = op.get("page")
        try:
            if kind == "insert_chart":
                prs.save(str(pptx_path))  # 先把本批次已改的内容落盘，避免重载丢编辑
                result = insert_chart.insert(work, int(page), op["anchor"], op.get("unit", ""), op.get("citation", ""), str(pptx_path), record=False)
                if result.get("ok"):
                    four = result.get("four_checks") or {}
                    mark({"op": kind, "page": page, "anchor": op["anchor"], "number": four.get("number"),
                          "unit": four.get("unit"), "citation": four.get("citation"), "caption": result.get("caption"),
                          "checks": result.get("checks")})
                    chart_log_path = work / "chart_check.json"
                    chart_log = common.read_json(chart_log_path) if chart_log_path.exists() else []
                    if not isinstance(chart_log, list):
                        chart_log = []
                    chart_log.append({"page": page, "anchor": op["anchor"], "number": four.get("number"),
                                      "unit": four.get("unit"), "citation": four.get("citation"),
                                      "caption": result.get("caption"), "checks": result.get("checks"),
                                      "four_checks": four})
                    common.write_json(chart_log_path, chart_log)
                    plan = common.read_json(work / "page_plan.json")
                    prs = Presentation(str(pptx_path))
                else:
                    rejected.append({"op": kind, "page": page, "reason": result.get("reason"), "checks": result.get("checks")})
                continue

            if kind in ("move_page", "reorder", "delete_page"):
                if kind == "move_page":
                    src, dst = int(op["from"]), int(op["to"])
                    order = list(range(1, len(prs.slides._sldIdLst) + 1))
                    order.remove(src)
                    order.insert(dst - 1, src)
                elif kind == "reorder":
                    order = [int(v) for v in op["order"]]
                else:
                    delete_slide(prs, int(page))
                    plan["pages"] = [p for p in plan["pages"] if p["index"] != int(page)]
                    for i, p in enumerate(plan["pages"], start=1):
                        p["index"] = i
                    mark({"op": kind, "page": page})
                    continue
                reorder_slides(prs, order)
                by_index = {p["index"]: p for p in plan["pages"]}
                plan["pages"] = [by_index[i] for i in order if i in by_index]
                for i, p in enumerate(plan["pages"], start=1):
                    p["index"] = i
                mark({"op": kind, "order": order})
                continue

            target = next((p for p in plan["pages"] if p["index"] == int(page)), None)
            if target is None:
                rejected.append({"op": kind, "page": page, "reason": "PAGE_NOT_FOUND"})
                continue
            slide = slide_at(prs, int(page))
            anchor_texts = [index["anchors"][a]["text"] for a in target.get("anchor_ids", []) if a in index["anchors"]]

            if kind == "retitle":
                shape = title_shape(slide)
                if shape is None:
                    rejected.append({"op": kind, "page": page, "reason": "TITLE_SHAPE_MISSING"})
                    continue
                _note_script_flatten(work, shape, [op["text"]])
                rewrite(shape, [op["text"]])
                target["title"] = op["text"]
                shapes_touched += 1
                mark({"op": kind, "page": page})

            elif kind == "compress":
                max_chars = int(op.get("max_chars", 34))
                max_bullets = int(op.get("max_bullets", 3))
                bullets = _compress_bullets_to_budget(target["bullets"], max_chars, max_bullets)
                ok, unmatched = numbers_ok(" ".join(bullets), anchor_texts, allowed)
                if not ok:
                    bullets = _strip_unmatched_numbers(bullets, unmatched)
                    bullets = _compress_bullets_to_budget(bullets, max_chars, max_bullets)
                    ok, unmatched = numbers_ok(" ".join(bullets), anchor_texts, allowed)
                total_chars = sum(len(b) for b in bullets)
                if not bullets or len(bullets) > max_bullets or total_chars > max_chars:
                    rejected.append({
                        "op": kind, "page": page, "reason": "BUDGET_INFEASIBLE",
                        "bullets": len(bullets), "chars": total_chars,
                        "max_bullets": max_bullets, "max_chars": max_chars,
                        "edit_applied": False, "applied": False,
                    })
                    continue
                if not ok:
                    rejected.append({
                        "op": kind, "page": page, "reason": "NUMBER_LOST:%s" % ",".join(unmatched),
                        "edit_applied": False, "applied": False,
                    })
                    continue
                shape = body_shape(slide)
                fallback = None
                if shape is None or not shape.text_frame.text.strip():
                    shape = add_body_textbox(prs, slide, bullets)
                    fallback = "TEXTBOX_INSERTED"
                else:
                    _note_script_flatten(work, shape, bullets)
                    rewrite(shape, bullets)
                target["bullets"] = bullets
                target["claim"] = bullets[0]
                if fallback:
                    target["body_fallback"] = shape.name
                shapes_touched += 1
                mark({"op": kind, "page": page, "bullets": len(bullets), "chars": total_chars,
                      "max_bullets": max_bullets, "max_chars": max_chars,
                      "fallback": fallback, "edit_applied": True, "applied": True})

            elif kind == "expand":
                add = [norm_space(b) for b in op.get("add_bullets", []) if norm_space(b)]
                ok, unmatched = numbers_ok(" ".join(add), anchor_texts, allowed)
                if not ok:
                    rejected.append({"op": kind, "page": page, "reason": "NUMBER_NOT_IN_SOURCE:%s" % ",".join(unmatched)})
                    continue
                bullets = target["bullets"] + add
                if len(bullets) > 5:
                    rejected.append({"op": kind, "page": page, "reason": "TOO_MANY_BULLETS"})
                    continue
                shape = body_shape(slide)
                fallback = None
                if shape is None or not shape.text_frame.text.strip():
                    shape = add_body_textbox(prs, slide, bullets)
                    fallback = "TEXTBOX_INSERTED"
                else:
                    _note_script_flatten(work, shape, bullets)
                    rewrite(shape, bullets)
                target["bullets"] = bullets
                if fallback:
                    target["body_fallback"] = shape.name
                shapes_touched += 1
                mark({"op": kind, "page": page, "bullets": len(bullets), "fallback": fallback})

            elif kind == "set_notes":
                target.setdefault("notes", {})
                for key in ("transition", "emphasis", "backup"):
                    if key in op:
                        target["notes"][key] = op[key]
                limit = ((plan.get("deck") or {}).get("time") or {}).get("notes_char_limit")
                if limit:
                    remaining = int(limit)
                    for key in ("transition", "emphasis", "backup"):
                        text = target["notes"].get(key, "") or ""
                        if len(text) > remaining:
                            text = text[: max(0, remaining - 1)] + "…"
                        target["notes"][key] = text
                        remaining = max(0, remaining - len(text))
                page_text = " ".join([target.get("title", "")] + target["bullets"])
                dup = any(overlap_pairs(target["notes"].get(k, ""), page_text) > 0 for k in ("transition", "emphasis", "backup"))
                slide.notes_slide.notes_text_frame.text = "\n".join(
                    ["过渡：" + target["notes"].get("transition", ""), "强调：" + target["notes"].get("emphasis", ""), "补充证据：" + target["notes"].get("backup", "")]
                )
                shapes_touched += 1
                mark({"op": kind, "page": page, "notes_duplicate_body": dup})

            elif kind == "change_language":
                lang = op.get("lang")
                if lang != "en":
                    rejected.append({"op": kind, "page": page, "reason": "UNSUPPORTED_LANGUAGE:%s" % lang,
                                     "edit_applied": False, "applied": False})
                    continue
                tshape = title_shape(slide)
                bshape = body_shape(slide)
                orig_title = tshape.text_frame.text if tshape is not None and tshape.text_frame.text.strip() else target.get("title", "")
                body_lines = []
                if bshape is not None and bshape.text_frame.text.strip():
                    body_lines = [norm_space(p.text) for p in bshape.text_frame.paragraphs if norm_space(p.text)]
                if not body_lines:
                    body_lines = [norm_space(b) for b in target.get("bullets", []) if norm_space(b)]
                notes_shape = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
                orig_notes = notes_shape.text if notes_shape is not None and notes_shape.text.strip() else ""
                en_title = _translate_to_en(orig_title)
                en_body = [_translate_to_en(line) for line in body_lines]
                en_notes = _translate_to_en(orig_notes) if orig_notes else ""
                all_lines = [orig_title] + body_lines + ([orig_notes] if orig_notes else [])
                cjk_before = sum(1 for line in all_lines for ch in line if "\u4e00" <= ch <= "\u9fff")
                if en_title is None or any(x is None for x in en_body) or (orig_notes and en_notes is None):
                    rejected.append({"op": kind, "page": page, "reason": "UNSUPPORTED_TRANSLATION",
                                     "lang": lang, "cjk_before": cjk_before,
                                     "edit_applied": False, "applied": False})
                    continue
                if tshape is None:
                    rejected.append({"op": kind, "page": page, "reason": "TITLE_SHAPE_MISSING",
                                     "lang": lang, "edit_applied": False, "applied": False})
                    continue
                _note_script_flatten(work, tshape, [en_title])
                rewrite(tshape, [en_title])
                translated_shapes = [tshape.name]
                if bshape is not None and bshape.text_frame.text.strip():
                    _note_script_flatten(work, bshape, en_body)
                    rewrite(bshape, en_body)
                    translated_shapes.append(bshape.name)
                else:
                    if any(en_body):
                        bshape = add_body_textbox(prs, slide, [x for x in en_body if x])
                        translated_shapes.append(bshape.name)
                if notes_shape is not None and orig_notes:
                    notes_shape.text = en_notes
                    translated_shapes.append("Notes Slide")
                if notes_shape is not None and not orig_notes:
                    notes_shape.text = ""
                target["title"] = en_title
                target["bullets"] = [x for x in en_body if x]
                target["claim"] = target["bullets"][0] if target["bullets"] else en_title
                target["notes"] = {"transition": en_notes, "emphasis": "", "backup": "", "notes_ok": True}
                target["lang"] = "en"
                after_texts = [en_title] + [x for x in en_body if x] + [en_notes or ""]
                cjk_after = sum(1 for line in after_texts for ch in line if "\u4e00" <= ch <= "\u9fff")
                if cjk_after:
                    rejected.append({"op": kind, "page": page, "reason": "TRANSLATION_RESIDUAL_CJK:%d" % cjk_after,
                                     "lang": lang, "edit_applied": False, "applied": False})
                    continue
                shapes_touched += 1
                mark({"op": kind, "page": page, "lang": lang, "cjk_before": cjk_before, "cjk_after": cjk_after,
                      "translated_shapes": translated_shapes, "edit_applied": True, "applied": True})
            else:
                rejected.append({"op": kind, "page": page, "reason": "UNKNOWN_OP"})
        except Exception as exc:  # 单条失败不影响其他编辑
            rejected.append({"op": kind, "page": page, "reason": "%s:%s" % (type(exc).__name__, exc)})

    if not applied:
        history = deck_state.load_history(work)
        current = len(history.get("versions", [])) or 1
        return {"applied": [], "rejected": rejected, "version": current, "shapes_touched": 0, "no_op": True}
    write_json(work / "page_plan.json", plan)
    batch.extend({"op": item["op"], "page": item.get("page"), "instruction": item.get("instruction"), "element": item.get("element")} for item in applied)
    entry = commit("v%d 编辑 %d 条" % (len(deck_state.load_history(work)["versions"]) + 1, len(applied)))
    return {"applied": applied, "rejected": rejected, "version": entry["version"], "shapes_touched": shapes_touched}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    ap.add_argument("--ops", default=None)
    ap.add_argument("--instruction", default=None, help="自然语言指令，先解析再执行；拒绝时输出合法指令建议")
    ap.add_argument("--pptx", default=None)
    ap.add_argument("--per-op", action="store_true", help="每条指令单独记一个版本，便于逐条回溯")
    args = ap.parse_args()
    work = Path(args.work).resolve()
    if args.instruction:
        plan = common.read_json(work / "page_plan.json")
        parsed = nl_parse.parse(args.instruction, len(plan.get("pages", [])))
        if not parsed.get("op") or parsed.get("reject_code"):
            print(json.dumps({"applied": [], "rejected": [parsed]}, ensure_ascii=False))
            return 3
        ops = [parsed["op"]]
    elif args.ops:
        ops = common.read_json(args.ops)
    else:
        ap.error("必须给 --ops 或 --instruction")
    if args.per_op:
        applied, rejected, versions, touched = [], [], [], 0
        for op in ops:
            one = apply_ops(work, [op], args.pptx, per_op=False)
            applied.extend(one["applied"])
            rejected.extend(one["rejected"])
            versions.append(one["version"])
            touched += one["shapes_touched"]
        print(json.dumps({"applied": applied, "rejected": rejected, "versions": versions, "version": versions[-1] if versions else None, "shapes_touched": touched}, ensure_ascii=False))
        return 0
    result = apply_ops(work, ops, args.pptx)
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())