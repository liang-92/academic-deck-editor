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
    {"op":"change_language","page":2,"lang":"en"}   # 仅切换标题前缀，不翻译正文，避免术语漂移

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
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import deck_state
import insert_chart
import nl_parse
from common import norm_space, overlap_pairs, write_json

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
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


def rewrite(shape, lines, size=None):
    tf = shape.text_frame
    tf.word_wrap = True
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
        if base_size:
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


def apply_ops(work, ops, pptx_path=None, per_op=False):
    work = Path(work)
    pptx_path = Path(pptx_path) if pptx_path else work / "deck.pptx"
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
                    mark({"op": kind, "page": page, "anchor": op["anchor"]})
                    plan = common.read_json(work / "page_plan.json")
                    prs = Presentation(str(pptx_path))
                else:
                    rejected.append({"op": kind, "page": page, "reason": result.get("reason")})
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
                rewrite(shape, [op["text"]])
                target["title"] = op["text"]
                shapes_touched += 1
                mark({"op": kind, "page": page})

            elif kind == "compress":
                max_chars = int(op.get("max_chars", 34))
                max_bullets = int(op.get("max_bullets", 3))
                bullets = []
                for b in target["bullets"][:max_bullets]:
                    if len(b) <= max_chars:
                        bullets.append(b)
                        continue
                    cut = b[: max_chars + 1]
                    pos = max(cut.rfind(c) for c in "，；、,;")
                    bullets.append((cut[:pos] if pos > max_chars * 0.4 else cut[:max_chars]).rstrip("，；、,; "))
                ok, unmatched = numbers_ok(" ".join(bullets), anchor_texts, allowed)
                if not ok:
                    rejected.append({"op": kind, "page": page, "reason": "NUMBER_LOST:%s" % ",".join(unmatched)})
                    continue
                shape = body_shape(slide)
                fallback = None
                if shape is None or not shape.text_frame.text.strip():
                    if not bullets:
                        rejected.append({"op": kind, "page": page, "reason": "NO_BULLETS_TO_COMPRESS", "action": "skipped"})
                        continue
                    shape = add_body_textbox(prs, slide, bullets)
                    fallback = "TEXTBOX_INSERTED"
                else:
                    rewrite(shape, bullets)
                target["bullets"] = bullets
                target["claim"] = bullets[0]
                if fallback:
                    target["body_fallback"] = shape.name
                shapes_touched += 1
                mark({"op": kind, "page": page, "bullets": len(bullets), "fallback": fallback})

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
                prefix = "Overview: " if op.get("lang") == "en" else ""
                shape = title_shape(slide)
                if shape is not None:
                    rewrite(shape, [prefix + target["title"]])
                    shapes_touched += 1
                    mark({"op": kind, "page": page, "lang": op.get("lang")})
            else:
                rejected.append({"op": kind, "page": page, "reason": "UNKNOWN_OP"})
        except Exception as exc:  # 单条失败不影响其他编辑
            rejected.append({"op": kind, "page": page, "reason": "%s:%s" % (type(exc).__name__, exc)})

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