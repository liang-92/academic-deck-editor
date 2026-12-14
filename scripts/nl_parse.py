"""自然语言 → 9 种结构化编辑指令。

只做加法：解析层把自由指令映射到既有 op，不改变 edit_page 的执行语义。
每条结果带置信度；低于阈值、缺页号或指向不明时拒绝，并给出可用的合法指令。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

OPS = [
    ("retitle", "标题", "把第 2 页标题改成“新标题”"),
    ("compress", "正文", "把第 3 页压缩到 30 字、最多 3 条"),
    ("expand", "正文", "第 4 页加一条：补充证据"),
    ("set_notes", "备注", "第 1 页备注写：先讲背景"),
    ("move_page", "页", "把第 5 页移到第 2 页"),
    ("reorder", "页", "按 1,3,2 重排"),
    ("delete_page", "页", "删掉第 4 页"),
    ("insert_chart", "图表", "第 4 页插入柱状图，锚点 fig:2"),
    ("change_language", "标题", "第 2 页切换成英文"),
]
OP_NAMES = [o[0] for o in OPS]
ELEMENT = {o[0]: o[1] for o in OPS}
EXAMPLES = {o[0]: o[2] for o in OPS}

PAGE = r"(?:第\s*)?(\d+)\s*(?:页|张|页幻灯片)"
QUOTED = r"[“\"「『](.+?)[”\"」』]"


def norm(text):
    return re.sub(r"\s+", " ", (text or "").strip())


def page_of(text):
    m = re.search(PAGE, text)
    return int(m.group(1)) if m else None


def build(kind, **params):
    return {"op": kind, "element": ELEMENT[kind], **params}


def parse_rule(text):
    """返回 (op_dict, confidence, rule_name) 或 (None, 0, None)。"""
    t = norm(text)

    m = re.search(PAGE + r".{0,6}?(?:标题|题目).{0,4}?(?:改成|改为|换成|写成|写为)\s*" + QUOTED, t)
    if m:
        return build("retitle", page=int(m.group(1)), text=m.group(2).strip()), 0.95, "retitle"

    m = re.search(PAGE + r".{0,4}?(?:压缩|精简|缩短)(?:到|为|成)?\s*(\d+)?\s*(?:个)?字?(?:.{0,6}?最多\s*(\d+)\s*条)?", t)
    if m:
        params = {"page": int(m.group(1))}
        if m.group(2):
            params["max_chars"] = int(m.group(2))
        if m.group(3):
            params["max_bullets"] = int(m.group(3))
        return build("compress", **params), 0.9 if m.group(2) or m.group(3) else 0.72, "compress"

    m = re.search(PAGE + r".{0,4}?(?:加|添加|补)(?:上)?(?:一|1)\s*条(?:要点|内容)?\s*[：:]\s*(.+)", t)
    if m:
        return build("expand", page=int(m.group(1)), add_bullets=[m.group(2).strip()]), 0.9, "expand"

    m = re.search(PAGE + r".{0,4}?(?:备注|讲稿|备注栏).{0,3}?(?:写|加|改成|改为)\s*[：:]?\s*(.+)", t)
    if m:
        return build("set_notes", page=int(m.group(1)), transition=m.group(2).strip()), 0.86, "set_notes"

    m = re.search(r"(?:把|将)?\s*" + PAGE + r".{0,3}?(?:移|放|挪)到\s*(?:第\s*)?(\d+)\s*页", t)
    if m:
        return build("move_page", page=int(m.group(1)), **{"from": int(m.group(1)), "to": int(m.group(2))}), 0.92, "move_page"

    m = re.search(r"(?:按|按照)\s*([\d,，、\s]+)\s*(?:排序|重排|顺序)", t)
    if m:
        order = [int(x) for x in re.findall(r"\d+", m.group(1))]
        return build("reorder", page=None, order=order), 0.9, "reorder"

    m = re.search(r"(?:删除|删掉|去掉)\s*" + PAGE, t)
    if m:
        return build("delete_page", page=int(m.group(1))), 0.93, "delete_page"

    m = re.search(PAGE + r".{0,4}?(?:插入|加|添加)(?:一个|一张)?\s*(图表|柱状图|折线图|饼图|条形图)(?:.{0,8}?(?:锚点|anchor)\s*([a-zA-Z]+:\d+))?", t)
    if m:
        return build("insert_chart", page=int(m.group(1)), anchor=m.group(3) or "", unit=""), 0.85 if m.group(3) else 0.72, "insert_chart"

    m = re.search(PAGE + r".{0,4}?(?:切换|改|换)成?\s*(英文|中文|英语)", t)
    if m:
        lang = "en" if m.group(2) in ("英文", "英语") else "zh"
        return build("change_language", page=int(m.group(1)), lang=lang), 0.9, "change_language"

    return None, 0.0, None


def alternatives():
    return [{"op": name, "example": EXAMPLES[name]} for name in OP_NAMES]


def parse(instruction, deck_pages=None):
    text = norm(instruction)
    op, conf, rule = parse_rule(text)
    result = {
        "instruction": text,
        "op": op,
        "rule": rule,
        "confidence": round(conf, 2),
        "reject_code": None,
        "alternatives": [],
        "deck_pages": deck_pages,
    }
    if op is None:
        result["reject_code"] = "LOW_CONFIDENCE"
        result["alternatives"] = alternatives()
        return result
    page = op.get("page")
    if page is None and op["op"] != "reorder":
        result["reject_code"] = "PAGE_REQUIRED"
        result["alternatives"] = alternatives()
        return result
    if deck_pages and page is not None and not (1 <= page <= int(deck_pages)):
        result["reject_code"] = "PAGE_OUT_OF_RANGE"
        result["alternatives"] = alternatives()
        return result
    if op["op"] == "insert_chart" and not op.get("anchor"):
        result["reject_code"] = "PARAM_REQUIRED"
        result["alternatives"] = alternatives()
        return result
    if conf < 0.7:
        result["reject_code"] = "LOW_CONFIDENCE"
        result["alternatives"] = alternatives()
        return result
    op["instruction"] = text
    op["confidence"] = round(conf, 2)
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--instruction", required=True)
    ap.add_argument("--pages", type=int, default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    result = parse(args.instruction, args.pages)
    if args.out:
        Path(args.out).write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False))
    return 0 if result["op"] and not result["reject_code"] else 3


if __name__ == "__main__":
    sys.exit(main())