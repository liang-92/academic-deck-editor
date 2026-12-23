"""自然语言 → 结构化编辑指令（中文/英文同义表达）。

每条结果带置信度；低于阈值、缺页号或指向不明时拒绝，并给出可用的合法指令。
支持 retitle/compress/expand/set_notes/move_page/swap_pages/reorder/delete_page/
insert_chart/change_language/set_audience。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

OPS = [
    ("retitle", "标题", "把第 2 页标题改成“新标题” / retitle slide 2 to New Title"),
    ("compress", "正文", "把第 3 页压缩到 30 字、最多 3 条 / compress slide 3 to 60 chars"),
    ("expand", "正文", "第 4 页加一条：补充证据 / add bullet to slide 4: evidence"),
    ("set_notes", "备注", "第 1 页备注写：先讲背景 / set speaker notes for slide 1 to intro"),
    ("move_page", "页", "把第 5 页移到第 2 页 / move slide 5 to 2"),
    ("swap_pages", "页", "交换第 2 页和第 5 页 / swap pages 2 and 5"),
    ("reorder", "页", "按 1,3,2 重排 / reorder pages 1,3,2"),
    ("delete_page", "页", "删掉第 4 页 / delete slide 4"),
    ("insert_chart", "图表", "第 4 页插入柱状图，锚点 fig:2 / insert chart on slide 4 anchor fig:2"),
    ("change_language", "标题", "第 2 页切换成英文 / translate slide 2 to English"),
    ("set_audience", "受众", "改为面向本科生 / change audience to undergraduate"),
]
OP_NAMES = [o[0] for o in OPS]
ELEMENT = {o[0]: o[1] for o in OPS}
EXAMPLES = {o[0]: o[2] for o in OPS}

QUOTED = r"[“\"「『'](.+?)[”\"」』']"
LANG_EN = ("en", "english", "英文", "英语")
LANG_ZH = ("zh", "中文", "汉语", "chinese", "cn")
LANG_BI = ("bilingual", "双语", "中英")


def norm(text):
    return re.sub(r"\s+", " ", (text or "").strip())


def build(kind, **params):
    return {"op": kind, "element": ELEMENT[kind], **params}


def _clean_title(s):
    s = (s or "").strip().strip("“”\"'「」『』 ")
    return s.rstrip("。.;；")


def _lang_of(token):
    t = (token or "").strip().lower()
    if any(x == t or x in t for x in LANG_BI):
        return "bilingual"
    if any(x == t or x in t for x in LANG_ZH):
        return "zh"
    if any(x == t or x in t for x in LANG_EN):
        return "en"
    return t


def _parse_audience(rest):
    rest = (rest or "").strip().strip("“”\"'")
    bullets = []
    for sep in ("：", ":"):
        if sep in rest:
            head, tail = rest.split(sep, 1)
            if tail.strip():
                bullets = [x.strip(" -•·") for x in re.split(r"[;；\n]+", tail) if x.strip(" -•·")]
                rest = head.strip()
            break
    return rest.strip().strip("“”\"'"), bullets


def parse_rule(text):
    """返回 (op_dict, confidence, rule_name) 或 (None, 0, None)。"""
    t = norm(text)
    tl = t.lower()

    # retitle
    m = re.search(r"(?:把|将)?\s*第\s*(\d+)\s*(?:页|张|页幻灯片)\s*(?:的)?\s*(?:标题|题目)\s*(?:改成|改为|换成|写成|写为|设为|设置为|重命名为)?\s*[：:]?\s*(.+)$", t)
    if m:
        return build("retitle", page=int(m.group(1)), text=_clean_title(m.group(2))), 0.95, "retitle"
    m = re.search(r"\b(?:retitle|set_title|change\s+title|set\s+title)\b(?:[\s:]+(?:of|for))?[\s:]*(?:slide|page)?\s*(\d+)\s*(?:to|as|into|:)?\s*(.+)$", t, re.I)
    if m:
        return build("retitle", page=int(m.group(1)), text=_clean_title(m.group(2))), 0.94, "retitle"

    # compress
    m = re.search(r"(?:把|将)?\s*第\s*(\d+)\s*(?:页|张|页幻灯片)?\s*(?:压缩|精简|缩短)(?:到|为|成)?\s*(\d+)?\s*(?:个)?字?(?:.{0,8}?(?:最多|不超过|至多)\s*(\d+)\s*条)?", t)
    if m:
        params = {"page": int(m.group(1))}
        if m.group(2):
            params["max_chars"] = int(m.group(2))
        if m.group(3):
            params["max_bullets"] = int(m.group(3))
        return build("compress", **params), 0.9 if m.group(2) or m.group(3) else 0.72, "compress"
    m = re.search(r"\b(?:compress|shorten|short)\b[\s:]*(?:slide|page)?\s*(\d+)(?:.*?(?:to|max|under|within)?\s*(\d+)\s*(?:chars?|characters?))?(?:.*?(?:max|at most|<=|≤)\s*(\d+)\s*(?:bullets?|points?))?", t, re.I)
    if m:
        params = {"page": int(m.group(1))}
        if m.group(2):
            params["max_chars"] = int(m.group(2))
        if m.group(3):
            params["max_bullets"] = int(m.group(3))
        return build("compress", **params), 0.9 if m.group(2) or m.group(3) else 0.72, "compress"

    # expand / add bullet
    m = re.search(r"第\s*(\d+)\s*(?:页|张|页幻灯片)\s*(?:加|添加|补)(?:上)?\s*(?:一|1)\s*条(?:要点|内容)?\s*[：:]\s*(.+)", t)
    if m:
        return build("expand", page=int(m.group(1)), add_bullets=[m.group(2).strip()]), 0.9, "expand"
    m = re.search(r"\b(?:expand|add\s+(?:a\s+)?bullet(?:\s+to)?|append\s+(?:a\s+)?bullet(?:\s+to)?)\b[\s:]*(?:slide|page)?\s*(\d+)\s*(?:with|to|:|-|—)?\s*(.+)$", t, re.I)
    if m:
        return build("expand", page=int(m.group(1)), add_bullets=[m.group(2).strip()]), 0.88, "expand"

    # set notes
    m = re.search(r"第\s*(\d+)\s*(?:页|张|页幻灯片)\s*(?:的)?\s*(?:备注|讲稿|备注栏)\s*(?:写|加|改成|改为|设为)?\s*[：:]?\s*(.+)$", t)
    if m:
        return build("set_notes", page=int(m.group(1)), transition=m.group(2).strip()), 0.86, "set_notes"
    m = re.search(r"\b(?:set[\s_]?notes?|speaker\s*notes?|notes?)\b[\s:]*(?:for\s+)?(?:slide|page)?\s*(\d+)\s*(?:to|as|:)?\s*(.+)$", t, re.I)
    if m:
        return build("set_notes", page=int(m.group(1)), transition=m.group(2).strip()), 0.86, "set_notes"

    # move page（显式命名分组，避免复用分组导致源/目标混淆）
    m = re.search(r"(?:把|将)?\s*第\s*(?P<src>\d+)\s*(?:页|张|页幻灯片)\s*(?:移|移动|放|挪|调)?\s*到\s*第?\s*(?P<dst>\d+)\s*页", t)
    if not m:
        m = re.search(r"\bmove\s+(?:slide|page)?\s*(?P<src>\d+)\s+to\s+(?:slide|page)?\s*(?P<dst>\d+)\b", t, re.I)
    if m:
        src, dst = int(m.group("src")), int(m.group("dst"))
        return build("move_page", page=src, **{"from": src, "to": dst}), 0.92, "move_page"

    # swap pages
    m = re.search(r"(?:交换|互换)\s*第?\s*(\d+)\s*(?:页|张|页幻灯片)?\s*(?:和|与|跟)\s*第?\s*(\d+)\s*(?:页|张|页幻灯片)?", t)
    if not m:
        m = re.search(r"\bswap\s+(?:slides?|pages?)\s+(\d+)\s*(?:and|with|,)\s*(?:slide|page)?\s*(\d+)\b", t, re.I)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        return build("swap_pages", page=a, pages=[a, b]), 0.93, "swap_pages"

    # reorder
    m = re.search(r"(?:按|按照)\s*([\d,，、\s]+)\s*(?:排序|重排|顺序)", t)
    if m:
        order = [int(x) for x in re.findall(r"\d+", m.group(1))]
        return build("reorder", page=None, order=order), 0.9, "reorder"
    m = re.search(r"\breorder\s+(?:slides?|pages?)?\s*(?:as|to|:)?\s*([\d,，、\s]+)", t, re.I)
    if m:
        order = [int(x) for x in re.findall(r"\d+", m.group(1))]
        return build("reorder", page=None, order=order), 0.9, "reorder"

    # delete page
    m = re.search(r"(?:删除|删掉|去掉)\s*第\s*(\d+)\s*(?:页|张|页幻灯片)", t)
    if not m:
        m = re.search(r"\b(?:delete|remove)\s+(?:slide|page)\s+(\d+)\b", t, re.I)
    if m:
        return build("delete_page", page=int(m.group(1))), 0.93, "delete_page"

    # insert chart
    m = re.search(r"第\s*(\d+)\s*(?:页|张|页幻灯片)\s*(?:插入|加|添加)\s*(?:一个|一张)?\s*(图表|柱状图|折线图|饼图|条形图)(?:.{0,10}?(?:锚点|anchor|图号|figure)\s*([a-zA-Z]+:\d+))?", t)
    if not m:
        m = re.search(r"\binsert\s+(?:a\s+)?(chart|bar\s*chart|line\s*chart|pie\s*chart|column\s*chart)\s+(?:on|into|to)?\s*(?:slide|page)?\s*(\d+)(?:.*?(?:anchor|fig(?:ure)?)\s*([a-zA-Z]+:\d+))?", t, re.I)
        if m:
            return build("insert_chart", page=int(m.group(2)), anchor=(m.group(3) or ""), unit=""), (0.85 if m.group(3) else 0.72), "insert_chart"
    if m:
        return build("insert_chart", page=int(m.group(1)), anchor=m.group(3) or "", unit=""), (0.85 if m.group(3) else 0.72), "insert_chart"

    # change language
    m = re.search(r"第\s*(\d+)\s*(?:页|张|页幻灯片)\s*(?:切换|改|换)成?\s*(英文|英语|中文|汉语|双语|中英)", t)
    if not m:
        m = re.search(r"(?:translate|change\s+language\s+of)?\s*(?:this\s+)?(?:slide|page)?\s*(\d+)\s*(?:to|into)\s*(English|Chinese|中文|英文|英语|bilingual|双语)", t, re.I)
    if m:
        tok = m.group(2)
        return build("change_language", page=int(m.group(1)), lang=_lang_of(tok)), 0.9, "change_language"

    # set audience（page 可省略，作用于备注/整稿）
    m = re.search(r"(?:把|将)?(?:第\s*(\d+)\s*(?:页|张|页幻灯片)\s*)?(?:改为面向|改成面向|面向)\s*(.+)$", t)
    if m:
        aud, bullets = _parse_audience(m.group(2))
        if aud:
            params = {"page": int(m.group(1)) if m.group(1) else None, "audience": aud}
            if bullets:
                params["bullets"] = bullets
            return build("set_audience", **params), 0.88, "set_audience"
    m = re.search(r"\b(?:change|set)\s+audience(?:\s+(?:of|for)\s+(?:slide|page)?\s*(\d+))?\s+to\s+(.+)$", t, re.I)
    if m:
        aud, bullets = _parse_audience(m.group(2))
        if aud:
            params = {"page": int(m.group(1)) if m.group(1) else None, "audience": aud}
            if bullets:
                params["bullets"] = bullets
            return build("set_audience", **params), 0.88, "set_audience"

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
    if page is None and op["op"] not in ("reorder", "set_audience"):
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
