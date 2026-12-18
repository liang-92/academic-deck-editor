"""图表插入：图注、编号、单位、引用四件套，缺一不插。

用法：
    python scripts/insert_chart.py --work work --page 4 --anchor fig:2 [--unit "%"] [--citation "见图2"] [--pptx work/deck.pptx]
返回：
    stdout 一行 JSON {ok, page, caption, checks}
失败：
    资产缺失、编号冲突、引用锚点不存在时返回码 4，不插入替代曲线（页面标“缺图”）。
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
from common import norm_space, write_json

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Emu, Pt

EMU = 12700

UNIT_RE = re.compile(
    r"(?:单位\s*[:：]\s*([^，,；;\s）)]+))"
    r"|(?:[（(]([^（）()]{1,14})[）)])"
    r"|([%‰℃]|(?<![A-Za-z])(?:nm|μm|um|mm|cm|mg|kg|min|ms|mL|mol|mmol|MPa|kPa|Pa|rpm|Hz|kHz|kW|kJ|mV|mA)(?:/[A-Za-z]+)?(?![A-Za-z]))"
)


UNIT_HINTS = [
    ("%", ("降解率", "去除率", "抑制率", "转化率", "产率", "回收率", "贡献率", "模块度", "效率", "占比")),
    ("m²/g", ("比表面积",)),
    ("nm", ("粒径", "波长", "吸收边")),
    ("eV", ("带隙", "禁带宽度")),
    ("℃", ("温度", "煅烧")),
    ("min", ("反应时间", "反应时长")),
    ("mg/L", ("浓度", "溶出量")),
]


def infer_unit(anchor, fig=None):
    """从显式 unit 之外的锚点标题/图注中推断单位；推断不到返回空串。

    不扫描整页 context，避免把实验方法里的 mL/min 等无关单位贴到示意图上。
    """
    texts = [anchor.get("title", ""), (fig or {}).get("caption", "")]
    for text in texts:
        if not text:
            continue
        m = UNIT_RE.search(text)
        if m:
            return next((g for g in m.groups() if g), "").strip()
    joined = " ".join(t for t in texts if t)
    for unit, keywords in UNIT_HINTS:
        if any(k in joined for k in keywords):
            return unit
    return ""


def pt(v):
    return Emu(int(round(v * EMU)))


def get_slide(prs, index):
    for i, slide in enumerate(prs.slides, start=1):
        if i == index:
            return slide
    raise IndexError("页号越界：%d" % index)


def caption_numbers(prs):
    nums = []
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.name == "T_caption" and sh.has_text_frame:
                m = re.match(r"^\s*(图|Figure|Fig\.?)\s*([0-9]+)", sh.text_frame.text)
                if m:
                    nums.append(m.group(2))
    return nums


def insert(work, page, anchor_id, unit="", citation="", pptx_path=None, record=True):
    work = Path(work)
    index = common.read_json(work / "paper_index.json")
    plan = common.read_json(work / "page_plan.json")
    pptx_path = Path(pptx_path) if pptx_path else work / "deck.pptx"
    anchor = index["anchors"].get(anchor_id)
    checks = {
        "anchor_exists": anchor is not None,
        "asset_exists": False,
        "number_unique": False,
        "unit_present": False,
        "citation_ok": False,
    }
    if anchor is None:
        return {"ok": False, "reason": "ANCHOR_MISSING", "page": page, "caption": "", "checks": checks}
    fig = next((f for f in index["figures"] if f.get("id") == anchor_id), None)
    number = re.sub(r"^[a-z]+:", "", anchor_id).replace("-", ".")
    asset = None
    if fig and fig.get("asset"):
        asset = work / fig["asset"]
    checks["asset_exists"] = bool(asset and asset.exists())
    if not checks["asset_exists"]:
        return {"ok": False, "reason": "ASSET_MISSING", "page": page, "caption": "", "checks": checks}
    unit_source = "explicit" if unit else "inferred"
    if not unit:
        unit = infer_unit(anchor, fig)
    checks["unit_present"] = bool(unit)
    if not checks["unit_present"]:
        return {"ok": False, "reason": "UNIT_MISSING", "page": page, "caption": "", "checks": checks}

    prs = Presentation(str(pptx_path))
    numbers = caption_numbers(prs)
    checks["number_unique"] = str(number) not in numbers
    if not checks["number_unique"]:
        return {"ok": False, "reason": "NUMBER_CONFLICT", "page": page, "caption": "", "checks": checks}

    citation = citation or ("见%s第%s页" % (anchor["title"], anchor.get("page")))
    checks["citation_ok"] = bool(citation) and str(anchor.get("page")) in citation
    if not checks["citation_ok"]:
        return {"ok": False, "reason": "CITATION_MISSING", "page": page, "caption": "", "checks": checks}

    slide = get_slide(prs, page)
    slide_w, slide_h = prs.slide_width / EMU, prs.slide_height / EMU
    margin, top = 46.0, 112.0
    text_w = (slide_w - 2 * margin) * 0.48 - 12
    body = None
    for sh in slide.shapes:
        if sh.name == "T_body" or sh.name.startswith("Content Placeholder"):
            body = sh
            break
    if body is None:
        for sh in slide.placeholders:
            try:
                if sh.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                    body = sh
                    break
            except ValueError:
                continue
    if body is not None:
        body.left = pt(margin)
        body.width = pt(text_w)
    area_left = margin + text_w + 22
    area_w = slide_w - margin - area_left
    area_h = slide_h - top - 110
    from PIL import Image

    with Image.open(asset) as img:
        ratio = img.size[0] / max(1, img.size[1])
    pw = area_w
    ph = pw / ratio
    if ph > area_h:
        ph, pw = area_h, area_h * ratio
    slide.shapes.add_picture(str(asset), pt(area_left + (area_w - pw) / 2), pt(top + (area_h - ph) / 2), pt(pw), pt(ph))

    fig_caption = next((f.get("caption", "") for f in index["figures"] if f["id"] == anchor_id), "")
    raw_title = fig_caption or anchor.get("title", "")
    title_part = re.sub(r"^\s*(图|Figure|Fig\.?|表|Table)\s*[0-9.\-]+\s*[：:.、]?\s*", "", raw_title).strip()
    unit_text = "，单位：%s" % unit if unit else ""
    caption = "图 %s %s%s（源：第 %s 页）" % (number, title_part[:60], unit_text, anchor.get("page"))
    checks["caption_present"] = bool(caption.strip())
    four = {
        "number": number,
        "unit": unit,
        "unit_source": unit_source,
        "citation": citation,
        "caption": caption,
        "number_unique": checks["number_unique"],
        "unit_present": checks["unit_present"],
        "citation_ok": checks["citation_ok"],
        "anchor_exists": checks["anchor_exists"],
    }
    box = slide.shapes.add_textbox(pt(area_left), pt(slide_h - 82), pt(area_w), pt(30))
    box.name = "T_caption"
    box.text_frame.word_wrap = True
    box.text_frame.text = norm_space(caption)[:180]
    for p in box.text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(9.5)
    prs.save(str(pptx_path))

    # 计划同步 + 记录版本
    for item in plan["pages"]:
        if item["index"] == page:
            item["figure"] = {"anchor_id": anchor_id, "asset": str(asset.relative_to(work)).replace("\\", "/"), "number": number, "kind": "fig", "caption": caption}
            if anchor_id not in item["anchor_ids"]:
                item["anchor_ids"].append(anchor_id)
    write_json(work / "page_plan.json", plan)
    if not record:
        return {"ok": True, "page": page, "caption": caption, "checks": checks, "four_checks": four, "anchor": anchor_id, "version": None}
    entry = deck_state.record(work, pptx_path, "插入%s" % anchor["title"])
    return {"ok": True, "page": page, "caption": caption, "checks": checks, "four_checks": four, "anchor": anchor_id, "version": entry["version"]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    ap.add_argument("--page", type=int, required=True)
    ap.add_argument("--anchor", required=True)
    ap.add_argument("--unit", default="")
    ap.add_argument("--citation", default="")
    ap.add_argument("--pptx", default=None)
    args = ap.parse_args()
    result = insert(Path(args.work).resolve(), args.page, args.anchor, args.unit, args.citation, args.pptx)
    print(json.dumps(result, ensure_ascii=False))
    return 0 if result.get("ok") else 4


if __name__ == "__main__":
    sys.exit(main())