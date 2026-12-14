"""生成一份“非 bad_deck”的原生 4 页 deck，用于导入回归。

它不是为导入器量身构造的 8 页错版式：
- 用 python-pptx 默认模板，保留母版与版式继承；
- 标题/正文尽量用占位符，而不是全部新建文本框；
- 含一段项目符号、一张图片、一张合并单元格表格；
- 每页写备注，导入后必须逐字不变。
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "selftest" / "_fixtures" / "starting_deck"
IMAGE = ROOT / "selftest" / "_run" / "point_a" / "assets" / "fig_1_p1.png"


def ensure_image():
    """没有抽取图时生成一张占位图，保证夹具可复现。"""
    if IMAGE.exists():
        return
    IMAGE.parent.mkdir(parents=True, exist_ok=True)
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (640, 360), (244, 246, 249))
    draw = ImageDraw.Draw(img)
    draw.rectangle((24, 24, 616, 336), outline=(31, 56, 100), width=2)
    for i, h in enumerate((80, 140, 210, 170, 250)):
        x = 70 + i * 100
        draw.rectangle((x, 300 - h, x + 56, 300), fill=(31, 56, 100))
    draw.text((40, 40), "Native deck fixture figure", fill=(31, 56, 100))
    img.save(str(IMAGE))


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    ensure_image()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "原生模板导入回归"
    s1.placeholders[1].text = "母版继承 / 占位符 / 图片 / 表格 / 备注"
    set_notes(s1, "第一页备注：封面原话，导入后不得改动。")

    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "一、占位符与项目符号"
    body = s2.placeholders[1].text_frame
    body.text = "默认模板的正文占位符"
    for line in (
        "母版与版式继承不应被改写",
        "项目符号保留，文字逐字不变",
        "备注是独立内容，不属于版式",
    ):
        p = body.add_paragraph()
        p.text = line
        p.level = 0
        p.font.size = Pt(20)
    set_notes(s2, "第二页备注：项目符号是原生占位符，不是后建的文本框。")

    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "二、合并单元格表格"
    rows, cols = 4, 3
    table = s3.shapes.add_table(rows, cols, Inches(0.9), Inches(2.1), Inches(11.4), Inches(3.2)).table
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(0, 0).text = "样品"
    table.cell(0, 2).text = "降解率"
    data = [
        ("TB-400", "98.6%"),
        ("纯 TiO2", "67.4%"),
        ("空白", "3.1%"),
    ]
    for r, (name, value) in enumerate(data, start=1):
        table.cell(r, 0).merge(table.cell(r, 1))
        table.cell(r, 0).text = name
        table.cell(r, 2).text = value
    set_notes(s3, "第三页备注：表格含合并单元格，导入只改几何不改单元格文字。")

    s4 = prs.slides.add_slide(prs.slide_layouts[5])
    s4.shapes.title.text = "三、图片与说明"
    if IMAGE.exists():
        s4.shapes.add_picture(str(IMAGE), Inches(1.0), Inches(1.8), width=Inches(6.2))
    box = s4.shapes.add_textbox(Inches(7.6), Inches(2.0), Inches(4.6), Inches(2.4))
    box.text_frame.text = "图 1 原生 deck 中的图片，导入后不得丢失。"
    set_notes(s4, "第四页备注：图片是独立对象，不应被重新生成或替换。")

    out = OUT / "native_deck_4p.pptx"
    prs.save(str(out))
    meta = {
        "path": str(out),
        "pages": len(prs.slides),
        "layouts": [s.slide_layout.name for s in prs.slides],
        "notes": [s.notes_slide.notes_text_frame.text for s in prs.slides],
        "has_picture": any("PICTURE" in str(sh.shape_type) for sh in s4.shapes),
        "has_table": any("TABLE" in str(sh.shape_type) for sh in s3.shapes),
        "merged_cells": True,
    }
    (OUT / "native_deck_4p.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(meta, ensure_ascii=False))


if __name__ == "__main__":
    sys.exit(main())