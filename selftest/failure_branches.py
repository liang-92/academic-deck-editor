"""三类失败分支实测：找不到目标形状、字体缺失、占位符为空。

只在临时副本上操作，不改主用例。输出 selftest/_run/failure_branches/failure_branches.json。
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import common
import edit_page
import starting_deck
from common import write_json


def _copy_work(src, dst):
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)
    return dst


def _remove_title(deck):
    from pptx import Presentation
    prs = Presentation(str(deck))
    slide = list(prs.slides)[1]
    for sh in list(slide.shapes):
        if sh.name in ("Title 1", "T_title") or sh.is_placeholder and sh.placeholder_format.type in (1, 3):
            sh._element.getparent().remove(sh._element)
    prs.save(str(deck))


def _clear_body(deck):
    from pptx import Presentation
    prs = Presentation(str(deck))
    slide = list(prs.slides)[1]
    for sh in list(slide.shapes):
        if sh.name == "T_body_fallback":
            sh._element.getparent().remove(sh._element)
    for sh in slide.shapes:
        if sh.name in ("Content Placeholder 2", "T_body", "T_body_source") or (sh.is_placeholder and sh.placeholder_format.type == 2):
            sh.text_frame.clear()
            prs.save(str(deck))
            return
    raise RuntimeError("BODY_NOT_FOUND")


def _replace_theme_font(src, dst, font_name):
    """把 theme1.xml 的 minorFont latin 改成不存在字体，保留包内其它字节。"""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                text = data.decode("utf-8")
                text = re.sub(r'(<a:minorFont>.*?<a:latin typeface=")[^"]*(")', r"\g<1>%s\g<2>" % font_name, text, count=1, flags=re.S)
                data = text.encode("utf-8")
            zout.writestr(item, data)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", required=True)
    ap.add_argument("--out", default="selftest/_run/failure_branches")
    args = ap.parse_args()
    work = Path(args.work).resolve()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    result = []

    # 1) 找不到目标形状：删掉第 2 页标题后 retitle
    w = _copy_work(work, out / "title_missing")
    deck = w / "deck.pptx"
    _remove_title(deck)
    ops = w / "ops_title_missing.json"
    write_json(ops, [{"op": "retitle", "page": 2, "text": "失败分支测试"}])
    payload = edit_page.apply_ops(w, common.read_json(ops), pptx_path=deck)
    rejected = payload.get("rejected") or []
    result.append({
        "case": "TITLE_SHAPE_MISSING",
        "command": "edit_page.py --ops ops_title_missing.json",
        "rejected": rejected,
        "degraded": "拒绝改写并保留原页，不新建标题占位符",
        "pass": bool(rejected and rejected[0].get("reason") == "TITLE_SHAPE_MISSING"),
    })

    # 2) 占位符为空：清空第 2 页正文后 compress
    w = _copy_work(work, out / "body_empty")
    deck = w / "deck.pptx"
    _clear_body(deck)
    ops = w / "ops_body_empty.json"
    write_json(ops, [{"op": "compress", "page": 2, "max_chars": 40, "max_bullets": 3}])
    payload = edit_page.apply_ops(w, common.read_json(ops), pptx_path=deck)
    applied = payload.get("applied") or []
    rejected = payload.get("rejected") or []
    result.append({
        "case": "BODY_PLACEHOLDER_EMPTY",
        "command": "edit_page.py --ops ops_body_empty.json",
        "applied": applied,
        "rejected": rejected,
        "degraded": "空占位符保留，另插 T_body_fallback 文本框写入压缩结果",
        "pass": bool(not rejected and applied and applied[0].get("fallback") == "TEXTBOX_INSERTED"),
    })

    # 3) 字体缺失：主题 minorFont 改成不存在字体，走导入分支
    w = _copy_work(work, out / "font_missing")
    deck = w / "deck.pptx"
    missing = w / "deck_missing_font.pptx"
    _replace_theme_font(deck, missing, "NoSuchFont-CJK")
    case = {
        "case_id": "font_missing_branch",
        "task": "academic_deck_editor",
        "starting_deck": str(missing),
        "_case_dir": str(w),
        "deck": {"max_pages": 6, "lang": "zh", "audience": "group_meeting", "ratio": "16:9"},
    }
    report = starting_deck.build(case, w, w / "deck_font_fallback.pptx")
    typo = report.get("typography") or {}
    result.append({
        "case": "FONT_NOT_INSTALLED",
        "command": "starting_deck.py --case font_missing_branch.json",
        "requested": typo.get("requested"),
        "chosen": typo.get("chosen"),
        "available": typo.get("available"),
        "fallback_reason": typo.get("fallback_reason"),
        "degraded": "切换到已安装的 CJK 字体并记录 fallback_reason",
        "pass": bool(typo.get("available") is False and typo.get("chosen") and typo.get("fallback_reason")),
    })

    out_json = out / "failure_branches.json"
    write_json(out_json, result)
    print(json.dumps({"out": str(out_json), "cases": len(result), "pass": all(r["pass"] for r in result)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())