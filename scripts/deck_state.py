"""版本快照与历史：结构化状态、history.json、母版只读校验。

用法：
    python scripts/deck_state.py record --pptx work/deck.pptx --work work --label "v1 骨架"
    python scripts/deck_state.py list --work work
    python scripts/deck_state.py show --work work --version 2
    python scripts/deck_state.py verify --pptx work/deck.pptx --work work
返回：
    record 输出 {version, snapshot, pages, sha256}
说明：
    快照只记录页级文本、几何、图片哈希、备注与母版哈希，不复制二进制；
    每次编辑前拿母版哈希做基线，编辑后必须一致，否则判定“改坏母版”。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import sha256_json, write_json

from pptx import Presentation

EMU = 12700


def master_digest(prs):
    """只比较 slides 实际引用的 slideLayout/slideMaster/theme1 关系闭包。

    notes 写入会自动新增 notesSlide/notesMaster/theme2，它们不属于幻灯片母版闭包，
    不能因此报 MASTER_MODIFIED；本函数从 slide 的关系出发按白名单 reltype 遍历。
    """
    parts = {}
    queue = [slide.part for slide in prs.slides]
    seen = set()
    while queue:
        part = queue.pop(0)
        pname = str(part.partname)
        if pname in seen:
            continue
        seen.add(pname)
        rels = getattr(part, "rels", None)
        if rels is None:
            continue
        for rel in list(rels.values()):
            if getattr(rel, "is_external", False):
                continue
            reltype = str(getattr(rel, "reltype", "")).rsplit("/", 1)[-1]
            if reltype not in ("slideLayout", "slideMaster", "theme"):
                continue
            try:
                child = rel.target_part
            except Exception:
                continue
            cname = str(child.partname)
            parts[cname] = hashlib.sha256(child.blob).hexdigest()[:16]
            queue.append(child)
    return hashlib.sha256(("|".join("%s:%s" % (k, parts[k]) for k in sorted(parts))).encode("utf-8")).hexdigest()


def master_parts(prs):
    """返回母版关系闭包部件名列表，供审计记录。"""
    names = []
    queue = [slide.part for slide in prs.slides]
    seen = set()
    while queue:
        part = queue.pop(0)
        pname = str(part.partname)
        if pname in seen:
            continue
        seen.add(pname)
        for rel in list(getattr(part, "rels", {}).values()):
            if getattr(rel, "is_external", False):
                continue
            reltype = str(getattr(rel, "reltype", "")).rsplit("/", 1)[-1]
            if reltype not in ("slideLayout", "slideMaster", "theme"):
                continue
            try:
                child = rel.target_part
            except Exception:
                continue
            names.append(str(child.partname))
            queue.append(child)
    return sorted(set(names))


def _color_str(color_obj):
    try:
        if color_obj is None:
            return None
        ctype = getattr(color_obj, "type", None)
        if ctype is None:
            return None
        try:
            return str(color_obj.rgb)
        except Exception:
            return str(ctype)
    except Exception:
        return None


def _shape_style(sh):
    """样式指纹：字体、字号、粗斜体、颜色、边框、对齐、间距、上下标。"""
    style = {
        "font_names": [], "font_sizes": [], "bold": [], "italic": [],
        "colors": [], "alignments": [], "space_after_pt": [], "line_spacing": [],
        "script_baselines": [], "border_color": None, "border_width_pt": None,
        "fill_color": None,
    }
    if getattr(sh, "has_text_frame", False):
        for p in sh.text_frame.paragraphs:
            style["alignments"].append(str(p.alignment))
            if p.space_after is not None:
                style["space_after_pt"].append(round(p.space_after.pt, 1))
            if isinstance(p.line_spacing, float):
                style["line_spacing"].append(round(p.line_spacing, 3))
            for r in p.runs:
                if r.font.name:
                    style["font_names"].append(r.font.name)
                if r.font.size is not None:
                    style["font_sizes"].append(round(r.font.size.pt, 1))
                style["bold"].append(bool(r.font.bold))
                style["italic"].append(bool(r.font.italic))
                c = _color_str(getattr(r.font, "color", None))
                if c:
                    style["colors"].append(c)
                rpr = r._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
                if rpr is not None and rpr.get("baseline") not in (None, "", "0"):
                    style["script_baselines"].append(str(rpr.get("baseline")))
    try:
        if sh.line is not None and sh.line.width is not None:
            style["border_width_pt"] = round(sh.line.width.pt, 2)
        style["border_color"] = _color_str(getattr(sh.line, "color", None)) if sh.line is not None else None
    except Exception:
        pass
    try:
        if getattr(sh, "fill", None) is not None:
            style["fill_color"] = _color_str(sh.fill.fore_color)
    except Exception:
        pass
    for key in ("font_names", "font_sizes", "colors", "alignments", "space_after_pt", "line_spacing", "script_baselines"):
        style[key] = sorted(set(style[key]))
    return style


def snapshot_deck(path):
    prs = Presentation(str(path))
    pages = []
    for idx, slide in enumerate(prs.slides, start=1):
        shapes = []
        for sh in slide.shapes:
            entry = {
                "name": sh.name,
                "type": str(sh.shape_type),
                "left": round(sh.left / EMU, 1),
                "top": round(sh.top / EMU, 1),
                "width": round(sh.width / EMU, 1),
                "height": round(sh.height / EMU, 1),
            }
            if sh.has_text_frame:
                entry["text"] = [p.text for p in sh.text_frame.paragraphs]
                entry["font_sizes"] = sorted(
                    {round(r.font.size.pt, 1) for p in sh.text_frame.paragraphs for r in p.runs if r.font.size}
                )
            entry["style"] = _shape_style(sh)
            entry["style_fingerprint"] = sha256_json(entry["style"])
            xml_bytes = str(sh._element.xml).encode("utf-8")
            xml_sha256 = hashlib.sha256(xml_bytes).hexdigest()
            entry["xml_sha256"] = xml_sha256
            if "PICTURE" in str(sh.shape_type):
                entry["image_sha256"] = hashlib.sha256(sh.image.blob).hexdigest()
            entry["shape_sha256"] = sha256_json(
                {"xml_sha256": xml_sha256, "image_sha256": entry.get("image_sha256")}
            )
            if getattr(sh, "has_table", False):
                entry["table"] = {
                    "rows": len(sh.table.rows),
                    "cols": len(sh.table.columns),
                    "cells": [[c.text for c in row.cells] for row in sh.table.rows],
                }
            shapes.append(entry)
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        page_entry = {"index": idx, "layout": slide.slide_layout.name, "shapes": shapes, "notes": notes}
        page_entry["style_sha256"] = sha256_json({s["name"]: s.get("style_fingerprint") for s in shapes})
        page_entry["page_sha256"] = sha256_json({"shapes": shapes, "notes": notes, "layout": page_entry["layout"]})
        pages.append(page_entry)
    return {
        "slide_size": [round(prs.slide_width / EMU, 1), round(prs.slide_height / EMU, 1)],
        "page_count": len(pages),
        "pages": pages,
        "master_sha256": master_digest(prs),
        "master_parts": master_parts(prs),
        "sha256": sha256_json(pages),
    }


def load_history(work):
    path = Path(work) / "history.json"
    if path.exists():
        return common.read_json(path)
    return {"versions": [], "baseline_master_sha256": None}


def record(work, pptx, label, meta=None):
    work = Path(work)
    snap_dir = work / "snapshots"
    snap_dir.mkdir(parents=True, exist_ok=True)
    snap = snapshot_deck(pptx)
    history = load_history(work)
    version = len(history["versions"]) + 1
    if history.get("baseline_master_sha256") is None:
        history["baseline_master_sha256"] = snap["master_sha256"]
    entry = {
        "version": version,
        "label": label,
        "page_count": snap["page_count"],
        "sha256": snap["sha256"],
        "master_sha256": snap["master_sha256"],
        "pptx_sha256": common.sha256_file(pptx),
        "snapshot": "snapshots/state_v%d.json" % version,
        "master_unchanged": snap["master_sha256"] == history["baseline_master_sha256"],
    }
    previous = history["versions"][-1] if history.get("versions") else None
    entry["parent"] = previous.get("version") if previous else 0
    entry["parent_sha256"] = previous.get("sha256") if previous else None
    if meta:
        entry["ops"] = meta.get("ops", [])
        entry["target_pages"] = meta.get("target_pages", [])
    write_json(work / entry["snapshot"], snap)
    backup = snap_dir / ("deck_v%d.pptx" % version)
    shutil.copyfile(pptx, backup)
    entry["pptx_backup"] = "snapshots/deck_v%d.pptx" % version
    history["versions"].append(entry)
    write_json(work / "history.json", history)
    write_json(work / "deck_snapshot.json", snap)
    return entry


def verify(pptx, work):
    history = load_history(work)
    snap = snapshot_deck(pptx)
    baseline = history.get("baseline_master_sha256")
    modified = bool(baseline is not None and snap["master_sha256"] != baseline)
    failure = {"code": "MASTER_MODIFIED", "detail": "当前 deck 的母版闭包哈希与基线不一致"} if modified else None
    return {
        "ok": not modified,
        "master_modified": modified,
        "failure_code": failure["code"] if failure else None,
        "failure": failure,
        "master_sha256": snap["master_sha256"],
        "baseline": baseline,
        "page_count": snap["page_count"],
        "master_parts": snap.get("master_parts", []),
    }


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("record")
    r.add_argument("--pptx", required=True)
    r.add_argument("--work", default="work")
    r.add_argument("--label", default="")
    l = sub.add_parser("list")
    l.add_argument("--work", default="work")
    s = sub.add_parser("show")
    s.add_argument("--work", default="work")
    s.add_argument("--version", type=int, required=True)
    v = sub.add_parser("verify")
    v.add_argument("--pptx", required=True)
    v.add_argument("--work", default="work")
    args = ap.parse_args()

    work = Path(args.work).resolve()
    if args.cmd == "record":
        entry = record(work, args.pptx, args.label)
        print(json.dumps(entry, ensure_ascii=False))
        return 0
    if args.cmd == "list":
        history = load_history(work)
        print(json.dumps({"versions": history["versions"], "baseline": history.get("baseline_master_sha256")}, ensure_ascii=False))
        return 0
    if args.cmd == "show":
        path = work / ("snapshots/state_v%d.json" % args.version)
        if not path.exists():
            common.die("版本不存在：%s" % path, 2)
        snap = common.read_json(path)
        print(json.dumps({"version": args.version, "page_count": snap["page_count"], "sha256": snap["sha256"]}, ensure_ascii=False))
        return 0
    report = verify(args.pptx, work)
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())