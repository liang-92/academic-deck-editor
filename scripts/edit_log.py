"""编辑逐条留痕与版面对比。

从 history.json 的每一版 ops 反查前后快照，生成：
- edit_log：指令、页、元素、改前、改后、是否真的变了；
- layout_diff：几何/字号/新增删除形状，列出发生位移的元素；
- format_fidelity：非目标页零位移、字号/行距未被重排改动。

用法：
    python scripts/edit_log.py --work work
输出：
    work/edit_log.json、work/edit_log.md、work/layout_diff.json
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import write_json

TITLE_NAMES = {"Title 1", "T_title", "Title"}
BODY_NAMES = {"Content Placeholder 2", "T_body", "T_body_fallback"}


def _read(path):
    return common.read_json(path) if Path(path).exists() else {}


def _shape_map(page):
    return {s.get("name"): s for s in page.get("shapes", []) if s.get("name")}


def _pick(shapes, names):
    for name in names:
        if name in shapes:
            return name, shapes[name]
    # 占位符名字可能带编号，按前缀兜底
    for name, shape in shapes.items():
        if any(name.startswith(n) for n in names):
            return name, shape
    return None, {}


def _brief(shape):
    if not shape:
        return None
    return {
        "text": shape.get("text", []),
        "font_sizes": shape.get("font_sizes", []),
        "geometry": [shape.get("left"), shape.get("top"), shape.get("width"), shape.get("height")],
    }


def _geometry(shape):
    if not shape:
        return None
    return [shape.get("left"), shape.get("top"), shape.get("width"), shape.get("height")]


def _changed(before, after):
    return json.dumps(before, ensure_ascii=False, sort_keys=True) != json.dumps(after, ensure_ascii=False, sort_keys=True)


def _paragraph_formats(pptx_path):
    try:
        from pptx import Presentation
    except Exception:
        return {}
    if not Path(pptx_path).exists():
        return {}
    out = {}
    prs = Presentation(str(pptx_path))
    for pi, slide in enumerate(prs.slides, start=1):
        for sh in slide.shapes:
            if not getattr(sh, "has_text_frame", False):
                continue
            for gi, para in enumerate(sh.text_frame.paragraphs):
                key = "%d|%s|%d" % (pi, sh.name, gi)
                out[key] = {
                    "line_spacing": para.line_spacing,
                    "space_before": para.space_before.pt if para.space_before is not None else None,
                    "space_after": para.space_after.pt if para.space_after is not None else None,
                    "font_sizes": sorted({round(r.font.size.pt, 2) for r in para.runs if r.font.size is not None}),
                }
    return out


def _layout_diff(work, versions):
    if len(versions) < 2:
        return {"available": False, "moves": [], "non_target_moves": [], "font_size_changes": [], "line_spacing_changes": [], "pass": True, "note": "NO_EDIT_VERSIONS"}
    last = versions[-1]
    prev = versions[-2]
    a = _read(work / prev.get("snapshot", ""))
    b = _read(work / last.get("snapshot", ""))
    pa = {p["index"]: p for p in a.get("pages", [])}
    pb = {p["index"]: p for p in b.get("pages", [])}
    moves, added_removed, font_changes = [], [], []
    for idx in sorted(set(pa) | set(pb)):
        sa = _shape_map(pa.get(idx, {}))
        sb = _shape_map(pb.get(idx, {}))
        for name in sorted(set(sa) | set(sb)):
            if name not in sa:
                added_removed.append({"page": idx, "shape": name, "change": "added"})
                continue
            if name not in sb:
                added_removed.append({"page": idx, "shape": name, "change": "removed"})
                continue
            ga, gb = _geometry(sa[name]), _geometry(sb[name])
            if ga != gb:
                moves.append({"page": idx, "shape": name, "before": ga, "after": gb,
                              "delta": [round((gb[i] or 0) - (ga[i] or 0), 2) for i in range(4)]})
            fa, fb = sa[name].get("font_sizes", []), sb[name].get("font_sizes", [])
            if fa != fb:
                font_changes.append({"page": idx, "shape": name, "before": fa, "after": fb})
    target_pages = sorted({p for op in (last.get("ops") or []) for p in [op.get("page")] if p})
    non_target_moves = [m for m in moves if m["page"] not in target_pages]
    fmt_a = _paragraph_formats(work / "snapshots" / ("deck_v%d.pptx" % prev.get("version", 0)))
    fmt_b = _paragraph_formats(work / "snapshots" / ("deck_v%d.pptx" % last.get("version", 0)))
    spacing_changes = []
    # 只比较前后都存在且同属目标页段落的行距；新增/删除段落属于内容压缩，
    # 不算行距被改动（旧实现把消失段落的 None 误报成 line_spacing_changes）。
    for key in sorted(set(fmt_a) & set(fmt_b)):
        va, vb = fmt_a.get(key), fmt_b.get(key)
        if (va or {}).get("line_spacing") != (vb or {}).get("line_spacing"):
            spacing_changes.append({"key": key, "before": (va or {}).get("line_spacing"), "after": (vb or {}).get("line_spacing")})
    return {
        "available": True,
        "from": prev.get("version"),
        "to": last.get("version"),
        "target_pages": target_pages,
        "moves": moves,
        "non_target_moves": non_target_moves,
        "added_removed": added_removed,
        "font_size_changes": font_changes,
        "line_spacing_changes": spacing_changes,
        "pass": bool(not non_target_moves and not spacing_changes and all(c["page"] in target_pages for c in font_changes)),
    }


def build(work):
    work = Path(work)
    history = _read(work / "history.json")
    versions = history.get("versions", [])
    edit_rows = []
    for i, v in enumerate(versions):
        ops = v.get("ops") or []
        if not ops:
            continue
        prev = next((x for x in versions if x.get("version") == v.get("version") - 1), None)
        if not prev:
            continue
        a = _read(work / prev.get("snapshot", ""))
        b = _read(work / v.get("snapshot", ""))
        pa = {p["index"]: p for p in a.get("pages", [])}
        pb = {p["index"]: p for p in b.get("pages", [])}
        for op in ops:
            page = int(op.get("page") or 0)
            element = op.get("element") or ""
            before, after, status = None, None, "no_change"
            shape_name = None
            changed_shapes = []
            if element == "备注" or op.get("op") == "set_notes":
                before = (pa.get(page) or {}).get("notes")
                after = (pb.get(page) or {}).get("notes")
                shape_name = "Notes Slide"
                changed_shapes = ["Notes Slide"]
            else:
                names = TITLE_NAMES if element in ("标题", "Title") else BODY_NAMES
                sa = _shape_map(pa.get(page, {}))
                sb = _shape_map(pb.get(page, {}))
                na, sha = _pick(sa, names)
                nb, shb = _pick(sb, names)
                shape_name = nb or na
                before = _brief(sha)
                after = _brief(shb)
                for name in sorted(set(sa) | set(sb)):
                    if name not in sa or name not in sb:
                        changed_shapes.append(name)
                    elif _brief(sa[name]) != _brief(sb[name]):
                        changed_shapes.append(name)
                if before is None and after is not None:
                    status = "shape_created"
                elif before is not None and after is None:
                    status = "shape_removed"
                if na != nb and na and nb:
                    status = "shape_renamed"
            if _changed(before, after) and status == "no_change":
                status = "changed"
            edit_rows.append({
                "version": v.get("version"),
                "op": op.get("op"),
                "page": page,
                "shape": shape_name,
                "changed_shapes": changed_shapes,
                "element": element,
                "instruction": op.get("instruction"),
                "before": before,
                "after": after,
                "changed": status in ("changed", "shape_created", "shape_removed", "shape_renamed"),
                "status": status,
            })
    layout = _layout_diff(work, versions)
    summary = {
        "versions": len(versions),
        "edit_rows": len(edit_rows),
        "changed_rows": len([r for r in edit_rows if r["changed"]]),
        "rows_with_instruction": len([r for r in edit_rows if r["instruction"]]),
        "layout_moves": len(layout.get("moves", [])),
        "non_target_moves": len(layout.get("non_target_moves", [])),
        "font_size_changes": len(layout.get("font_size_changes", [])),
        "line_spacing_changes": len(layout.get("line_spacing_changes", [])),
        "no_edits": not bool(edit_rows),
        "pass": bool(versions and (layout.get("pass") if edit_rows else True)),
    }
    report = {"summary": summary, "edits": edit_rows, "layout": layout}
    write_json(work / "edit_log.json", report)
    write_json(work / "layout_diff.json", layout)
    lines = ["# 编辑留痕", "", "| 版本 | 指令 | 页 | 形状 | 元素 | 改前 | 改后 | 状态 |", "| --- | --- | --- | --- | --- | --- | --- | --- |"]
    for r in edit_rows:
        lines.append("| v%s | %s | %s | %s | %s | %s | %s | %s |" % (
            r["version"], (r["instruction"] or "").replace("|", "\\|"), r["page"], ",".join(r.get("changed_shapes") or [r.get("shape") or "—"]), r["element"],
            json.dumps(r["before"], ensure_ascii=False)[:90].replace("|", "\\|"),
            json.dumps(r["after"], ensure_ascii=False)[:90].replace("|", "\\|"), r["status"]))
    lines += ["", "版面对比：位移 %d，非目标页位移 %d，字号变化 %d，行距变化 %d，pass=%s" % (
        summary["layout_moves"], summary["non_target_moves"], summary["font_size_changes"], summary["line_spacing_changes"], summary["pass"])]
    (work / "edit_log.md").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", required=True)
    args = ap.parse_args()
    report = build(Path(args.work).resolve())
    print(json.dumps(report["summary"], ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())