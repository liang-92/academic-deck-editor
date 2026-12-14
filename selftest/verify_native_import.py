"""对比原生 deck 导入前后的内容、备注、母版与表格，输出可核验 JSON。"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "selftest" / "_fixtures" / "starting_deck" / "native_deck_4p.pptx"
DST = ROOT / "selftest" / "_run" / "native_b" / "deck.pptx"
OUT = ROOT / "selftest" / "_run" / "native_b" / "native_verify.json"


def notes(prs):
    return [s.notes_slide.notes_text_frame.text if s.has_notes_slide else "" for s in prs.slides]


def texts(prs):
    rows = []
    for s in prs.slides:
        page = []
        for sh in s.shapes:
            if sh.has_text_frame:
                page.extend(p.text for p in sh.text_frame.paragraphs)
            if getattr(sh, "has_table", False):
                for row in sh.table.rows:
                    page.extend(c.text for c in row.cells)
        rows.append(page)
    return rows


def shape_kinds(prs):
    rows = []
    for s in prs.slides:
        rows.append(sorted(str(sh.shape_type) for sh in s.shapes))
    return rows


def part_hash(part):
    return hashlib.sha256(part.blob).hexdigest()


def master_hashes(prs):
    return {
        "master": [part_hash(m.part) for m in prs.slide_masters],
        "layouts": [part_hash(l.part) for m in prs.slide_masters for l in m.slide_layouts],
        "theme": [part_hash(m.part.part_related_by(RT.THEME)) for m in prs.slide_masters],
    }


def main():
    a = Presentation(str(SRC))
    b = Presentation(str(DST))
    src_notes, dst_notes = notes(a), notes(b)
    src_text, dst_text = texts(a), texts(b)
    src_kinds, dst_kinds = shape_kinds(a), shape_kinds(b)
    src_master, dst_master = master_hashes(a), master_hashes(b)
    cells_ok = True
    merged_ok = True
    for sa, sb in zip(a.slides, b.slides):
        for sha in sa.shapes:
            if getattr(sha, "has_table", False):
                for sbh in sb.shapes:
                    if getattr(sbh, "has_table", False):
                        for ra, rb in zip(sha.table.rows, sbh.table.rows):
                            for ca, cb in zip(ra.cells, rb.cells):
                                if ca.text != cb.text:
                                    cells_ok = False
                        merged_ok = merged_ok and (len(sha.table.rows) == len(sbh.table.rows))
    result = {
        "src": str(SRC),
        "dst": str(DST),
        "pages_src": len(a.slides),
        "pages_dst": len(b.slides),
        "notes_equal": src_notes == dst_notes,
        "notes_src": src_notes,
        "notes_dst": dst_notes,
        "text_equal": src_text == dst_text,
        "text_chars_src": sum(len(x) for page in src_text for x in page),
        "text_chars_dst": sum(len(x) for page in dst_text for x in page),
        "shape_kinds_equal": src_kinds == dst_kinds,
        "shape_kinds": dst_kinds,
        "master_equal": src_master == dst_master,
        "layout_equal": src_master["layouts"] == dst_master["layouts"],
        "theme_equal": src_master["theme"] == dst_master["theme"],
        "table_cells_equal": cells_ok,
        "table_rows_equal": merged_ok,
        "picture_pages": [
            i + 1
            for i, s in enumerate(b.slides)
            if any(sh.shape_type == 13 for sh in s.shapes)
        ],
        "pass": all(
            [
                len(a.slides) == len(b.slides),
                src_notes == dst_notes,
                src_text == dst_text,
                src_kinds == dst_kinds,
                src_master == dst_master,
                cells_ok,
                merged_ok,
            ]
        ),
    }
    OUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
