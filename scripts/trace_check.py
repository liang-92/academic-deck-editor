"""编辑可回溯校验：每一版都必须能对上“一条指令 + 一页 + 一个元素”。

做法：
1. 读 history，取每版的 ops 记录与 target_pages；
2. 比对该版与上一版的结构快照，算出真实改动页；
3. 校验：真实改动页 == 记录的 target_pages；改动元素与指令类型相符（标题/正文/备注/图片）。

用法：
    python scripts/trace_check.py --work work
输出：
    work/trace_report.json
返回：
    stdout 一行 JSON {versions, ok, failures}
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import write_json

ELEMENT_BY_OP = {
    "retitle": {"Title", "T_title", "Title 1"},
    "compress": {"Content Placeholder", "T_body", "T_body_fallback"},
    "expand": {"Content Placeholder", "T_body", "T_body_fallback"},
    "insert_chart": {"Picture", "T_caption"},
    "set_notes": set(),
    "change_language": {"Title", "T_title", "Title 1"},
}


def element_ok(op, changed):
    kind = op.get("op")
    wanted = ELEMENT_BY_OP.get(kind)
    if wanted is None:
        return True
    if kind == "set_notes":
        return True
    return any(any(w in name for w in wanted) for name in changed)


def changed_shapes(pa, pb):
    """返回真正发生变化的元素名（按名字比对形状内容哈希）。"""
    def table(page):
        return {s["name"]: common.sha256_json(s) for s in (page or {}).get("shapes", [])}

    a, b = table(pa), table(pb)
    return {name for name in set(a) | set(b) if a.get(name) != b.get(name)}


def check(work):
    work = Path(work)
    history = common.read_json(work / "history.json")
    versions = history["versions"]
    failures, rows = [], []
    for entry in versions[1:]:
        prev = common.read_json(work / ("snapshots/state_v%d.json" % (entry["version"] - 1)))
        cur = common.read_json(work / ("snapshots/state_v%d.json" % entry["version"]))
        pa = {p["index"]: p for p in prev["pages"]}
        pb = {p["index"]: p for p in cur["pages"]}
        changed = sorted(
            idx
            for idx in set(pa) | set(pb)
            if common.sha256_json({"s": pa.get(idx, {}).get("shapes"), "n": pa.get(idx, {}).get("notes", "")})
            != common.sha256_json({"s": pb.get(idx, {}).get("shapes"), "n": pb.get(idx, {}).get("notes", "")})
        )
        ops = entry.get("ops") or []
        targets = sorted(entry.get("target_pages") or [])
        row = {"version": entry["version"], "label": entry["label"], "ops": ops, "target_pages": targets, "changed_pages": changed}
        if not ops:
            failures.append({"version": entry["version"], "why": "NO_OPS_RECORDED"})
        if targets != changed:
            failures.append({"version": entry["version"], "why": "TARGET_MISMATCH", "target": targets, "changed": changed})
        for op in ops:
            if not op.get("instruction"):
                failures.append({"version": entry["version"], "why": "NO_INSTRUCTION", "op": op.get("op")})
            if not op.get("element"):
                failures.append({"version": entry["version"], "why": "NO_ELEMENT", "op": op.get("op")})
            page = op.get("page")
            if page is None and op.get("op") not in ("reorder",):
                failures.append({"version": entry["version"], "why": "NO_PAGE", "op": op.get("op")})
                continue
            if page is None:
                continue
            names = changed_shapes(pa.get(page), pb.get(page))
            if op.get("op") == "set_notes":
                notes_changed = (pa.get(page, {}).get("notes") or "") != (pb.get(page, {}).get("notes") or "")
                row.setdefault("notes_changed", {})[page] = notes_changed
                if not notes_changed:
                    failures.append({"version": entry["version"], "why": "NOTES_NOT_CHANGED", "page": page})
                continue
            if not element_ok(op, names):
                failures.append({"version": entry["version"], "why": "ELEMENT_MISMATCH", "op": op.get("op"), "changed": sorted(names)})
            else:
                row.setdefault("elements", {})[page] = sorted(names)
        rows.append(row)
    report = {
        "versions": len(versions),
        "checked": len(rows),
        "ok": not failures,
        "failures": failures,
        "rows": rows,
        "definition": "每条编辑指令必须能落到具体页与具体元素：真实改动页 == 记录的 target_pages，改动元素与指令类型相符",
    }
    write_json(work / "trace_report.json", report)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    args = ap.parse_args()
    report = check(Path(args.work).resolve())
    print(json.dumps({"versions": report["versions"], "checked": report["checked"], "ok": report["ok"], "failures": report["failures"]}, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())