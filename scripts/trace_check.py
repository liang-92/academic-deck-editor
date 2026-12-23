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
    "insert_chart": {"Picture", "T_caption", "T_body", "Content Placeholder"},
    "set_notes": set(),
    "set_audience": {"Content Placeholder", "T_body", "T_body_fallback", "T_sub_fallback"},
    "change_language": {"Title", "Title 1", "T_title", "Content Placeholder", "T_body", "T_body_fallback", "T_sub_fallback"},
}


def _shape_allowed(kind, name):
    if kind == "set_notes":
        return False
    if kind == "insert_chart":
        return any(k in name for k in ("Picture", "T_caption", "T_body", "Content", "Body"))
    wanted = ELEMENT_BY_OP.get(kind) or set()
    return any(w in name for w in wanted)


def shape_isolation_checks(entry, pa, pb, row):
    """只改目标页目标形状：按 op 允许的形状集合检查该页所有变更元素。"""
    ops = entry.get("ops") or []
    by_page = {}
    for op in ops:
        if op.get("page") is None:
            continue
        if op.get("op") in ("move_page", "reorder", "delete_page"):
            continue
        by_page.setdefault(int(op["page"]), []).append(op.get("op"))
    extra_failures, details = [], {}
    expected_targets, actual_changed, unexpected_map = {}, {}, {}
    covered = 0
    for page, kinds in by_page.items():
        names = changed_shapes(pa.get(page), pb.get(page))
        allowed_names = {n for n in names if any(_shape_allowed(k, n) for k in kinds)}
        extra = sorted(names - allowed_names)
        details[page] = {"ops": kinds, "changed_shapes": sorted(names), "allowed_shapes": sorted(allowed_names), "unexpected_shapes": extra}
        expected_targets[str(page)] = {"ops": kinds, "allowed_shapes": sorted(allowed_names)}
        actual_changed[str(page)] = sorted(names)
        unexpected_map[str(page)] = extra
        covered += 1
        if extra:
            extra_failures.append({
                "version": entry["version"],
                "page": page,
                "ops": kinds,
                "why": "UNEXPECTED_SHAPE_CHANGE",
                "unexpected": extra,
                "changed": sorted(names),
            })
    row["shape_isolation"] = details
    row["shape_isolation_ok"] = not extra_failures
    row["expected_targets"] = expected_targets
    row["actual_changed"] = actual_changed
    row["unexpected"] = unexpected_map
    return extra_failures, covered


def element_ok(op, changed):
    kind = op.get("op")
    wanted = ELEMENT_BY_OP.get(kind)
    if wanted is None:
        return True
    if kind == "set_notes":
        return True
    if kind == "set_audience":
        return not changed or any(any(w in name for w in wanted) for name in changed)
    return any(any(w in name for w in wanted) for name in changed)


def changed_shapes(pa, pb):
    """返回真正发生变化的元素名（按名字比对形状内容哈希）。"""
    def table(page):
        return {s["name"]: common.sha256_json(s) for s in (page or {}).get("shapes", [])}

    a, b = table(pa), table(pb)
    return {name for name in set(a) | set(b) if a.get(name) != b.get(name)}


def changed_shape_bytes(pa, pb):
    """按 shape XML/图片字节指纹比对非目标形状字节是否保持不变。"""
    def table(page):
        out = {}
        for s in (page or {}).get("shapes", []):
            digest = s.get("shape_sha256")
            if not digest:
                digest = common.sha256_json({"xml_sha256": s.get("xml_sha256"), "image_sha256": s.get("image_sha256"), "shape": s})
            out[s["name"]] = digest
        return out

    a, b = table(pa), table(pb)
    return {name for name in set(a) | set(b) if a.get(name) != b.get(name)}


def check(work):
    work = Path(work)
    history = common.read_json(work / "history.json")
    versions = history["versions"]
    failures, rows = [], []
    isolation_failures = []
    isolation_checked_pages = 0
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
        extra_failures, covered = shape_isolation_checks(entry, pa, pb, row)
        isolation_failures.extend(extra_failures)
        isolation_checked_pages += covered
        failures.extend(extra_failures)
        bytes_changed = {}
        for idx in sorted(set(pa) | set(pb)):
            names = sorted(changed_shape_bytes(pa.get(idx), pb.get(idx)))
            if names:
                bytes_changed[idx] = names
        by_target = {}
        for op in ops:
            if op.get("page") is not None and op.get("op") not in ("move_page", "reorder", "delete_page"):
                by_target.setdefault(int(op["page"]), []).append(op.get("op"))
        unexpected_bytes = {}
        for idx, names in bytes_changed.items():
            kinds = by_target.get(idx) or []
            allowed_names = {n for n in names if any(_shape_allowed(k, n) for k in kinds)}
            extra = sorted(set(names) - allowed_names)
            if extra:
                unexpected_bytes[idx] = extra
        row["shape_bytes_changed"] = bytes_changed
        row["shape_bytes_unchanged_ok"] = not unexpected_bytes
        if unexpected_bytes:
            failure = {
                "version": entry["version"],
                "why": "UNEXPECTED_SHAPE_BYTES_CHANGE",
                "unexpected_bytes": unexpected_bytes,
                "target_pages": targets,
            }
            isolation_failures.append(failure)
            failures.append(failure)
        rows.append(row)
    report = {
        "versions": len(versions),
        "checked": len(rows),
        "ok": not failures,
        "edit_trace_ok": not failures,
        "shape_isolation_ok": not isolation_failures,
        "expected_targets": {str(r["version"]): r.get("expected_targets", {}) for r in rows},
        "actual_changed": {str(r["version"]): r.get("actual_changed", {}) for r in rows},
        "unexpected": {str(r["version"]): r.get("unexpected", {}) for r in rows},
        "shape_bytes_unchanged_ok": not any(
            f.get("why") == "UNEXPECTED_SHAPE_BYTES_CHANGE" for f in isolation_failures
        ),
        "shape_isolation_checked_pages": isolation_checked_pages,
        "failures": failures,
        "isolation_failures": isolation_failures,
        "rows": rows,
        "definition": "每条编辑指令必须能落到具体页与具体元素：真实改动页 == 记录的 target_pages，改动元素与指令类型相符，目标页只改目标形状，且非目标 shape 字节指纹不变（额外形状变更记 UNEXPECTED_SHAPE_CHANGE / UNEXPECTED_SHAPE_BYTES_CHANGE）",
    }
    write_json(work / "trace_report.json", report)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    args = ap.parse_args()
    report = check(Path(args.work).resolve())
    print(json.dumps({"versions": report["versions"], "checked": report["checked"], "ok": report["ok"], "shape_isolation_ok": report["shape_isolation_ok"], "failures": report["failures"]}, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())