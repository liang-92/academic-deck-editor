"""逐页 diff 与回退：比较两个版本的结构快照，定位改了哪页、哪个形状、文本怎么变。

用法：
    python scripts/page_diff.py --work work --from 1 --to 2 [--out work/diff_v1_v2.json]
    python scripts/page_diff.py --work work --revert 1 [--pptx work/deck.pptx]
返回：
    diff 输出 {pages_changed, details}
    revert 输出 {ok, restored_from, version}
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import deck_state
from common import sha256_json, write_json


def page_key(page):
    return "page:%d" % page["index"]


def diff_snapshots(a, b):
    details = []
    pa = {p["index"]: p for p in a["pages"]}
    pb = {p["index"]: p for p in b["pages"]}
    for idx in sorted(set(pa) | set(pb)):
        if idx not in pa:
            details.append({"page": idx, "change": "added", "notes": pb[idx].get("notes", "")[:60]})
            continue
        if idx not in pb:
            details.append({"page": idx, "change": "removed"})
            continue
        changed = {}
        if pa[idx].get("notes") != pb[idx].get("notes"):
            changed["notes"] = {"from": pa[idx].get("notes", ""), "to": pb[idx].get("notes", "")}
        sa = {s["name"]: s for s in pa[idx]["shapes"]}
        sb = {s["name"]: s for s in pb[idx]["shapes"]}
        for name in sorted(set(sa) | set(sb)):
            if name not in sa:
                changed.setdefault("shapes_added", []).append(name)
                continue
            if name not in sb:
                changed.setdefault("shapes_removed", []).append(name)
                continue
            ta = sa[name].get("text") or []
            tb = sb[name].get("text") or []
            if ta != tb:
                changed.setdefault("text", {})[name] = {"from": ta, "to": tb}
            geo_a = [sa[name].get(k) for k in ("left", "top", "width", "height")]
            geo_b = [sb[name].get(k) for k in ("left", "top", "width", "height")]
            if geo_a != geo_b:
                changed.setdefault("geometry", {})[name] = {"from": geo_a, "to": geo_b}
            if sa[name].get("image_sha256") != sb[name].get("image_sha256"):
                changed.setdefault("image", []).append(name)
            style_a = sa[name].get("style") or {}
            style_b = sb[name].get("style") or {}
            if sa[name].get("style_fingerprint") != sb[name].get("style_fingerprint") or style_a != style_b:
                keys = sorted(set(style_a) | set(style_b))
                delta = {k: {"from": style_a.get(k), "to": style_b.get(k)} for k in keys if style_a.get(k) != style_b.get(k)}
                changed.setdefault("style", {})[name] = {
                    "from_fingerprint": sa[name].get("style_fingerprint"),
                    "to_fingerprint": sb[name].get("style_fingerprint"),
                    "delta": delta,
                }
        if changed:
            details.append({"page": idx, "change": "modified", "fields": changed})
    return {
        "from": a.get("version"),
        "to": b.get("version"),
        "pages_from": a["page_count"],
        "pages_to": b["page_count"],
        "pages_changed": [d["page"] for d in details],
        "details": details,
        "diff_sha256": sha256_json(details),
    }


def slide_bytes(pptx_path):
    """按页取 slideN.xml 的字节哈希，用来证明“没改的页连字节都没动”。"""
    import hashlib
    import zipfile

    out = []
    with zipfile.ZipFile(str(pptx_path)) as zf:
        names = [n for n in zf.namelist() if re.match(r"ppt/slides/slide[0-9]+\.xml$", n)]
        names.sort(key=lambda n: int(re.search(r"slide([0-9]+)\.xml", n).group(1)))
        for name in names:
            out.append({"part": name, "sha256": hashlib.sha256(zf.read(name)).hexdigest()})
    return out


def isolation(work, target, src, dst, pptx_a=None, pptx_b=None):
    a, b = load_version(work, src), load_version(work, dst)
    work = Path(work)
    pptx_a = Path(pptx_a) if pptx_a else work / ("snapshots/deck_v%d.pptx" % src)
    pptx_b = Path(pptx_b) if pptx_b else work / ("snapshots/deck_v%d.pptx" % dst)
    pa = {p["index"]: p.get("page_sha256") for p in a["pages"]}
    pb = {p["index"]: p.get("page_sha256") for p in b["pages"]}
    changed = sorted(idx for idx in set(pa) | set(pb) if pa.get(idx) != pb.get(idx))
    bytes_a = slide_bytes(pptx_a) if pptx_a.exists() else []
    bytes_b = slide_bytes(pptx_b) if pptx_b.exists() else []
    byte_changed = []
    for i in range(min(len(bytes_a), len(bytes_b))):
        if bytes_a[i]["sha256"] != bytes_b[i]["sha256"]:
            byte_changed.append(i + 1)
    non_target = [idx for idx in changed if idx != target]
    byte_non_target = [idx for idx in byte_changed if idx != target]
    report = {
        "target": target,
        "from": src,
        "to": dst,
        "structure_changed_pages": changed,
        "bytes_changed_pages": byte_changed,
        "target_changed": target in changed,
        "non_target_structure_changed": non_target,
        "non_target_bytes_changed": byte_non_target,
        "ok": target in changed and not non_target and not byte_non_target,
        "page_hashes": {"before": pa, "after": pb},
        "slide_parts": {
            "before": {i + 1: x["sha256"][:12] for i, x in enumerate(bytes_a)},
            "after": {i + 1: x["sha256"][:12] for i, x in enumerate(bytes_b)},
        },
    }
    write_json(work / ("isolation_v%d_v%d.json" % (src, dst)), report)
    return report


def load_version(work, version):
    path = Path(work) / ("snapshots/state_v%d.json" % version)
    if not path.exists():
        raise FileNotFoundError(str(path))
    snap = common.read_json(path)
    snap["version"] = version
    return snap


def revert(work, version, pptx=None):
    work = Path(work)
    backup = work / ("snapshots/deck_v%d.pptx" % version)
    if not backup.exists():
        return {"ok": False, "reason": "BACKUP_MISSING", "restored_from": None, "version": None}
    pptx = Path(pptx) if pptx else work / "deck.pptx"
    shutil.copyfile(backup, pptx)
    entry = deck_state.record(work, pptx, "回退到 v%d" % version)
    return {"ok": True, "restored_from": version, "version": entry["version"], "sha256": entry["sha256"]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    ap.add_argument("--from", dest="src", type=int)
    ap.add_argument("--to", dest="dst", type=int)
    ap.add_argument("--revert", type=int)
    ap.add_argument("--isolation", type=int, help="目标页号：验证只有这一页变了")
    ap.add_argument("--pptx-a", default=None)
    ap.add_argument("--pptx-b", default=None)
    ap.add_argument("--pptx", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    work = Path(args.work).resolve()

    if args.revert is not None:
        result = revert(work, args.revert, args.pptx)
        print(json.dumps(result, ensure_ascii=False))
        return 0 if result["ok"] else 4

    if args.src is None or args.dst is None:
        common.die("需要 --from 与 --to，或 --revert", 2)

    if args.isolation is not None:
        report = isolation(work, args.isolation, args.src, args.dst, args.pptx_a, args.pptx_b)
        print(json.dumps({k: report[k] for k in ("target", "structure_changed_pages", "bytes_changed_pages", "ok")}, ensure_ascii=False))
        return 0 if report["ok"] else 4

    a, b = load_version(work, args.src), load_version(work, args.dst)
    report = diff_snapshots(a, b)
    out = Path(args.out) if args.out else work / ("diff_v%d_v%d.json" % (args.src, args.dst))
    write_json(out, report)
    print(json.dumps({"pages_changed": report["pages_changed"], "details": len(report["details"]), "out": str(out)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())