"""页级金标准校验：把 case["page_gold"] 逐页对照最终 deck 快照。

用法：
    python scripts/page_gold_check.py --case case.json --work work
输出：
    work/page_gold_report.json
返回：
    stdout 一行 JSON {enabled, passed, checked, failures}
说明：
    page_gold 可声明 page_count、逐页 title_contains/role/contains/notes_contains/
    max_bullets/max_chars，以及 untouched_pages（对照 v1 快照页哈希未变）。
    未声明 page_gold 时报告 enabled=false、pass=true，不误伤无金标准用例。
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import sha256_json, write_json


def _title_of(page):
    for shape in page.get("shapes", []):
        name = shape.get("name") or ""
        if "Title" in name or "T_title" in name:
            text = "".join(shape.get("text") or []).strip()
            if text:
                return text
    texts = [s for s in page.get("shapes", []) if s.get("text")]
    return "".join((texts[0].get("text") or [])) if texts else ""


def _body_bullets(page):
    bullets = []
    for shape in page.get("shapes", []):
        name = shape.get("name") or ""
        if name in ("T_body", "T_body_fallback", "Content Placeholder") or "Content" in name or "Body" in name:
            texts = [t.strip() for t in (shape.get("text") or []) if t.strip()]
            if "Title" not in name and "T_title" not in name:
                bullets.extend(texts)
    return bullets


def check(case, work):
    work = Path(work)
    gold = case.get("page_gold")
    if not gold:
        report = {
            "enabled": False,
            "pass": True,
            "pass_rate": 1.0,
            "checked": 0,
            "failures": [],
            "checks": [],
            "definition": "页级金标准（用例未声明时视为不适用）",
        }
        write_json(work / "page_gold_report.json", report)
        return report

    snap = common.read_json(work / "deck_snapshot.json") if (work / "deck_snapshot.json").exists() else {"pages": [], "page_count": 0}
    plan = common.read_json(work / "page_plan.json") if (work / "page_plan.json").exists() else {"pages": []}
    plan_by_idx = {p["index"]: p for p in plan.get("pages", [])}
    pages_by_idx = {p["index"]: p for p in snap.get("pages", [])}
    v1_path = work / "snapshots/state_v1.json"
    v1_pages = {}
    if v1_path.exists():
        v1_pages = {p["index"]: p.get("page_sha256") for p in common.read_json(v1_path).get("pages", [])}

    checks, failures = [], []

    def add(page_idx, name, ok, detail=""):
        checks.append({"page": page_idx, "check": name, "ok": bool(ok), "detail": detail})
        if not ok:
            failures.append({"page": page_idx, "check": name, "detail": detail})

    if "page_count" in gold:
        add(None, "page_count", snap.get("page_count") == gold["page_count"], "snap=%s gold=%s" % (snap.get("page_count"), gold["page_count"]))
    if "untouched_pages" in gold:
        for idx in gold["untouched_pages"]:
            final_sha = (pages_by_idx.get(idx) or {}).get("page_sha256")
            ok = idx in v1_pages and idx in pages_by_idx and final_sha == v1_pages.get(idx)
            add(idx, "untouched_page_hash", ok, "final=%s v1=%s" % (final_sha, v1_pages.get(idx)))

    for item in gold.get("pages", []):
        idx = item.get("index")
        page = pages_by_idx.get(idx)
        add(idx, "page_exists", page is not None)
        if page is None:
            continue
        title = _title_of(page)
        texts = []
        for s in page.get("shapes", []):
            texts.extend(s.get("text") or [])
        joined = " ".join(texts)
        notes = page.get("notes") or ""
        if "title_contains" in item:
            ok = all(tok in title for tok in item["title_contains"])
            add(idx, "title_contains", ok, "title=%s" % title)
        if "role" in item:
            role = (plan_by_idx.get(idx) or {}).get("role")
            add(idx, "role", role == item["role"], "role=%s" % role)
        if "contains" in item:
            missing = [tok for tok in item["contains"] if tok not in joined]
            add(idx, "contains", not missing, "missing=%s" % missing)
        if "not_contains" in item:
            found = [tok for tok in item["not_contains"] if tok in joined]
            add(idx, "not_contains", not found, "found=%s" % found)
        if "notes_contains" in item:
            missing = [tok for tok in item["notes_contains"] if tok not in notes]
            add(idx, "notes_contains", not missing, "missing=%s" % missing)
        if "max_bullets" in item:
            bullets = _body_bullets(page)
            add(idx, "max_bullets", len(bullets) <= int(item["max_bullets"]), "bullets=%d" % len(bullets))
        if "max_chars" in item:
            bullets = _body_bullets(page)
            total_chars = sum(len(b) for b in bullets)
            add(idx, "max_chars", total_chars <= int(item["max_chars"]),
                "total_chars=%d bullets=%d max=%d" % (total_chars, len(bullets), int(item["max_chars"])))

    checked = len(checks)
    passed = sum(1 for c in checks if c["ok"])
    report = {
        "enabled": True,
        "pass": not failures,
        "pass_rate": round(passed / max(1, checked), 4),
        "checked": checked,
        "passed": passed,
        "failures": failures,
        "checks": checks,
        "definition": "页级金标准：页数、逐页标题/角色/关键内容/备注/要点数与字数上限、未编辑页哈希不变",
    }
    write_json(work / "page_gold_report.json", report)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    args = ap.parse_args()
    case = common.load_case(args.case)
    report = check(case, Path(args.work).resolve())
    print(json.dumps({"enabled": report["enabled"], "pass": report["pass"], "checked": report["checked"], "failures": report["failures"]}, ensure_ascii=False))
    return 0 if report["pass"] else 1


if __name__ == "__main__":
    sys.exit(main())