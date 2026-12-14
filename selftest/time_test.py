"""验收 time_minutes：页数建议、notes 上限、target_pages 优先与冲突记录。"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import common
from common import write_json


def run(case, work):
    cmd = [sys.executable, str(ROOT / "scripts" / "run_pipeline.py"), "--case", str(case), "--work", str(work), "--skip-pdf"]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    return proc.returncode, common.read_json(work / "result.json") if (work / "result.json").exists() else {}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT / "selftest" / "_run" / "time_test"))
    args = ap.parse_args()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)

    ten = ROOT / "selftest" / "_fixtures" / "cases" / "case_time_10p.json"
    rc10, r10 = run(ten, out / "ten")
    plan10 = common.read_json(out / "ten" / "page_plan.json")
    limit = (plan10.get("deck", {}).get("time") or {}).get("notes_char_limit")
    max_notes = max(
        sum(len(page.get("notes", {}).get(k, "")) for k in ("transition", "emphasis", "backup"))
        for page in plan10.get("pages", [])
    )

    conflict = ROOT / "selftest" / "_fixtures" / "cases" / "case_time_conflict_8p.json"
    rc8, r8 = run(conflict, out / "conflict")
    checks = {
        "ten_minutes_rc": rc10 == 0,
        "suggested_10": (plan10.get("deck", {}).get("time") or {}).get("suggested_pages") == 10,
        "pages_le_suggestion": len(plan10.get("pages", [])) <= 10,
        "time_budget_applied": (plan10.get("deck", {}).get("time") or {}).get("time_budget_applied") is True,
        "notes_within_limit": limit is not None and max_notes <= limit,
        "target_8_locked": r8.get("page_count") == 8,
        "target_conflict_recorded": any(str(x).startswith("TIME_TARGET_CONFLICT") for x in (r8.get("limits") or [])),
    }
    payload = {
        "checks": checks,
        "passed": all(checks.values()),
        "ten_minutes": {
            "pages": len(plan10.get("pages", [])),
            "suggested_pages": (plan10.get("deck", {}).get("time") or {}).get("suggested_pages"),
            "notes_char_limit": limit,
            "max_notes_chars": max_notes,
        },
        "conflict": {"pages": r8.get("page_count"), "limits": r8.get("limits")},
        "workdir": str(out),
    }
    write_json(out / "time_test.json", payload)
    lines = ["# time_minutes 验收", "", "| 检查 | 结果 |", "| --- | --- |"]
    for key, ok in checks.items():
        lines.append("| %s | %s |" % (key, "通过" if ok else "失败"))
    lines += ["", "10 分钟用例：%s 页，建议 %s 页，备注上限 %s 字，实际最大 %s 字。" % (
        payload["ten_minutes"]["pages"], payload["ten_minutes"]["suggested_pages"], limit, max_notes)]
    lines += ["", "target=8、time=10 冲突：仍 %s 页，limits=%s。" % (r8.get("page_count"), r8.get("limits"))]
    (out / "time_test.md").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print(json.dumps({"passed": payload["passed"], "checks": checks}, ensure_ascii=False))
    return 0 if payload["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())