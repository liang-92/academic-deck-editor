"""独立验收 starting_deck：8 页错版式 → 8 页合规，内容签名 8/8。"""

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


def run(args):
    return subprocess.run([sys.executable] + args, capture_output=True, text=True, encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT / "selftest" / "_run" / "starting_deck_test"))
    args = ap.parse_args()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    case = ROOT / "selftest" / "_fixtures" / "cases" / "case_starting_deck_8p.json"

    full = out / "full"
    proc = run([str(ROOT / "scripts" / "run_pipeline.py"), "--case", str(case), "--work", str(full)])
    result = common.read_json(full / "result.json") if (full / "result.json").exists() else {}
    report = common.read_json(full / "import_report.json") if (full / "import_report.json").exists() else {}
    iso = out / "isolation"
    proc_iso = run([
        str(ROOT / "scripts" / "starting_deck.py"),
        "--case", str(case),
        "--work", str(iso),
        "--out", str(iso / "deck.pptx"),
        "--only-page", "1",
    ])
    iso_report = common.read_json(iso / "import_report.json") if (iso / "import_report.json").exists() else {}
    checks = {
        "full_rc": proc.returncode == 0,
        "pages_8_to_8": report.get("page_count_before") == 8 and report.get("page_count_after") == 8,
        "layout_changes_8": report.get("layout_changes") == 8,
        "content_signature_8_of_8": report.get("content_signature_equal") == [1, 2, 3, 4, 5, 6, 7, 8],
        "content_signature_pass": report.get("content_signature_pass") is True,
        "result_ok": result.get("status") == "ok",
        "pdf_exists": bool(result.get("pdf_path") and Path(result["pdf_path"]).exists()),
        "isolation_target_changed": (iso_report.get("isolation") or {}).get("target_structure_changed") is True,
        "other_structure_unchanged": (iso_report.get("isolation") or {}).get("other_structure_unchanged") is True,
        "other_xml_unchanged": (iso_report.get("isolation") or {}).get("other_xml_unchanged") is True,
    }
    payload = {
        "case": str(case),
        "checks": checks,
        "passed": all(checks.values()),
        "full": {"status": result.get("status"), "pages": result.get("page_count"), "layout_changes": report.get("layout_changes"), "content_equal": report.get("content_signature_equal")},
        "isolation": iso_report.get("isolation"),
        "workdir": str(out),
    }
    write_json(out / "starting_deck_test.json", payload)
    lines = ["# starting_deck 验收", "", "| 检查 | 结果 |", "| --- | --- |"]
    for key, ok in checks.items():
        lines.append("| %s | %s |" % (key, "通过" if ok else "失败"))
    lines += ["", "完整跑：8 页 → 8 页；layout_changes=%s；内容签名=%s。" % (report.get("layout_changes"), report.get("content_signature_equal")), "", "单页隔离：目标页结构变化=%s；其余 7 页结构=%s；其余 7 页 XML=%s。" % (
        (iso_report.get("isolation") or {}).get("target_structure_changed"),
        (iso_report.get("isolation") or {}).get("other_structure_unchanged"),
        (iso_report.get("isolation") or {}).get("other_xml_unchanged"),
    )]
    (out / "starting_deck_test.md").write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print(json.dumps({"passed": payload["passed"], "checks": checks}, ensure_ascii=False))
    return 0 if payload["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())