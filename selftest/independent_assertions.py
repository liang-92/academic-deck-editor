"""独立复核入口：不 import 生成器，只通过 CLI 与产物文件核对 B 包边界与负例。

用法：
    python selftest/independent_assertions.py [--fixtures selftest/_fixtures]
        [--out selftest/_run/independent] [--work <已有工作目录>]

输出：
    <out>/independent_assertions.json，逐项 pass/fail、输入路径与耗时。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PIPE = ROOT / "scripts" / "run_pipeline.py"
MAKE_FIXTURES = ROOT / "selftest" / "make_fixtures.py"
FAILURE_BRANCHES = ROOT / "selftest" / "failure_branches.py"


def _read(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _call(args, timeout=220):
    proc = subprocess.run(
        [sys.executable] + [str(a) for a in args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=timeout,
    )
    return proc.returncode, proc.stdout, proc.stderr


def _shape_bytes(pptx_path):
    from pptx import Presentation

    prs = Presentation(str(pptx_path))
    pages = []
    for slide in prs.slides:
        shapes = {}
        for sh in slide.shapes:
            payload = {"xml": hashlib.sha256(str(sh._element.xml).encode("utf-8")).hexdigest()}
            if "PICTURE" in str(sh.shape_type):
                payload["image"] = hashlib.sha256(sh.image.blob).hexdigest()
            shapes[sh.name] = payload
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        pages.append({"shapes": shapes, "notes": notes})
    return pages


def _shape_hashes(page):
    return {name: hashlib.sha256(json.dumps(val, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()
            for name, val in page["shapes"].items()}


def _allowed_names(op_kind, names):
    if op_kind == "set_notes":
        return set()
    if op_kind == "retitle":
        return {n for n in names if any(tag in n for tag in ("Title", "T_title"))}
    if op_kind in ("compress", "expand"):
        return {n for n in names if any(tag in n for tag in ("Content", "T_body", "Body"))}
    if op_kind == "insert_chart":
        return {n for n in names if any(tag in n for tag in ("Picture", "Chart", "T_caption", "T_body", "Content", "Body"))}
    return set(names)


def _display(path):
    path = Path(path).resolve()
    try:
        return path.relative_to(ROOT).as_posix()
    except ValueError:
        return str(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--fixtures", default="selftest/_fixtures")
    ap.add_argument("--out", default="selftest/_run/independent")
    ap.add_argument("--work", default=None)
    args = ap.parse_args()
    started = time.time()
    fixtures = (ROOT / args.fixtures).resolve()
    out = (ROOT / args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    assertions = []

    def add(name, ok, detail, inputs):
        assertions.append({
            "name": name,
            "ok": bool(ok),
            "detail": detail,
            "inputs": [_display(p) for p in inputs],
        })

    fixtures_meta = {"fixtures": _display(fixtures), "generated": False}
    fixtures_rc = 0
    fixtures_stderr = ""
    if not (fixtures / "cases" / "case_starting_deck_12p.json").exists():
        fixtures_rc, _stdout, fixtures_stderr = _call([MAKE_FIXTURES, "--out", fixtures])
        fixtures_meta["generated"] = True
        fixtures_meta["generate_rc"] = fixtures_rc
        fixtures_meta["stderr_tail"] = (fixtures_stderr or "")[-400:]
    fixtures_ok = fixtures_rc == 0 and (fixtures / "cases" / "case_starting_deck_12p.json").exists()
    add("fixtures_available", fixtures_ok,
        {"generated": fixtures_meta["generated"], "generate_rc": fixtures_rc, "stderr_tail": fixtures_meta.get("stderr_tail", "")}, [fixtures])
    if not fixtures_ok:
        failed = 1
        report = {
            "entry": "selftest/independent_assertions.py",
            "package_root": ".",
            "fixtures": fixtures_meta,
            "base_work": None,
            "assertions": assertions,
            "passed": 0,
            "failed": failed,
            "ok": False,
            "elapsed_seconds": round(time.time() - started, 2),
        }
        report_path = out / "independent_assertions.json"
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
        print(json.dumps({"out": _display(report_path), "passed": 0, "failed": failed, "ok": False, "elapsed_seconds": report["elapsed_seconds"]}, ensure_ascii=False))
        return 1

    if args.work:
        base_work = Path(args.work).resolve()
    else:
        base_work = out / "base_12p"
        if base_work.exists():
            shutil.rmtree(base_work)
        rc, stdout, stderr = _call([
            PIPE,
            "--case", fixtures / "cases" / "case_starting_deck_12p.json",
            "--work", base_work,
            "--profile", "group_meeting",
        ])
        add("base_pipeline_rc", rc == 0, {"rc": rc, "stdout_tail": (stdout or "")[-500:], "stderr_tail": (stderr or "")[-300:]},
            [fixtures / "cases" / "case_starting_deck_12p.json"])

    base_result_path = base_work / "result.json"
    base_result = _read(base_result_path) if base_result_path.exists() else {}
    history_path = base_work / "history.json"
    history = _read(history_path) if history_path.exists() else {}
    trace_path = base_work / "trace_report.json"
    trace = _read(trace_path) if trace_path.exists() else {}
    export_path = base_work / "export_verify.json"
    export_rep = _read(export_path) if export_path.exists() else {}

    # 1) 正向显式编辑不回退：status/ok、edit_trace、failures、shape isolation、PDF 页数
    pdf_pages = None
    pdf_path = base_result.get("pdf_path")
    if isinstance(pdf_path, str) and Path(pdf_path).exists():
        try:
            import pymupdf
            with pymupdf.open(str(pdf_path)) as doc:
                pdf_pages = doc.page_count
        except Exception:
            pdf_pages = None
    retitle_style_detail = {}
    retitle_style_ok = False
    try:
        from pptx import Presentation

        pptx_pos = base_result.get("pptx_path")
        pptx_path = Path(str(pptx_pos)) if isinstance(pptx_pos, str) and pptx_pos not in ("", "not_generated", "none") else base_work / "deck.pptx"
        if not pptx_path.is_absolute():
            pptx_path = (base_work / pptx_path).resolve()
        prs_pos = Presentation(str(pptx_path))

        def _title_style_of(slide):
            for shp in slide.shapes:
                if shp.name in ("Title 1", "Title 2", "T_title", "T_title_fallback") and getattr(shp, "has_text_frame", False):
                    para = shp.text_frame.paragraphs[0]
                    if para.runs:
                        run = para.runs[0]
                        return {
                            "text": shp.text_frame.text.strip(),
                            "bold": run.font.bold,
                            "size": run.font.size.pt if run.font.size else None,
                            "name": run.font.name,
                        }
            return {}

        ts1 = _title_style_of(prs_pos.slides[0])
        ts2 = _title_style_of(prs_pos.slides[1])
        ts3 = _title_style_of(prs_pos.slides[2])
        retitle_style_detail = {"slide1": ts1, "slide2": ts2, "slide3": ts3}
        retitle_style_ok = bool(
            ts1.get("bold") is True
            and ts2.get("bold") is True
            and ts2.get("bold") == ts1.get("bold") == ts3.get("bold")
            and ts2.get("name") == ts1.get("name") == ts3.get("name")
            and ts2.get("size") == ts1.get("size") == ts3.get("size")
            and "组会版" in str(ts2.get("text") or "")
        )
    except Exception as exc:
        retitle_style_detail = {"error": str(exc)[:160]}
    positive_ok = (
        base_result.get("status") == "ok"
        and base_result.get("failures") == []
        and (base_result.get("edit_trace") or {}).get("ok") is True
        and (base_result.get("edit_trace") or {}).get("shape_isolation_ok") is True
        and trace.get("ok") is True
        and trace.get("shape_isolation_ok") is True
        and trace.get("shape_bytes_unchanged_ok") is True
        and base_result.get("master_readonly") is True
        and (base_result.get("history_audit") or {}).get("chain_ok") is True
        and (base_result.get("history_audit") or {}).get("parent_chain_ok") is True
        and base_result.get("export_ok") is True
        and export_rep.get("ok") is True
        and pdf_pages == base_result.get("pdf_page_count")
        and retitle_style_ok
    )
    add(
        "positive_explicit_edits_no_regression",
        positive_ok,
        {
            "status": base_result.get("status"),
            "failures": base_result.get("failures"),
            "edit_trace": {k: base_result.get("edit_trace", {}).get(k) for k in ("present", "ok", "shape_isolation_ok")},
            "trace_ok": trace.get("ok"),
            "shape_bytes_unchanged_ok": trace.get("shape_bytes_unchanged_ok"),
            "export_ok": base_result.get("export_ok"),
            "pdf_page_count": base_result.get("pdf_page_count"),
            "actual_pdf_pages": pdf_pages,
            "retitle_title_style": retitle_style_detail,
            "retitle_title_weight_preserved": retitle_style_ok,
        },
        [base_result_path, trace_path, export_path],
    )

    # 2) 独立重算备份 deck 的 shape XML/图片字节：目标页仅允许形状变化，非目标页与非目标 shape 字节不变
    versions = history.get("versions") or []
    version_checks, version_failures = [], []
    deck_hashes = []
    for v in versions:
        backup = base_work / ("snapshots/deck_v%d.pptx" % v["version"])
        if not backup.exists():
            version_failures.append({"version": v["version"], "why": "BACKUP_MISSING"})
            continue
        deck_hashes.append(_sha(backup))
    prev_pages = None
    prev_ver = None
    for v in versions:
        backup = base_work / ("snapshots/deck_v%d.pptx" % v["version"])
        if not backup.exists():
            continue
        pages = _shape_bytes(backup)
        if v["version"] == 1:
            prev_pages, prev_ver = pages, v["version"]
            continue
        ops = v.get("ops") or []
        targets = set(int(x) for x in (v.get("target_pages") or []))
        changed_pages, unexpected = [], []
        by_target_ops = {}
        for op in ops:
            if op.get("page") is not None:
                by_target_ops.setdefault(int(op["page"]), set()).add(op.get("op"))
        for idx, (pa, pb) in enumerate(zip(prev_pages or [], pages), start=1):
            names_changed = set(_shape_hashes(pa)) ^ set(_shape_hashes(pb))
            common_names = set(_shape_hashes(pa)) & set(_shape_hashes(pb))
            names_changed |= {n for n in common_names if _shape_hashes(pa)[n] != _shape_hashes(pb)[n]}
            notes_changed = pa.get("notes", "") != pb.get("notes", "")
            if names_changed or notes_changed:
                changed_pages.append(idx)
            allowed = set()
            for kind in by_target_ops.get(idx, set()):
                allowed |= _allowed_names(kind, names_changed)
            extra = set()
            for name in names_changed - allowed:
                if extra is None:
                    pass
                # set_notes 允许 notes 变化但不允许任何 shape 字节变化
                if idx in targets and "set_notes" in by_target_ops.get(idx, set()) and not names_changed:
                    continue
                extra.add(name)
            if idx not in targets:
                extra = set(names_changed)
            if extra:
                unexpected.append({"page": idx, "unexpected_shapes": sorted(extra)})
        if changed_pages != sorted(targets):
            version_failures.append({
                "version": v["version"],
                "why": "CHANGED_PAGES_DIFF_FROM_TARGETS",
                "targets": sorted(targets),
                "changed_pages": changed_pages,
            })
        if unexpected:
            version_failures.append({"version": v["version"], "why": "NON_TARGET_SHAPE_BYTES_CHANGED", "items": unexpected})
        version_checks.append({
            "version": v["version"],
            "targets": sorted(targets),
            "changed_pages": changed_pages,
            "shape_bytes_unchanged_ok": not unexpected,
            "pptx_sha256": v.get("pptx_sha256"),
        })
        prev_pages, prev_ver = pages, v["version"]
    positive_edits = [v for v in versions[1:] if v.get("ops")]
    deck_sha_changes_on_edit = len(set(deck_hashes)) >= 2 and version_checks and all(item["shape_bytes_unchanged_ok"] for item in version_checks)
    add(
        "independent_shape_bytes_isolation",
        bool(positive_edits and not version_failures and deck_sha_changes_on_edit and trace.get("shape_bytes_unchanged_ok") is True),
        {
            "versions_checked": len(version_checks),
            "version_checks": version_checks,
            "failures": version_failures,
            "deck_sha256_distinct_count": len(set(deck_hashes)),
            "positive_edits": len(positive_edits),
        },
        [history_path, base_work / "snapshots"],
    )

    # 3) 五类破损负例（由 failure_branches.py 在受控夹具/受控 DECK_TOOL_PATH 下生成）
    fb_out = out / "failure_branches"
    rc, stdout, stderr = _call([FAILURE_BRANCHES, "--work", base_work, "--out", fb_out], timeout=300)
    fb_json_path = fb_out / "failure_branches.json"
    fb_rows = _read(fb_json_path) if fb_json_path.exists() else []
    by_case = {row.get("case"): row for row in fb_rows}
    required_cases = [
        "TITLE_SHAPE_MISSING",
        "BODY_PLACEHOLDER_EMPTY",
        "FONT_NOT_INSTALLED",
        "MASTER_BYTES_MODIFIED",
        "NON_TARGET_SHAPE_CHANGED",
        "HISTORY_PARENT_MISMATCH",
        "POPPLER_MISSING",
        "LIBREOFFICE_MISSING",
    ]
    fb_ok = (
        rc == 0
        and all(name in by_case and by_case[name].get("pass") is True for name in required_cases)
        and len(fb_rows) == len(required_cases)
    )
    add(
        "failure_branches_all_eight_structured",
        fb_ok,
        {
            "rc": rc,
            "stdout_tail": (stdout or "")[-500:],
            "stderr_tail": (stderr or "")[-300:],
            "cases": {row.get("case"): row.get("pass") for row in fb_rows},
        },
        [fb_json_path, fb_out],
    )

    master = by_case.get("MASTER_BYTES_MODIFIED") or {}
    master_ok = (
        master.get("pass") is True
        and (master.get("verify") or {}).get("failure_code") == "MASTER_MODIFIED"
        and master.get("sha_unchanged_on_verify") is True
        and master.get("sha_unchanged_on_edit_reject") is True
        and master.get("deck_sha256_before") == master.get("deck_sha256_after_result")
        and "MASTER_MODIFIED" in (master.get("result_failure_codes") or [])
        and "MASTER_MODIFIED" in (master.get("audit_failure_codes") or [])
        and "MASTER_MODIFIED" in (master.get("warning_codes") or [])
        and master.get("result_status") == "ok"
    )
    add(
        "negative_master_bytes_modified",
        master_ok,
        {
            "failure_code": (master.get("verify") or {}).get("failure_code"),
            "sha_unchanged_on_verify": master.get("sha_unchanged_on_verify"),
            "sha_unchanged_on_edit_reject": master.get("sha_unchanged_on_edit_reject"),
            "result_status": master.get("result_status"),
            "result_failure_codes": master.get("result_failure_codes"),
        },
        [fb_out / "master_bytes_modified" / "deck_master_tampered.pptx", fb_out / "master_bytes_modified" / "result_negative.json"],
    )

    nts = by_case.get("NON_TARGET_SHAPE_CHANGED") or {}
    nts_ok = (
        nts.get("pass") is True
        and nts.get("shape_isolation_ok") is False
        and nts.get("shape_bytes_unchanged_ok") is False
        and "UNEXPECTED_SHAPE_CHANGE" in (nts.get("failure_whys") or [])
        and "UNEXPECTED_SHAPE_BYTES_CHANGE" in (nts.get("failure_whys") or [])
        and nts.get("deck_sha256_before") == nts.get("deck_sha256_after_result")
        and "EDIT_TRACE_FAILED" in (nts.get("result_failure_codes") or [])
        and "EDIT_TRACE_FAILED" in (nts.get("audit_failure_codes") or [])
        and "EDIT_TRACE_FAILED" in (nts.get("warning_codes") or [])
        and nts.get("result_status") == "ok"
    )
    nts_work = fb_out / "non_target_shape_changed"
    nts_history = _read(nts_work / "history.json") if (nts_work / "history.json").exists() else {}
    nts_versions = nts_history.get("versions") or []
    nts_actual_ok = False
    nts_detail = {}
    if len(nts_versions) >= 2:
        prev_deck = nts_work / ("snapshots/deck_v%d.pptx" % nts_versions[-2]["version"])
        curr_deck = nts_work / ("snapshots/deck_v%d.pptx" % nts_versions[-1]["version"])
        if prev_deck.exists() and curr_deck.exists():
            a, b = _shape_bytes(prev_deck), _shape_bytes(curr_deck)
            target_idx = int(nts.get("target_page") or 2)
            actual_unexpected = []
            actual_changed_target = []
            for idx in range(1, max(len(a), len(b)) + 1):
                pa = a[idx - 1]["shapes"] if idx <= len(a) else {}
                pb = b[idx - 1]["shapes"] if idx <= len(b) else {}
                changed = {n for n in set(pa) | set(pb) if pa.get(n) != pb.get(n)}
                if idx == target_idx:
                    actual_changed_target = sorted(changed)
                    if any("Title" not in n and "T_title" not in n for n in changed):
                        actual_unexpected.extend(sorted(changed))
                elif changed:
                    actual_unexpected.extend(sorted(changed))
            actual_deck_sha = _sha(nts_work / "deck.pptx")
            backup_sha = _sha(nts_work / ("snapshots/deck_v%d.pptx" % nts_versions[-1]["version"]))
            nts_actual_ok = (
                not actual_unexpected
                and bool(actual_changed_target)
                and all(("Title" in n or "T_title" in n) for n in actual_changed_target)
                and actual_deck_sha == backup_sha
            )
            nts_detail = {
                "actual_changed_target_shapes": actual_changed_target,
                "actual_unexpected_non_target_shapes": actual_unexpected,
                "actual_deck_equals_backup_sha": actual_deck_sha == backup_sha,
                "recorded_tampered_shape": nts.get("tampered_shape"),
            }
    add(
        "negative_non_target_shape_changed",
        bool(nts_ok and nts_actual_ok),
        {
            "recorded_trace_ok": nts.get("trace_ok"),
            "shape_isolation_ok": nts.get("shape_isolation_ok"),
            "shape_bytes_unchanged_ok": nts.get("shape_bytes_unchanged_ok"),
            "failure_whys": nts.get("failure_whys"),
            "result_status": nts.get("result_status"),
            "result_failure_codes": nts.get("result_failure_codes"),
            "sha_unchanged_on_detection": nts.get("deck_sha256_before") == nts.get("deck_sha256_after_result"),
            "actual_deck": nts_detail,
        },
        [fb_out / "non_target_shape_changed" / "trace_report.json", fb_out / "non_target_shape_changed" / "result_negative.json", nts_work / "history.json"],
    )

    parent = by_case.get("HISTORY_PARENT_MISMATCH") or {}
    parent_ok = (
        parent.get("pass") is True
        and parent.get("history_chain_ok") is False
        and parent.get("result_status") == "ok"
        and "HISTORY_PARENT_MISMATCH" in (parent.get("result_failure_codes") or [])
        and "HISTORY_PARENT_MISMATCH" in (parent.get("audit_failure_codes") or [])
        and "HISTORY_PARENT_MISMATCH" in (parent.get("warning_codes") or [])
        and parent.get("deck_sha256_before") == parent.get("deck_sha256_after")
    )
    add(
        "negative_history_parent_wrong",
        parent_ok,
        {
            "parent_errors": parent.get("parent_errors"),
            "history_chain_ok": parent.get("history_chain_ok"),
            "result_status": parent.get("result_status"),
            "result_failure_codes": parent.get("result_failure_codes"),
            "deck_sha_unchanged": parent.get("deck_sha256_before") == parent.get("deck_sha256_after"),
        },
        [fb_out / "history_parent_wrong" / "history.json", fb_out / "history_parent_wrong" / "result_negative.json"],
    )

    for case_name, dep_code in (("POPPLER_MISSING", "POPPLER_MISSING"), ("LIBREOFFICE_MISSING", "LIBREOFFICE_MISSING")):
        row = by_case.get(case_name) or {}
        ok = (
            row.get("pass") is True
            and row.get("verify_failure_code") == dep_code
            and dep_code in (row.get("dependency_failures") or [])
            and "EXPORT_VERIFY_FAILED" in (row.get("result_failure_codes") or [])
            and dep_code in (row.get("result_failure_codes") or [])
            and dep_code in (row.get("warning_codes") or [])
            and dep_code in ((row.get("verification_limited") or {}).get("reasons") or [])
            and row.get("result_status") == "ok"
            and row.get("pdf_path") == "not_generated"
            and row.get("pdf_page_count") == 0
            and row.get("deck_sha256_before") == row.get("deck_sha256_after")
        )
        add(
            "negative_%s" % case_name.lower(),
            ok,
            {
                "verify_failure_code": row.get("verify_failure_code"),
                "verify_ok": row.get("verify_ok"),
                "dependency_failures": row.get("dependency_failures"),
                "controlled_tools": row.get("controlled_tools"),
                "dependencies": row.get("dependencies"),
                "result_status": row.get("result_status"),
                "result_failure_codes": row.get("result_failure_codes"),
                "pdf_path": row.get("pdf_path"),
                "pdf_page_count": row.get("pdf_page_count"),
                "deck_sha_unchanged": row.get("deck_sha256_before") == row.get("deck_sha256_after"),
            },
            [fb_out / case_name / "export_verify.json", fb_out / case_name / "result_negative.json"],
        )

    passed = len([a for a in assertions if a["ok"]])
    failed = len(assertions) - passed
    report = {
        "entry": "selftest/independent_assertions.py",
        "package_root": ".",
        "fixtures": fixtures_meta,
        "base_work": _display(base_work),
        "assertions": assertions,
        "passed": passed,
        "failed": failed,
        "ok": failed == 0,
        "elapsed_seconds": round(time.time() - started, 2),
    }
    report_path = out / "independent_assertions.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps({
        "out": _display(report_path),
        "passed": passed,
        "failed": failed,
        "ok": report["ok"],
        "elapsed_seconds": report["elapsed_seconds"],
    }, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
