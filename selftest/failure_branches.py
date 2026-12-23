"""失败分支与五类破损输入负例：全部在临时副本上执行，不改主用例。

输出 selftest/_run/failure_branches/failure_branches.json。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import common
import deck_state
import edit_page
import export_verify
import make_result
import starting_deck
import trace_check
from common import write_json


def _copy_work(src, dst):
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)
    return dst


def _remove_title(deck):
    from pptx import Presentation
    prs = Presentation(str(deck))
    slide = list(prs.slides)[1]
    for sh in list(slide.shapes):
        if sh.name in ("Title 1", "T_title") or sh.is_placeholder and sh.placeholder_format.type in (1, 3):
            sh._element.getparent().remove(sh._element)
    prs.save(str(deck))


def _clear_body(deck):
    from pptx import Presentation
    prs = Presentation(str(deck))
    slide = list(prs.slides)[1]
    for sh in list(slide.shapes):
        if sh.name == "T_body_fallback":
            sh._element.getparent().remove(sh._element)
    for sh in slide.shapes:
        if sh.name in ("Content Placeholder 2", "T_body", "T_body_source") or (sh.is_placeholder and sh.placeholder_format.type == 2):
            sh.text_frame.clear()
            prs.save(str(deck))
            return
    raise RuntimeError("BODY_NOT_FOUND")


def _replace_theme_font(src, dst, font_name):
    """把 theme1.xml 的 minorFont latin 改成不存在字体，保留包内其它字节。"""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                text = data.decode("utf-8")
                text = re.sub(r'(<a:minorFont>.*?<a:latin typeface=")[^"]*(")', r"\g<1>%s\g<2>" % font_name, text, count=1, flags=re.S)
                data = text.encode("utf-8")
            zout.writestr(item, data)


def _tamper_theme_bytes(src, dst):
    """只改 theme1.xml 的 accent1 颜色字节，保持 PPTX 可打开但母版闭包哈希变化。"""
    changed = False
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                text = data.decode("utf-8")
                new_text, n = re.subn(
                    r'(<a:accent1>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}(")',
                    r"\g<1>FF00FF\g<2>",
                    text,
                    count=1,
                )
                if n == 0:
                    new_text = text.replace("<a:theme ", "<a:theme data-tamper=\"1\" ", 1)
                    new_text = re.sub(
                        r'(<a:clrScheme name=")[^"]*(")',
                        r"\g<1>TamperedPopplerBranch\g<2>",
                        new_text,
                        count=1,
                    )
                changed = new_text != text
                data = new_text.encode("utf-8")
            zout.writestr(item, data)
    if not changed:
        raise RuntimeError("THEME_TAMPER_NO_BYTE_CHANGE")


def _apply_probe_edit(work, text="边界负例基准标题"):
    payload = edit_page.apply_ops(work, [{"op": "retitle", "page": 2, "text": text}])
    if not payload.get("applied"):
        raise RuntimeError("PROBE_EDIT_NOT_APPLIED:%s" % payload.get("rejected"))
    return payload


def _tool_dir(base, names):
    directory = base / "controlled_tool_bin"
    if directory.exists():
        shutil.rmtree(directory)
    directory.mkdir(parents=True, exist_ok=True)
    for name in names:
        target = shutil.which(name)
        if not target:
            for cand in ("/usr/bin/%s" % name, "/usr/local/bin/%s" % name):
                if Path(cand).exists():
                    target = cand
                    break
        if not target:
            raise RuntimeError("HOST_TOOL_MISSING:%s" % name)
        os.symlink(target, str(directory / name))
    return directory


def _controlled_env(tool_dir):
    env = dict(os.environ)
    for key in ("OFFICE_RENDERER", "OFFICE_RENDERER_STUB"):
        env.pop(key, None)
    env["DECK_TOOL_PATH"] = str(tool_dir)
    env["DECK_DISABLE_SYSTEM_FALLBACKS"] = "1"
    return env


def _run_with_env(env, fn):
    old = dict(os.environ)
    try:
        os.environ.clear()
        os.environ.update(env)
        return fn()
    finally:
        os.environ.clear()
        os.environ.update(old)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", required=True)
    ap.add_argument("--out", default="selftest/_run/failure_branches")
    args = ap.parse_args()
    work = Path(args.work).resolve()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    result = []

    # 1) 找不到目标形状：删掉第 2 页标题后 retitle
    w = _copy_work(work, out / "title_missing")
    deck = w / "deck.pptx"
    _remove_title(deck)
    ops = w / "ops_title_missing.json"
    write_json(ops, [{"op": "retitle", "page": 2, "text": "失败分支测试"}])
    payload = edit_page.apply_ops(w, common.read_json(ops), pptx_path=deck)
    rejected = payload.get("rejected") or []
    result.append({
        "case": "TITLE_SHAPE_MISSING",
        "command": "edit_page.py --ops ops_title_missing.json",
        "rejected": rejected,
        "degraded": "拒绝改写并保留原页，不新建标题占位符",
        "pass": bool(rejected and rejected[0].get("reason") == "TITLE_SHAPE_MISSING"),
    })

    # 2) 占位符为空：清空第 2 页正文后 compress
    w = _copy_work(work, out / "body_empty")
    deck = w / "deck.pptx"
    _clear_body(deck)
    ops = w / "ops_body_empty.json"
    write_json(ops, [{"op": "compress", "page": 2, "max_chars": 40, "max_bullets": 3}])
    payload = edit_page.apply_ops(w, common.read_json(ops), pptx_path=deck)
    applied = payload.get("applied") or []
    rejected = payload.get("rejected") or []
    result.append({
        "case": "BODY_PLACEHOLDER_EMPTY",
        "command": "edit_page.py --ops ops_body_empty.json",
        "applied": applied,
        "rejected": rejected,
        "degraded": "空占位符保留，另插 T_body_fallback 文本框写入压缩结果",
        "pass": bool(not rejected and applied and applied[0].get("fallback") == "TEXTBOX_INSERTED"),
    })

    # 3) 字体缺失：主题 minorFont 改成不存在字体，走导入分支
    w = _copy_work(work, out / "font_missing")
    deck = w / "deck.pptx"
    missing = w / "deck_missing_font.pptx"
    _replace_theme_font(deck, missing, "NoSuchFont-CJK")
    case = {
        "case_id": "font_missing_branch",
        "task": "academic_deck_editor",
        "starting_deck": str(missing),
        "_case_dir": str(w),
        "deck": {"max_pages": 6, "lang": "zh", "audience": "group_meeting", "ratio": "16:9"},
    }
    report = starting_deck.build(case, w, w / "deck_font_fallback.pptx")
    typo = report.get("typography") or {}
    result.append({
        "case": "FONT_NOT_INSTALLED",
        "command": "starting_deck.py --case font_missing_branch.json",
        "requested": typo.get("requested"),
        "chosen": typo.get("chosen"),
        "available": typo.get("available"),
        "fallback_reason": typo.get("fallback_reason"),
        "degraded": "保留模板声明字体，记录缺失并改用已装字体度量，不硬改模板字体",
        "pass": bool(typo.get("available") is False and typo.get("chosen") and typo.get("fallback_reason")),
    })

    # 4) 母版字节被改：verify 结构化失败，edit_page 拒绝且目标 deck SHA 不变；record/make_result 传播 MASTER_MODIFIED
    w = _copy_work(work, out / "master_bytes_modified")
    deck = w / "deck.pptx"
    tampered = w / "deck_master_tampered.pptx"
    _tamper_theme_bytes(deck, tampered)
    sha0 = common.sha256_file(tampered)
    verify_payload = deck_state.verify(tampered, w)
    sha_after_verify = common.sha256_file(tampered)
    edit_payload = edit_page.apply_ops(w, [{"op": "retitle", "page": 2, "text": "母版被改应拒绝"}], pptx_path=tampered)
    sha_after_edit = common.sha256_file(tampered)
    shutil.copyfile(tampered, deck)
    record_entry = deck_state.record(w, deck, "master bytes tampered")
    result_obj = make_result.build({"case_id": "master_negative", "task": "academic_deck_editor"}, w)
    write_json(w / "result_negative.json", result_obj)
    sha_after_result = common.sha256_file(deck)
    master_codes = sorted({f.get("code") for f in result_obj.get("failures") or [] if f.get("code")})
    master_pass = (
        verify_payload.get("ok") is False
        and verify_payload.get("failure_code") == "MASTER_MODIFIED"
        and verify_payload.get("master_modified") is True
        and sha0 == sha_after_verify
        and bool(edit_payload.get("rejected"))
        and edit_payload.get("rejected")[0].get("reason") == "MASTER_MODIFIED"
        and sha0 == sha_after_edit
        and record_entry.get("master_unchanged") is False
        and result_obj.get("status") == "ok"
        and "MASTER_MODIFIED" in master_codes
        and "MASTER_MODIFIED" in {f.get("code") for f in (result_obj.get("audit_failures") or [])}
        and "MASTER_MODIFIED" in {w.get("code") for w in (result_obj.get("warnings") or [])}
        and not (result_obj.get("status_detail") or {}).get("blocking_codes")
        and sha_after_edit == sha_after_result
    )
    result.append({
        "case": "MASTER_BYTES_MODIFIED",
        "command": "deck_state.verify + edit_page (reject) + deck_state.record + make_result",
        "verify": verify_payload,
        "edit_rejected": edit_payload.get("rejected"),
        "record": {"version": record_entry.get("version"), "master_unchanged": record_entry.get("master_unchanged")},
        "result_status": result_obj.get("status"),
        "result_failure_codes": master_codes,
        "audit_failure_codes": sorted({f.get("code") for f in (result_obj.get("audit_failures") or []) if f.get("code")}),
        "warning_codes": sorted({w.get("code") for w in (result_obj.get("warnings") or []) if w.get("code")}),
        "verification_limited": result_obj.get("verification_limited"),
        "deck_sha256_before": sha0,
        "deck_sha256_after_verify": sha_after_verify,
        "deck_sha256_after_edit_reject": sha_after_edit,
        "deck_sha256_after_result": sha_after_result,
        "sha_unchanged_on_verify": sha0 == sha_after_verify,
        "sha_unchanged_on_edit_reject": sha0 == sha_after_edit,
        "pass": bool(master_pass),
    })

    # 5) 非目标 shape 被改：篡改已记录版本的 state 快照中非标题 shape 字节，trace_check 必须拒绝隔离并给字节级失败
    w = _copy_work(work, out / "non_target_shape_changed")
    _apply_probe_edit(w, "非目标形状负例基准")
    history = common.read_json(w / "history.json")
    entry = history["versions"][-1]
    vnum = entry["version"]
    snap_path = w / ("snapshots/state_v%d.json" % vnum)
    snap = common.read_json(snap_path)
    page_row = next(p for p in snap["pages"] if p.get("index") == 2)
    changed_shape = None
    for shape in page_row.get("shapes", []):
        if shape.get("name") not in ("Title 1", "T_title"):
            changed_shape = shape
            break
    original_shape_sha = changed_shape.get("shape_sha256")
    original_text = list(changed_shape.get("text") or [])
    changed_shape["text"] = original_text + ["非目标形状被篡改"]
    changed_shape["xml_sha256"] = hashlib.sha256(
        (str(changed_shape.get("xml_sha256") or "") + ":tampered-shape-bytes").encode("utf-8")
    ).hexdigest()
    changed_shape["shape_sha256"] = common.sha256_json({
        "xml_sha256": changed_shape["xml_sha256"],
        "image_sha256": changed_shape.get("image_sha256"),
    })
    page_row["page_sha256"] = common.sha256_json({
        "shapes": page_row.get("shapes"),
        "notes": page_row.get("notes", ""),
        "layout": page_row.get("layout"),
    })
    snap["sha256"] = common.sha256_json(snap["pages"])
    write_json(snap_path, snap)
    entry["sha256"] = snap["sha256"]
    write_json(w / "history.json", history)
    deck = w / "deck.pptx"
    sha_before_trace = common.sha256_file(deck)
    trace_payload = trace_check.check(w)
    sha_after_trace = common.sha256_file(deck)
    result_obj = make_result.build({"case_id": "non_target_shape_negative", "task": "academic_deck_editor"}, w)
    write_json(w / "result_negative.json", result_obj)
    sha_after_result = common.sha256_file(deck)
    why_set = sorted({f.get("why") for f in trace_payload.get("failures") or [] if f.get("why")})
    result_codes = sorted({f.get("code") for f in result_obj.get("failures") or [] if f.get("code")})
    nontarget_pass = (
        trace_payload.get("ok") is False
        and trace_payload.get("shape_isolation_ok") is False
        and trace_payload.get("shape_bytes_unchanged_ok") is False
        and "UNEXPECTED_SHAPE_CHANGE" in why_set
        and "UNEXPECTED_SHAPE_BYTES_CHANGE" in why_set
        and result_obj.get("status") == "ok"
        and "EDIT_TRACE_FAILED" in result_codes
        and "EDIT_TRACE_FAILED" in {f.get("code") for f in (result_obj.get("audit_failures") or [])}
        and "EDIT_TRACE_FAILED" in {w.get("code") for w in (result_obj.get("warnings") or [])}
        and not (result_obj.get("status_detail") or {}).get("blocking_codes")
        and (result_obj.get("edit_trace") or {}).get("shape_isolation_ok") is False
        and sha_before_trace == sha_after_trace == sha_after_result
    )
    result.append({
        "case": "NON_TARGET_SHAPE_CHANGED",
        "command": "trace_check.py + make_result.py (state snapshot non-target shape bytes tampered)",
        "version": vnum,
        "target_page": 2,
        "tampered_shape": changed_shape.get("name"),
        "original_shape_sha256": original_shape_sha,
        "tampered_shape_sha256": changed_shape.get("shape_sha256"),
        "trace_ok": trace_payload.get("ok"),
        "shape_isolation_ok": trace_payload.get("shape_isolation_ok"),
        "shape_bytes_unchanged_ok": trace_payload.get("shape_bytes_unchanged_ok"),
        "failure_whys": why_set,
        "result_status": result_obj.get("status"),
        "result_failure_codes": result_codes,
        "audit_failure_codes": sorted({f.get("code") for f in (result_obj.get("audit_failures") or []) if f.get("code")}),
        "warning_codes": sorted({w.get("code") for w in (result_obj.get("warnings") or []) if w.get("code")}),
        "deck_sha256_before": sha_before_trace,
        "deck_sha256_after_trace": sha_after_trace,
        "deck_sha256_after_result": sha_after_result,
        "pass": bool(nontarget_pass),
    })

    # 6) 历史 parent 错误：写坏 history parent 指针后 make_result 必须报 HISTORY_PARENT_MISMATCH 且不改 deck
    w = _copy_work(work, out / "history_parent_wrong")
    _apply_probe_edit(w, "父链负例基准")
    history = common.read_json(w / "history.json")
    bad_version = history["versions"][-1]["version"]
    history["versions"][-1]["parent"] = 99
    write_json(w / "history.json", history)
    deck = w / "deck.pptx"
    sha_before = common.sha256_file(deck)
    result_obj = make_result.build({"case_id": "history_parent_negative", "task": "academic_deck_editor"}, w)
    write_json(w / "result_negative.json", result_obj)
    sha_after = common.sha256_file(deck)
    audit = result_obj.get("history_audit") or {}
    parent_codes = sorted({f.get("code") for f in result_obj.get("failures") or [] if f.get("code")})
    parent_pass = (
        audit.get("parent_chain_ok") is False
        and audit.get("chain_ok") is False
        and bool(audit.get("parent_errors"))
        and audit["parent_errors"][0].get("version") == bad_version
        and audit["parent_errors"][0].get("actual_parent") == 99
        and result_obj.get("status") == "ok"
        and "HISTORY_PARENT_MISMATCH" in parent_codes
        and "HISTORY_PARENT_MISMATCH" in {f.get("code") for f in (result_obj.get("audit_failures") or [])}
        and "HISTORY_PARENT_MISMATCH" in {w.get("code") for w in (result_obj.get("warnings") or [])}
        and "HISTORY_PARENT_MISMATCH" in (result_obj.get("limits") or [])
        and not (result_obj.get("status_detail") or {}).get("blocking_codes")
        and sha_before == sha_after
    )
    result.append({
        "case": "HISTORY_PARENT_MISMATCH",
        "command": "make_result.py (history parent pointer corrupted)",
        "version": bad_version,
        "parent_errors": audit.get("parent_errors"),
        "history_chain_ok": audit.get("chain_ok"),
        "result_status": result_obj.get("status"),
        "result_failure_codes": parent_codes,
        "audit_failure_codes": sorted({f.get("code") for f in (result_obj.get("audit_failures") or []) if f.get("code")}),
        "warning_codes": sorted({w.get("code") for w in (result_obj.get("warnings") or []) if w.get("code")}),
        "deck_sha256_before": sha_before,
        "deck_sha256_after": sha_after,
        "pass": bool(parent_pass),
    })

    # 7) 缺 Poppler：受控 DECK_TOOL_PATH 只放 soffice，不放 pdftoppm/pdftotext/pdfinfo
    w = _copy_work(work, out / "missing_poppler")
    deck = w / "deck.pptx"
    sha_before = common.sha256_file(deck)
    tool_dir = _tool_dir(w, ["soffice"])
    env = _controlled_env(tool_dir)
    for stale in ("deck.pdf", "preview.png", "export_verify.json"):
        p = w / stale
        if p.exists():
            p.unlink()
    verify_payload = _run_with_env(env, lambda: export_verify.verify(w, deck, w / "deck.pdf"))
    result_obj = _run_with_env(
        env,
        lambda: make_result.build({"case_id": "missing_poppler_negative", "task": "academic_deck_editor"}, w),
    )
    write_json(w / "result_negative.json", result_obj)
    sha_after = common.sha256_file(deck)
    poppler_codes = sorted({f.get("code") for f in result_obj.get("failures") or [] if f.get("code")})
    poppler_pass = (
        verify_payload.get("ok") is False
        and verify_payload.get("failure_code") == "POPPLER_MISSING"
        and "POPPLER_MISSING" in (verify_payload.get("dependency_failures") or [])
        and (verify_payload.get("dependencies") or {}).get("poppler", {}).get("available") is False
        and result_obj.get("status") == "ok"
        and "POPPLER_MISSING" in poppler_codes
        and "POPPLER_MISSING" in {w.get("code") for w in (result_obj.get("warnings") or [])}
        and "POPPLER_MISSING" in ((result_obj.get("verification_limited") or {}).get("reasons") or [])
        and "POPPLER_MISSING" in (result_obj.get("limits") or [])
        and result_obj.get("pdf_path") == "not_generated"
        and result_obj.get("pdf_page_count") == 0
        and result_obj.get("export_unverified") is True
        and not (result_obj.get("status_detail") or {}).get("blocking_codes")
        and not (w / "deck.pdf").exists()
        and sha_before == sha_after
    )
    result.append({
        "case": "POPPLER_MISSING",
        "command": "export_verify.py + make_result.py with DECK_TOOL_PATH containing only soffice",
        "controlled_tool_path": str(tool_dir),
        "controlled_tools": sorted(p.name for p in tool_dir.iterdir()),
        "verify_failure_code": verify_payload.get("failure_code"),
        "verify_ok": verify_payload.get("ok"),
        "dependency_failures": verify_payload.get("dependency_failures"),
        "dependencies": verify_payload.get("dependencies"),
        "result_status": result_obj.get("status"),
        "result_failure_codes": poppler_codes,
        "warning_codes": sorted({w.get("code") for w in (result_obj.get("warnings") or []) if w.get("code")}),
        "verification_limited": result_obj.get("verification_limited"),
        "limits": result_obj.get("limits"),
        "pdf_path": result_obj.get("pdf_path"),
        "pdf_page_count": result_obj.get("pdf_page_count"),
        "deck_sha256_before": sha_before,
        "deck_sha256_after": sha_after,
        "pass": bool(poppler_pass),
    })

    # 8) 缺 LibreOffice：受控 DECK_TOOL_PATH 只放 Poppler 工具，不放 soffice/libreoffice/office-renderer
    w = _copy_work(work, out / "missing_libreoffice")
    deck = w / "deck.pptx"
    sha_before = common.sha256_file(deck)
    tool_dir = _tool_dir(w, ["pdftoppm", "pdftotext", "pdfinfo"])
    env = _controlled_env(tool_dir)
    for stale in ("deck.pdf", "preview.png", "export_verify.json"):
        p = w / stale
        if p.exists():
            p.unlink()
    verify_payload = _run_with_env(env, lambda: export_verify.verify(w, deck, w / "deck.pdf"))
    result_obj = _run_with_env(
        env,
        lambda: make_result.build({"case_id": "missing_libreoffice_negative", "task": "academic_deck_editor"}, w),
    )
    write_json(w / "result_negative.json", result_obj)
    sha_after = common.sha256_file(deck)
    lo_codes = sorted({f.get("code") for f in result_obj.get("failures") or [] if f.get("code")})
    lo_pass = (
        verify_payload.get("ok") is False
        and verify_payload.get("failure_code") == "LIBREOFFICE_MISSING"
        and "LIBREOFFICE_MISSING" in (verify_payload.get("dependency_failures") or [])
        and (verify_payload.get("dependencies") or {}).get("libreoffice", {}).get("available") is False
        and result_obj.get("status") == "ok"
        and "LIBREOFFICE_MISSING" in lo_codes
        and "LIBREOFFICE_MISSING" in {w.get("code") for w in (result_obj.get("warnings") or [])}
        and "LIBREOFFICE_MISSING" in ((result_obj.get("verification_limited") or {}).get("reasons") or [])
        and "LIBREOFFICE_MISSING" in (result_obj.get("limits") or [])
        and result_obj.get("pdf_path") == "not_generated"
        and result_obj.get("pdf_page_count") == 0
        and result_obj.get("export_unverified") is True
        and not (result_obj.get("status_detail") or {}).get("blocking_codes")
        and not (w / "deck.pdf").exists()
        and sha_before == sha_after
    )
    result.append({
        "case": "LIBREOFFICE_MISSING",
        "command": "export_verify.py + make_result.py with DECK_TOOL_PATH containing only poppler tools",
        "controlled_tool_path": str(tool_dir),
        "controlled_tools": sorted(p.name for p in tool_dir.iterdir()),
        "verify_failure_code": verify_payload.get("failure_code"),
        "verify_ok": verify_payload.get("ok"),
        "dependency_failures": verify_payload.get("dependency_failures"),
        "dependencies": verify_payload.get("dependencies"),
        "result_status": result_obj.get("status"),
        "result_failure_codes": lo_codes,
        "warning_codes": sorted({w.get("code") for w in (result_obj.get("warnings") or []) if w.get("code")}),
        "verification_limited": result_obj.get("verification_limited"),
        "limits": result_obj.get("limits"),
        "pdf_path": result_obj.get("pdf_path"),
        "pdf_page_count": result_obj.get("pdf_page_count"),
        "deck_sha256_before": sha_before,
        "deck_sha256_after": sha_after,
        "pass": bool(lo_pass),
    })

    out_json = out / "failure_branches.json"
    write_json(out_json, result)
    try:
        out_display = out_json.relative_to(ROOT).as_posix()
    except ValueError:
        out_display = str(out_json)
    print(json.dumps({"out": out_display, "cases": len(result), "pass": all(r["pass"] for r in result)}, ensure_ascii=False))
    return 0 if all(r["pass"] for r in result) else 1


if __name__ == "__main__":
    sys.exit(main())
