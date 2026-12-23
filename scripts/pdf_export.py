"""导出 PDF 并做渲染核对（页数、字体名、图片对象计数）。

用法：
    python scripts/pdf_export.py --pptx work/deck.pptx --pdf work/deck.pdf --report work/pdf_report.json
返回：
    stdout 一行 JSON {ok, method, pages, fonts, image_pages}
退出码：
    0 成功；3 无可用渲染器（PowerPoint COM 与 LibreOffice 均不可用）
说明：
    渲染器不存在时不会伪造 PDF，report 写 ok=false 与 reason，由 result.json 记 limits。
"""

from __future__ import annotations

import argparse
import json
import os
import shlex
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import write_json


def _controlled_tool_path():
    raw = os.environ.get("DECK_TOOL_PATH", "").strip()
    if not raw:
        return None
    return [part for part in raw.split(os.pathsep) if part]


def _system_fallback_disabled():
    return os.environ.get("DECK_DISABLE_SYSTEM_FALLBACKS", "").strip().lower() in ("1", "true", "yes", "on")


def _which_tool(name, known_paths=()):
    """受控依赖探测：DECK_TOOL_PATH 存在时只查该目录，便于在包内夹具稳定模拟缺依赖。"""
    controlled = _controlled_tool_path()
    if controlled is not None:
        for directory in controlled:
            candidate = Path(directory) / name
            if candidate.exists() and os.access(str(candidate), os.X_OK):
                return str(candidate)
        return None
    found = shutil.which(name)
    if found:
        return found
    if _system_fallback_disabled():
        return None
    for item in known_paths:
        if Path(item).exists():
            return item
    return None


def dependency_status():
    """记录渲染依赖实际可用性；受控 PATH 夹具不会读取宿主机兜底路径。"""
    tools = {}
    for name in ("pdftoppm", "pdftotext", "pdfinfo"):
        path = _which_tool(name)
        tools[name] = {"available": bool(path), "path": _display_arg(path) if path else None}
    poppler_ok = all(item["available"] for item in tools.values())
    soffice = _which_tool(
        "soffice",
        known_paths=(
            "/usr/bin/soffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ),
    ) or _which_tool(
        "libreoffice",
        known_paths=(
            "/usr/bin/libreoffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ),
    )
    return {
        "poppler": {"available": poppler_ok, "tools": tools},
        "libreoffice": {"available": bool(soffice), "path": _display_arg(soffice) if soffice else None},
        "controlled_tool_path": _controlled_tool_path() is not None,
        "system_fallback_disabled": _system_fallback_disabled(),
    }


def export_with_powerpoint(pptx_path, pdf_path):
    try:
        import pythoncom  # noqa: F401
        import win32com.client
    except ImportError:
        return False, "pywin32_missing"
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        app.Visible = 1
        pres = app.Presentations.Open(str(pptx_path), ReadOnly=True, WithWindow=False)
        pres.SaveAs(str(pdf_path), 32)
        pres.Close()
        return True, "powerpoint_com"
    except Exception as exc:
        return False, "powerpoint_com_failed:%s" % type(exc).__name__
    finally:
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def export_with_libreoffice(pptx_path, pdf_path):
    soffice = _which_tool(
        "soffice",
        known_paths=(
            "/usr/bin/soffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ),
    ) or _which_tool(
        "libreoffice",
        known_paths=(
            "/usr/bin/libreoffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ),
    )
    if not soffice:
        return False, "libreoffice_missing"
    last = None
    for attempt in range(3):
        profile = tempfile.mkdtemp(prefix="deck_lo_")
        try:
            subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--norestore",
                    "-env:UserInstallation=" + Path(profile).as_uri(),
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(Path(pdf_path).parent),
                    str(pptx_path),
                ],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=120,
            )
            produced = Path(pdf_path).parent / (Path(pptx_path).stem + ".pdf")
            if produced != Path(pdf_path) and produced.exists():
                produced.replace(pdf_path)
            if Path(pdf_path).exists():
                return True, "libreoffice"
        except Exception as exc:  # 并发使用同一 LibreOffice 档案时短暂失败，换独立档案重试
            last = exc
        finally:
            shutil.rmtree(profile, ignore_errors=True)
        if attempt < 2:
            time.sleep(2)
    reason = type(last).__name__ if last is not None else "NoOutput"
    return False, "libreoffice_failed:%s" % reason


def _package_root():
    return Path(__file__).resolve().parent.parent


def _package_relative(value):
    """把包内绝对路径转成包内相对路径；包外绝对路径返回 None。"""
    path = Path(str(value))
    if not path.is_absolute():
        return None
    try:
        return path.resolve().relative_to(_package_root()).as_posix()
    except ValueError:
        return None


def _display_arg(value):
    """产物里不写本机绝对路径：包内文件用相对路径，其余绝对路径只留文件名。"""
    rel = _package_relative(value)
    if rel:
        return rel
    path = Path(str(value))
    if path.is_absolute():
        return "<work>/%s" % path.name
    return str(value)


def _display_argv(argv):
    return [_display_arg(token) for token in argv]


def platform_info():
    """返回运行环境渲染器的命令、来源与是否为测试桩。

    产物必须自己说清“真机”还是“桩”：OFFICE_RENDERER 指向
    fake_office_renderer.py，或显式 OFFICE_RENDERER_STUB=1 时，
    一律记 is_stub=True，selected 写成 office-renderer(fake_stub)。
    commands 是产物展示用的相对路径；raw_commands 只用于本机执行。
    """
    raw = os.environ.get("OFFICE_RENDERER", "").strip()
    if raw:
        raw_commands = [shlex.split(raw, posix=(os.name != "nt"))]
        source = "env:OFFICE_RENDERER"
    else:
        path = _which_tool(
            "office-renderer",
            known_paths=("/usr/local/bin/office-renderer", "/opt/office-renderer/bin/office-renderer", "/usr/bin/office-renderer"),
        )
        if path:
            raw_commands = [[path]]
            source = "controlled_path" if _controlled_tool_path() is not None else ("path" if shutil.which("office-renderer") else "known_path")
        else:
            raw_commands = []
            source = "not_found"
    is_stub = os.environ.get("OFFICE_RENDERER_STUB", "").strip().lower() in ("1", "true", "yes", "on")
    stub_abs_path = None
    for argv in raw_commands:
        for token in argv:
            low = str(token).lower()
            if "fake_office_renderer" in low or "fake_office_renderer" in Path(str(token)).name.lower():
                is_stub = True
                candidate = Path(str(token))
                stub_abs_path = str(candidate.resolve()) if candidate.exists() else str(token)
                break
        if stub_abs_path:
            break
    if is_stub and not stub_abs_path and raw_commands:
        stub_abs_path = str(raw_commands[0][0])
    stub_path = _package_relative(stub_abs_path) if stub_abs_path else None
    if stub_path is None and stub_abs_path:
        stub_path = Path(stub_abs_path).name
    return {
        "commands": [_display_argv(argv) for argv in raw_commands],
        "raw_commands": raw_commands,
        "source": source,
        "is_stub": is_stub,
        "stub_path": stub_path,
        "stub_abs_path": stub_abs_path,
    }


def platform_commands():
    """运行环境资源清单里的 office-renderer；也允许用 OFFICE_RENDERER 指定 argv。"""
    return platform_info()["raw_commands"]


def export_with_platform(pptx_path, pdf_path):
    info = platform_info()
    commands = info["raw_commands"]
    method = "office-renderer(fake_stub)" if info["is_stub"] else "office-renderer"
    attempts = []
    for argv in commands:
        for args in (
            [str(pptx_path), str(pdf_path)],
            ["--input", str(pptx_path), "--output", str(pdf_path)],
            ["convert", "--input", str(pptx_path), "--output", str(pdf_path)],
        ):
            display_argv = _display_argv(argv + args)
            try:
                subprocess.run(argv + args, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=180)
            except Exception as exc:
                attempts.append({"argv": display_argv, "error": type(exc).__name__})
                continue
            if Path(pdf_path).exists():
                attempts.append({"argv": display_argv, "ok": True, "method": method, "renderer_is_stub": info["is_stub"]})
                return True, method, attempts
            attempts.append({"argv": display_argv, "error": "no_output"})
    return False, "office-renderer_missing" if not commands else "office-renderer_failed", attempts


def export_chain(pptx_path, pdf_path):
    """office-renderer → 本机 soffice → PowerPoint COM；结果带完整尝试链。"""
    attempts = []
    if platform_commands():
        ok, method, chain = export_with_platform(pptx_path, pdf_path)
        attempts.extend(chain)
        if ok:
            return True, method, attempts
    else:
        attempts.append({"stage": "office-renderer", "error": "not_found"})

    ok, method = export_with_libreoffice(pptx_path, pdf_path)
    attempts.append({"stage": "soffice", "ok": ok, "method": method})
    if ok:
        return True, method, attempts

    ok, method = export_with_powerpoint(pptx_path, pdf_path)
    attempts.append({"stage": "powerpoint_com", "ok": ok, "method": method})
    return ok, method, attempts


def environment(selected=None, attempts=None):
    info = platform_info()
    deps = dependency_status()
    soffice = deps["libreoffice"].get("path")
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401

        com_ok = True
    except ImportError:
        com_ok = False
    selected_base = (selected or "").split("(")[0]
    selected_is_stub = selected_base == "office-renderer" and info["is_stub"]
    selected_label = "office-renderer(fake_stub)" if selected_is_stub else selected
    chain = [
        {
            "stage": "office-renderer",
            "status": "simulated_stub" if info["is_stub"] else ("verified_real" if selected_base == "office-renderer" else ("available_unverified" if info["commands"] else "unavailable")),
            "source": info["source"],
        },
        {
            "stage": "soffice",
            "status": "verified_real" if selected_base in ("libreoffice", "soffice") else ("available_unverified" if soffice else "unavailable"),
        },
        {
            "stage": "powerpoint_com",
            "status": "verified_real" if selected_base == "powerpoint_com" else ("available_unverified" if com_ok else "unavailable"),
        },
    ]
    return {
        "renderer_chain": chain,
        "renderer_is_stub": bool(selected_is_stub),
        "renderer_stub_path": info["stub_path"],
        "renderer_stub_local_absolute": info["stub_abs_path"],
        "renderer_evidence": "selected renderer is a test stub; not platform real-machine proof" if selected_is_stub else "selected renderer executed locally",
        "platform_office_renderer": {
            "available": bool(info["raw_commands"]),
            "commands": info["commands"],
            "source": info["source"],
            "is_stub": info["is_stub"],
            "stub_path": info["stub_path"],
            "local_absolute": info["stub_abs_path"],
        },
        "local_soffice": {"available": bool(soffice), "path": _display_arg(soffice) if soffice else None},
        "dependencies": deps,
        "powerpoint_com": {"available": com_ok},
        "selected": selected_label,
        "selected_stage": selected_base or None,
        "attempts": attempts or [],
    }


def render_preview(pdf_path, png_path, dpi=120):
    """从最终 PDF 第一页渲染 PNG 预览；失败不伪造。"""
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    try:
        doc = pymupdf.open(str(pdf_path))
        pix = doc[0].get_pixmap(dpi=dpi, alpha=False)
        pix.save(str(png_path))
        doc.close()
        return True
    except Exception:
        return False


def analyze(pdf_path):
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    doc = pymupdf.open(str(pdf_path))
    fonts = set()
    images = []
    overflow = []
    for page in doc:
        for f in page.get_fonts():
            fonts.add(f[3])
        images.append(len(page.get_images(full=True)))
        rect = page.rect
        for block in page.get_text("blocks"):
            x0, y0, x1, y1 = block[:4]
            if x1 > rect.width + 1 or y1 > rect.height + 1 or x0 < -1 or y0 < -1:
                overflow.append({"page": page.number + 1, "bbox": [round(v, 1) for v in (x0, y0, x1, y1)]})
    return {"pages": doc.page_count, "fonts": sorted(fonts), "images_per_page": images, "overflow": overflow}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--report", default=None)
    args = ap.parse_args()

    pptx_path = Path(args.pptx).resolve()
    pdf_path = Path(args.pdf).resolve()
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        pdf_path.unlink()

    ok, method, attempts = export_chain(pptx_path, pdf_path)
    env = environment(method if ok else None, attempts)

    report_path = Path(args.report).resolve() if args.report else pdf_path.with_suffix(".report.json")
    if not ok or not pdf_path.exists():
        write_json(report_path, {"ok": False, "reason": method, "pdf": None, "method": method, "environment": env})
        print(json.dumps({"ok": False, "reason": method, "environment": env}, ensure_ascii=False))
        return 3

    info = analyze(pdf_path)
    payload = {
        "ok": True,
        "method": method,
        "pdf": str(pdf_path),
        "pages": info["pages"],
        "fonts": info["fonts"],
        "images_per_page": info["images_per_page"],
        "overflow_blocks": info["overflow"],
        "pdf_sha256": common.sha256_file(pdf_path),
        "environment": env,
    }
    write_json(report_path, payload)
    print(
        json.dumps(
            {
                "ok": True,
                "method": method,
                "pages": info["pages"],
                "fonts": info["fonts"][:6],
                "image_pages": len([i for i in info["images_per_page"] if i > 0]),
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())