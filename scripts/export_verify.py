"""导出与比对：pptx → PDF，逐页核对页数、字体名、图片对象计数、文字边界。

用法：
    python scripts/export_verify.py --work work --pptx work/deck.pptx --pdf work/deck.pdf
返回：
    stdout 一行 JSON {ok, pages, font_substitution, image_mismatch_pages, overflow_pages}
输出：
    work/export_verify.json
退出码：
    0 一致；3 无渲染器；4 存在不一致（页数/字体/图片/边界）
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import pdf_export
from common import write_json

from pptx import Presentation


def _norm(name):
    base = re.sub(r"^[A-Z]{6}\+", "", name or "")
    base = re.sub(r"(?i)[-_, ]?(bold|italic|regular|light|oblique|mt|psmt)$", "", base)
    return re.sub(r"[-\s]", "", base).lower()


def pptx_facts(pptx_path):
    prs = Presentation(str(pptx_path))
    slide_fonts = set()
    for slide in prs.slides:
        xml = slide.part.blob.decode("utf-8", "ignore")
        for m in re.finditer(r"<a:(?:latin|ea|cs)\s+typeface=\"([^\"]+)\"", xml):
            name = m.group(1)
            if name and not name.startswith("+"):
                slide_fonts.add(name)
    theme_fonts = set()
    for part in prs.part.package.iter_parts():
        if str(part.partname).endswith("theme1.xml"):
            xml = part.blob.decode("utf-8", "ignore")
            for block in re.findall(r"<a:(?:major|minor)Font>.*?</a:(?:major|minor)Font>", xml, re.S):
                for m in re.finditer(r"<a:(?:latin|ea)\s+typeface=\"([^\"]+)\"", block):
                    name = m.group(1)
                    if name and not name.startswith("+"):
                        theme_fonts.add(name)
    fonts = sorted(slide_fonts) if slide_fonts else sorted(theme_fonts)
    pictures = []
    for slide in prs.slides:
        pictures.append(len([s for s in slide.shapes if "PICTURE" in str(s.shape_type)]))
    return {"page_count": len(prs.slides), "fonts": fonts, "pictures": pictures}


def verify(work, pptx_path, pdf_path):
    work = Path(work)
    facts = pptx_facts(pptx_path)
    ok, method, attempts = pdf_export.export_chain(Path(pptx_path).resolve(), Path(pdf_path).resolve())
    if not ok or not Path(pdf_path).exists():
        deps = pdf_export.dependency_status()
        dep_failures = []
        if not deps["libreoffice"]["available"]:
            dep_failures.append("LIBREOFFICE_MISSING")
        if not deps["poppler"]["available"]:
            dep_failures.append("POPPLER_MISSING")
        report = {
            "ok": False,
            "reason": "NO_RENDERER:%s" % method,
            "failure_code": dep_failures[0] if dep_failures else "NO_RENDERER",
            "dependency_failures": dep_failures,
            "dependencies": deps,
            "pages": 0,
            "renderer_is_stub": False,
            "real_renderer": False,
            "verification_level": "no_renderer",
            "checks": {"page_count": False, "fonts": False, "images": False, "bounds": False},
            "environment": pdf_export.environment(None, attempts),
        }
        write_json(work / "export_verify.json", report)
        return report

    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    doc = pymupdf.open(str(pdf_path))
    pdf_fonts, pdf_images, bounds_bad = set(), [], []
    for page in doc:
        for f in page.get_fonts():
            pdf_fonts.add(f[3])
        pdf_images.append(len(page.get_images(full=True)))
        rect = page.rect
        for block in page.get_text("blocks"):
            x0, y0, x1, y1 = block[:4]
            if x0 < -1 or y0 < -1 or x1 > rect.width + 1 or y1 > rect.height + 1:
                bounds_bad.append({"page": page.number + 1, "bbox": [round(v, 1) for v in (x0, y0, x1, y1)]})

    normalized = {re.sub(r"^[A-Z]{6}\+", "", f) for f in pdf_fonts}
    used = {_norm(f) for f in normalized}
    substitute = sorted({f for f in facts["fonts"] if _norm(f) not in used})
    # Linux/无商用字体环境：LibreOffice 会用度量兼容的开源字体替代（Calibri→Carlito、
    # Arial→Liberation Sans、Microsoft YaHei→Noto Sans CJK/WenQuanYi 等）。这些替代
    # 不影响版式与可读性，只记录为兼容替代，不判定导出失败；未知替换仍判失败。
    compat_aliases = {
        "calibri": ("carlito",),
        "arial": ("liberationsans",),
        "timesnewroman": ("liberationserif",),
        "cambria": ("caladea",),
        "microsoftyahei": ("notosanscjk", "notosanssc", "wenquanyizenhei", "wenquanyimicrohei"),
        "simsun": ("notoserifcjk", "notosanscjk", "wenquanyizenhei"),
        "simhei": ("notosanscjk", "wenquanyizenhei"),
    }

    def _compatible(expected):
        key = _norm(expected)
        aliases = compat_aliases.get(key, ())
        if not aliases:
            return False
        return any(any(u.startswith(a) or a in u for a in aliases) for u in used)

    compatible_sub = sorted({f for f in substitute if _compatible(f)})
    unexpected_sub = sorted({f for f in substitute if f not in compatible_sub})

    # LibreOffice 会把模板装饰/背景图渲染成 PDF 图片对象；以封面页图片数为基线扣掉。
    # 某些图片(如柱状图)还会被转成矢量绘图，get_images 看不到，故 LibreOffice 用
    # “该页是否有图片对象或矢量绘图”判定；PowerPoint 仍按图片对象精确比。
    bg = pdf_images[0] if pdf_images else 0
    image_mismatch, image_mode = [], "exact"
    if method in ("libreoffice", "office-renderer") or method.startswith("office-renderer("):
        image_mode = "vector_tolerant"
        for i in range(min(len(facts["pictures"]), doc.page_count)):
            if facts["pictures"][i] > 0 and not (pdf_images[i] > 0 or doc[i].get_drawings()):
                image_mismatch.append({"page": i + 1, "pptx": facts["pictures"][i], "pdf": pdf_images[i], "content_pdf": max(0, pdf_images[i] - bg)})
    else:
        image_mismatch = [
            {"page": i + 1, "pptx": facts["pictures"][i], "pdf": pdf_images[i], "content_pdf": max(0, pdf_images[i] - bg)}
            for i in range(min(len(facts["pictures"]), len(pdf_images)))
            if facts["pictures"][i] != max(0, pdf_images[i] - bg)
        ]

    checks = {
        "page_count": doc.page_count == facts["page_count"],
        "fonts": not unexpected_sub,
        "images": not image_mismatch,
        "bounds": not bounds_bad,
    }
    env = pdf_export.environment(method, attempts)
    renderer_is_stub = bool(
        str(method).startswith("office-renderer(fake_stub")
        or env.get("renderer_is_stub")
    )
    deps = pdf_export.dependency_status()
    dep_failures = []
    if not deps["poppler"]["available"]:
        dep_failures.append("POPPLER_MISSING")
    if not deps["libreoffice"]["available"] and str(method).startswith(("libreoffice", "soffice")):
        dep_failures.append("LIBREOFFICE_MISSING")
    preview_path = work / "preview.png"
    preview_ok = False if (renderer_is_stub or dep_failures) else pdf_export.render_preview(pdf_path, preview_path)
    if dep_failures:
        try:
            Path(pdf_path).unlink()
        except Exception:
            pass
        try:
            preview_path.unlink()
        except Exception:
            pass
        preview_ok = False
    report = {
        "ok": False if (renderer_is_stub or dep_failures) else all(checks.values()),
        "reason": (
            "RENDERER_STUB_UNVERIFIED" if renderer_is_stub else
            (dep_failures[0] if dep_failures else None)
        ),
        "failure_code": (
            "RENDERER_STUB_UNVERIFIED" if renderer_is_stub else
            (dep_failures[0] if dep_failures else None)
        ),
        "dependency_failures": dep_failures,
        "dependencies": deps,
        "renderer_produced_pdf": True,
        "method": method,
        "pages": doc.page_count,
        "renderer_is_stub": renderer_is_stub,
        "real_renderer": not renderer_is_stub,
        "verification_level": (
            "stub_unverified" if renderer_is_stub else
            ("dependency_missing" if dep_failures else "real_render")
        ),
        "checks": checks,
        "fonts_expected": facts["fonts"],
        "fonts_in_pdf": sorted(normalized),
        "font_substitution": substitute,
        "font_substitution_compatible": compatible_sub,
        "font_substitution_unexpected": unexpected_sub,
        "image_mismatch_pages": image_mismatch,
        "image_check_mode": image_mode,
        "background_images_per_page": bg,
        "overflow_pages": sorted({b["page"] for b in bounds_bad}),
        "bounds_violations": bounds_bad,
        "pdf_sha256": None if dep_failures else common.sha256_file(pdf_path),
        "preview_png": str(preview_path) if preview_ok else None,
        "preview_ok": preview_ok,
        "environment": env,
    }
    write_json(work / "export_verify.json", report)
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    ap.add_argument("--pptx", default=None)
    ap.add_argument("--pdf", default=None)
    args = ap.parse_args()
    work = Path(args.work).resolve()
    pptx = Path(args.pptx) if args.pptx else work / "deck.pptx"
    pdf = Path(args.pdf) if args.pdf else work / "deck.pdf"
    report = verify(work, pptx, pdf)
    print(
        json.dumps(
            {
                "ok": report["ok"],
                "pages": report.get("pages"),
                "reason": report.get("reason"),
                "font_substitution": report.get("font_substitution"),
                "image_mismatch_pages": report.get("image_mismatch_pages"),
                "overflow_pages": report.get("overflow_pages"),
            },
            ensure_ascii=False,
        )
    )
    if not report["ok"] and str(report.get("reason", "")).startswith("NO_RENDERER"):
        return 3
    return 0 if report["ok"] else 4


if __name__ == "__main__":
    sys.exit(main())