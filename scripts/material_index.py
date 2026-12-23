"""第一步：解析研究材料，建立可回溯的材料索引 paper_index.json。

用法：
    python scripts/paper_index.py --case case.json --work work
参数：
    --case   输入 case.json（含 paper 路径与 output_contract）
    --work   工作目录，索引写 work/paper_index.json，图件写 work/assets/
    --dpi    图件裁剪渲染分辨率，默认 200
返回：
    stdout 一行 JSON 摘要 {ok, sections, figures, tables, equations, layout, out}
    paper_index.json 结构见 references/evidence-spec.md
退出码：
    0 正常；2 加密或无法解析（索引仍写出，failures 记录原因）
"""

from __future__ import annotations

import argparse
import io
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
from common import find_numbers, norm_space, normalize_number, sha256_file, split_sentences, write_json

try:
    import pymupdf as _native_pymupdf
except ImportError:
    try:
        import fitz as _native_pymupdf
    except ImportError:
        _native_pymupdf = None
pymupdf = _native_pymupdf

SECTION_WORDS = (
    "摘要|abstract|关键词|keywords|引言|前言|绪论|introduction|背景|background|"
    "相关工作|related work|方法|methods?|材料与方法|materials and methods|"
    "实验|experiments?|结果|results?|讨论|discussions?|结论|conclusions?|"
    "局限|limitations?|展望|future work|参考文献|references|致谢|acknowledg"
)

CAP_FIG_RE = re.compile(r"^\s*(?:图|Figure|Fig\.?)\s*([0-9]+(?:[.\-][0-9]+)?)\s*[：:.、]?\s*(.*)$", re.I)
CAP_TAB_RE = re.compile(r"^\s*(?:表|Table)\s*([0-9]+(?:[.\-][0-9]+)?)\s*[：:.、]?\s*(.*)$", re.I)
NUM_HEAD_RE = re.compile(r"^\s*(\d+(?:\.\d+){0,2})[\s、.]*(\S.{0,48})$")
EQ_NO_RE = re.compile(r"\(\s*(\d{1,3})\s*\)\s*$")


def is_cjk(ch):
    return bool(ch) and ord(ch) > 0x2E80


def smart_append(text, piece):
    """按行拼接正文：中文之间不加空格，英文之间加一个空格，避免断行留下空格噪声。"""
    piece = (piece or "").strip()
    if not piece:
        return text
    if not text:
        return piece
    if is_cjk(text[-1]) or is_cjk(piece[0]):
        return text + piece
    return text + " " + piece


def join_parts(lines):
    text = ""
    for line in lines:
        text = smart_append(text, line["text"])
    return text


def line_objects(page):
    out = []
    data = page.get_text("dict")
    for block in data.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            spans = [s for s in line.get("spans", []) if s.get("text", "").strip()]
            if not spans:
                continue
            text = norm_space("".join(s["text"] for s in spans))
            if not text:
                continue
            size = max(round(s["size"] * 2) / 2 for s in spans)
            font = spans[0].get("font", "")
            bold = ("bold" in font.lower()) or bool(spans[0].get("flags", 0) & 16)
            max_size = max((s.get("size", size) for s in spans), default=size)
            main_origins = [
                float((sp.get("origin") or (0, 0))[1] or 0.0)
                for sp in spans if float(sp.get("size", max_size) or max_size) >= max_size * 0.9
            ]
            main_origin = max(main_origins) if main_origins else max((s.get("origin", (0, 0))[1] for s in spans), default=0.0)
            sup_n = sub_n = 0
            script_texts = []
            for sp in spans:
                sp_size = float(sp.get("size", max_size) or max_size)
                origin_y = float((sp.get("origin") or (0, 0))[1] or 0.0)
                is_sup = bool(int(sp.get("flags", 0) or 0) & 1)
                is_sub = (sp_size <= max_size * 0.88 and origin_y > main_origin + 0.5 and not is_sup)
                if is_sup or is_sub:
                    if is_sup:
                        sup_n += 1
                    else:
                        sub_n += 1
                    script_texts.append(sp.get("text", ""))
            out.append(
                {
                    "text": text,
                    "size": size,
                    "bold": bold,
                    "bbox": [round(v, 2) for v in line["bbox"]],
                    "page": page.number + 1,
                    "font": font,
                    "superscript": sup_n,
                    "subscript": sub_n,
                    "script_text": "".join(script_texts),
                }
            )
    out.sort(key=lambda l: (round(l["bbox"][1], 1), l["bbox"][0]))
    return out


def body_size(lines):
    weight = {}
    for line in lines:
        weight[line["size"]] = weight.get(line["size"], 0) + len(line["text"])
    if not weight:
        return 10.0
    return max(weight.items(), key=lambda kv: kv[1])[0]


def is_heading(line, base):
    text = line["text"]
    if len(text) > 90:
        return False
    # 带句读的行是正文；字号明显更大时才算标题
    if ("。" in text or "，" in text) and line["size"] < base * 1.25:
        return False
    stripped = text.rstrip("。：:.")
    if line["size"] >= base * 1.12 and len(stripped) <= 60:
        return True
    if line["bold"] and line["size"] >= base and len(stripped) <= 40:
        return True
    lowered = stripped.lower()
    if len(stripped) <= 30 and re.search(r"^(%s)$" % SECTION_WORDS, lowered):
        return True
    m = NUM_HEAD_RE.match(stripped)
    if not m:
        return False
    number, tail = m.group(1), m.group(2).strip()
    if "。" in tail or "，" in tail or "；" in tail:
        return False
    if len(tail) > 26 or not tail:
        return False
    if re.match(r"^([A-Za-z%°℃]|eV|mg|mL|min|mm|kg)", tail):
        return False
    levels = number.count(".") + 1
    if levels > 3:
        return False
    if levels >= 2 and line["size"] < base * 1.05 and not line["bold"]:
        return False
    if line["size"] < base * 0.98:
        return False
    return True


def heading_number(text):
    m = NUM_HEAD_RE.match(text.strip())
    if m:
        return m.group(1)
    return ""


def detect_layout(lines, page_width):
    if not lines:
        return "empty"
    xs = sorted({round(l["bbox"][0] / 20) * 20 for l in lines})
    left = [x for x in xs if x < page_width * 0.45]
    right = [x for x in xs if x > page_width * 0.55]
    if len(left) >= 2 and len(right) >= 2:
        mid = [l for l in lines if page_width * 0.45 <= l["bbox"][0] <= page_width * 0.55]
        if len(mid) <= max(2, len(lines) * 0.15):
            return "two_column"
    return "single_column"


def nonwhite_ratio(page, clip):
    pix = page.get_pixmap(clip=clip, dpi=72)
    data = pix.samples
    if not data:
        return 0.0
    dark = 0
    total = 0
    step = max(1, len(data) // 40000)
    for i in range(0, len(data) - 3, 4 * step):
        total += 1
        if data[i] < 245 or data[i + 1] < 245 or data[i + 2] < 245:
            dark += 1
    return dark / total if total else 0.0


def crop_asset(page, rect, assets_dir, name, dpi):
    rect = pymupdf.Rect(rect) & page.rect
    if rect.is_empty or rect.height < 8 or rect.width < 8:
        return None
    doc = getattr(page, "doc", None)
    if doc is not None and getattr(doc, "renderer_available", True) is False:
        return None
    try:
        if nonwhite_ratio(page, rect) < 0.004:
            return None
        pix = page.get_pixmap(clip=rect, dpi=dpi)
    except Exception:
        return None
    path = assets_dir / name
    pix.save(str(path))
    return path


def embedded_image_asset(doc, page, rect, assets_dir, name):
    try:
        target = pymupdf.Rect(rect)
        best = None
        for img in page.get_images(full=True):
            xref = img[0]
            try:
                data = doc.extract_image(xref)
                rects = page.get_image_rects(xref)
            except Exception:
                continue
            if not data or not data.get("image"):
                continue
            for ir in rects:
                rr = pymupdf.Rect(ir)
                inter = rr & target
                if inter.is_empty or inter.get_area() < 400:
                    continue
                area = inter.get_area()
                if best is None or area > best[0]:
                    best = (area, data)
        if best is not None:
            data = best[1]
            ext = (data.get("ext") or "png").lower()
            path = assets_dir / (name.rsplit(".", 1)[0] + "." + ext)
            path.write_bytes(data["image"])
            return path
    except Exception:
        return None
    return None



def _dedup_vals(vals, tol=1.5):
    out = []
    for v in sorted(vals):
        if not out or abs(v - out[-1]) > tol:
            out.append(v)
    return out


def extract_table_grid(page, lines, caption_line, base):
    """从表格绘制网格或行聚类恢复表格单元格，返回 grid_rows/columns/rows/grid_bbox。"""
    cap = pymupdf.Rect(caption_line["bbox"])
    drawings = page.get_drawings()
    raw_rects = []
    for d in drawings:
        r = d.get("rect")
        if r is None:
            continue
        r = pymupdf.Rect(r)
        if r.is_empty and r.width < 0.5 and r.height < 0.5:
            continue
        if r.y0 < cap.y1 - 12 or r.y0 > cap.y1 + 300:
            continue
        if r.y1 > page.rect.y1 - 10:
            continue
        if max(r.width, r.height) < 6:
            continue
        raw_rects.append(r)
    # 先找表头下方最近的一组等距横线（行边界），避免把表下方坐标图/示意图的
    # 轴线、柱形一起并进表格 bbox 造成“缺边=合并单元格”的误判。
    h_candidates = sorted([r for r in raw_rects if r.height <= 1.5 and r.width >= 20], key=lambda r: (r.y0 + r.y1) / 2)
    h_clusters = []
    for r in h_candidates:
        yc = (r.y0 + r.y1) / 2
        if h_clusters and yc - h_clusters[-1][-1][1] <= 40:
            h_clusters[-1].append((yc, yc, r))
        else:
            h_clusters.append([(yc, yc, r)])
    # 取横线数量最多（并列取最靠上）的簇作为表格网格
    chosen = None
    if h_clusters:
        chosen = sorted(h_clusters, key=lambda cl: (-len(cl), cl[0][0]))[0]
    band = []
    if chosen and len(chosen) >= 2:
        hs = [item[2] for item in chosen]
        gy0 = min(r.y0 for r in hs) - 2
        gy1 = max(r.y1 for r in hs) + 2
        gx0 = min(r.x0 for r in hs) - 4
        gx1 = max(r.x1 for r in hs) + 4
        for r in raw_rects:
            if r in hs:
                band.append(r)
            elif r.width <= 1.5 and r.height >= 8 and r.y0 <= gy1 and r.y1 >= gy0 and gx0 <= r.x0 <= gx1:
                band.append(r)
    grid_bbox = None
    row_ys, col_xs = [], []
    unsupported_reasons = []
    h_lines_by_row = {}
    v_lines_by_col = {}
    if band:
        # PyMuPDF 的零高首矩形用 |= 不会扩展 union；这里显式取四边极值。
        u = pymupdf.Rect(band[0])
        for r in band[1:]:
            u = pymupdf.Rect(min(u.x0, r.x0), min(u.y0, r.y0), max(u.x1, r.x1), max(u.y1, r.y1))
        if u.width >= 40 and u.height >= 12:
            grid_bbox = u
            for r in band:
                if r.width <= 1.5 and r.height >= 8:
                    x = round((r.x0 + r.x1) / 2, 1)
                    col_xs.append(x)
                    v_lines_by_col.setdefault(x, []).append(r)
                if r.height <= 1.5 and r.width >= 8:
                    y = round((r.y0 + r.y1) / 2, 1)
                    row_ys.append(y)
                    h_lines_by_row.setdefault(y, []).append(r)
            col_xs = _dedup_vals(col_xs, 2.0)
            row_ys = _dedup_vals(row_ys, 2.0)

    grid_rows = []
    raw_row_counts = []
    if grid_bbox is not None and len(col_xs) >= 2 and len(row_ys) >= 2:
        nrow, ncol = len(row_ys) - 1, len(col_xs) - 1
        # 合并单元格会让某条内部横/竖边界中断：同一条边界上的线段总覆盖长度
        # 明显小于整个网格宽/高；单条整宽/整高线段是正常无合并网格，不能按段数误判。
        for y, segs in h_lines_by_row.items():
            if grid_bbox.y0 - 2 <= y <= grid_bbox.y1 + 2:
                cover = sum(max(0.0, r.width) for r in segs)
                if cover < grid_bbox.width - 4:
                    if "MERGED_CELL_OR_EMPTY_SPAN" not in unsupported_reasons:
                        unsupported_reasons.append("MERGED_CELL_OR_EMPTY_SPAN")
        for x, segs in v_lines_by_col.items():
            if grid_bbox.x0 - 2 <= x <= grid_bbox.x1 + 2:
                cover = sum(max(0.0, r.height) for r in segs)
                if cover < grid_bbox.height - 4:
                    if "MERGED_CELL_OR_EMPTY_SPAN" not in unsupported_reasons:
                        unsupported_reasons.append("MERGED_CELL_OR_EMPTY_SPAN")
        cells = [[[] for _ in range(ncol)] for _ in range(nrow)]
        for l in lines:
            r = pymupdf.Rect(l["bbox"])
            cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
            if not (grid_bbox.x0 - 2 <= cx <= grid_bbox.x1 + 2 and grid_bbox.y0 - 2 <= cy <= grid_bbox.y1 + 2):
                continue
            ci = next((i for i in range(ncol) if col_xs[i] - 1 <= cx <= col_xs[i + 1] + 1), None)
            ri = next((i for i in range(nrow) if row_ys[i] - 1 <= cy <= row_ys[i + 1] + 1), None)
            if ci is None or ri is None:
                continue
            cells[ri][ci].append((round(r.y0, 1), round(r.x0, 1), l["text"]))
        for row in cells:
            vals = []
            for cell in row:
                text = ""
                for _, _, t in sorted(cell):
                    text = smart_append(text, t)
                vals.append(norm_space(text))
            if any(vals):
                grid_rows.append(vals)
                raw_row_counts.append(len(vals))
                if any(not v for v in vals) and "EMPTY_CELL_OR_MERGED_SPAN" not in unsupported_reasons:
                    unsupported_reasons.append("EMPTY_CELL_OR_MERGED_SPAN")

    if len(grid_rows) < 2:
        # 无网格线或网格恢复失败：按表格下方的等宽正文行聚类成行（支持短表/不齐列/管道表）
        cand = []
        for l in lines:
            r = pymupdf.Rect(l["bbox"])
            if r.y0 < cap.y1 - 2 or r.y0 > cap.y1 + 260:
                continue
            if CAP_FIG_RE.match(l["text"]) or CAP_TAB_RE.match(l["text"]):
                continue
            if is_heading(l, base):
                continue
            if "|" in l["text"] and l["text"].count("|") >= 1:
                parts = [norm_space(x) for x in l["text"].strip().strip("|").split("|")]
                if any(parts):
                    cand.append({"y": r.y0, "x": r.x0, "pipe": parts})
                continue
            cand.append({"y": r.y0, "x": r.x0, "text": l["text"]})
        if cand:
            cand.sort(key=lambda x: (x["y"], x["x"]))
            groups = []
            for item in cand:
                if groups and abs(item["y"] - groups[-1][0]["y"]) <= 3.0:
                    groups[-1].append(item)
                else:
                    groups.append([item])
            for grp in groups:
                grp.sort(key=lambda x: x["x"])
                if all("pipe" in x for x in grp):
                    rows_part = []
                    for x in grp:
                        rows_part.extend(x["pipe"])
                    grid_rows.append(rows_part)
                else:
                    grid_rows.append([norm_space(x.get("text", "")) for x in grp if x.get("text")])
            raw_row_counts = [len(r) for r in grid_rows]
            if raw_row_counts and (len(set(raw_row_counts)) > 1):
                if "ROW_CELL_COUNT_MISMATCH_OR_MERGED_CELL" not in unsupported_reasons:
                    unsupported_reasons.append("ROW_CELL_COUNT_MISMATCH_OR_MERGED_CELL")
            # 不齐列补齐
            if grid_rows:
                maxc = max(len(r) for r in grid_rows)
                grid_rows = [r + [""] * (maxc - len(r)) for r in grid_rows]
                if any(not cell for r in grid_rows for cell in r) and "EMPTY_CELL_OR_MERGED_SPAN" not in unsupported_reasons:
                    unsupported_reasons.append("EMPTY_CELL_OR_MERGED_SPAN")
            if len(grid_rows) < 2 or max((len(r) for r in grid_rows), default=0) < 2:
                grid_rows = []

    # 多层表头：至少 3 行（表头≥2 行）且前两行都没有数字。
    if len(grid_rows) >= 3:
        if not find_numbers(" ".join(grid_rows[0])) and not find_numbers(" ".join(grid_rows[1])):
            if "MULTI_LEVEL_HEADER" not in unsupported_reasons:
                unsupported_reasons.append("MULTI_LEVEL_HEADER")
    if grid_rows and len(grid_rows) < 2:
        if "INSUFFICIENT_GRID_ROWS" not in unsupported_reasons:
            unsupported_reasons.append("INSUFFICIENT_GRID_ROWS")

    columns = grid_rows[0] if grid_rows else []
    rows = grid_rows[1:] if len(grid_rows) > 1 else []
    return {
        "grid_rows": grid_rows,
        "columns": columns,
        "rows": rows,
        "grid_bbox": [round(v, 1) for v in grid_bbox] if grid_bbox is not None else None,
        "raw_row_counts": raw_row_counts,
        "unsupported_reasons": unsupported_reasons,
    }

def collect_page(page, base):
    lines = line_objects(page)
    figures, tables, equations = [], [], []
    consumed = set()

    for idx, line in enumerate(lines):
        text = line["text"]
        mfig = CAP_FIG_RE.match(text)
        mtab = CAP_TAB_RE.match(text)
        if mfig and len(text) <= 200:
            figures.append({"number": mfig.group(1), "caption": text, "line": line, "idx": idx})
            consumed.add(idx)
        elif mtab and len(text) <= 200:
            tables.append({"number": mtab.group(1), "caption": text, "line": line, "idx": idx})
            consumed.add(idx)
        elif EQ_NO_RE.search(text) and len(text) <= 60 and re.search(r"[=≈≠<>≤≥∑∫]", text):
            equations.append({"number": EQ_NO_RE.search(text).group(1), "text": text, "line": line})
            consumed.add(idx)

    # 编号单独占一行、公式另起一行（或公式本身是位图）时，按同一水平线配对
    taken = {eq["line"]["bbox"][1] for eq in equations}
    for idx, line in enumerate(lines):
        m = re.fullmatch(r"\(\s*(\d{1,3})\s*\)", line["text"].strip())
        if not m or idx in consumed:
            continue
        y_center = (line["bbox"][1] + line["bbox"][3]) / 2
        mate = None
        for j, cand in enumerate(lines):
            if j == idx or j in consumed:
                continue
            c_center = (cand["bbox"][1] + cand["bbox"][3]) / 2
            if abs(c_center - y_center) <= 10 and cand["bbox"][2] < line["bbox"][0] and re.search(r"[=≈≠<>≤≥∑∫]", cand["text"]):
                mate = cand
                break
        if mate is not None:
            equations.append({"number": m.group(1), "text": mate["text"], "line": mate})
            consumed.add(lines.index(mate))
        else:
            equations.append({"number": m.group(1), "text": "", "line": line, "image": True})
        consumed.add(idx)
    return lines, figures, tables, equations, consumed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", default=None)
    ap.add_argument("--work", default=None)
    ap.add_argument("--dpi", type=int, default=200)
    args = ap.parse_args()

    case_path = common.discover_case_path(args.case)
    work = Path(args.work).resolve() if args.work else Path("/app/work")
    try:
        work.mkdir(parents=True, exist_ok=True)
    except Exception:
        work = Path.cwd() / "work"
        work.mkdir(parents=True, exist_ok=True)
    assets = work / "assets"
    assets.mkdir(parents=True, exist_ok=True)
    index = {
        "paper": {
            "path": "",
            "sha256": None,
            "pages": 0,
            "encrypted": False,
            "title_guess": "",
            "layout": "unknown",
        },
        "sections": [],
        "figures": [],
        "tables": [],
        "equations": [],
        "anchors": {},
        "scripts": [],
        "failures": [],
        "limits": [],
    }
    if case_path is None:
        index["failures"].append({"code": "CASE_NOT_FOUND", "detail": "未提供 --case，且 /input/case.json 与 /input/input/case.json 均不存在"})
        write_json(work / "paper_index.json", index)
        print('{"ok": false, "reason": "CASE_NOT_FOUND"}')
        return 2
    args.case = str(case_path)
    case = common.load_case(args.case)
    case_dir = Path(args.case).resolve().parent
    try:
        paper_path = common.resolve_paper_input(case, case_dir)
    except common.InputResolutionError as exc:
        index["failures"].append({"code": exc.code, "detail": exc.detail, "candidates": exc.candidates})
        write_json(work / "paper_index.json", index)
        print(json.dumps({"ok": False, "reason": exc.code, "candidates": exc.candidates}, ensure_ascii=False))
        return 2
    index["paper"]["path"] = str(paper_path)
    index["paper"]["sha256"] = sha256_file(paper_path) if paper_path.exists() else None
    try:
        doc = common.PdfCompat.open(str(paper_path), case_dir=case_dir)
    except common.PdfBackendError as exc:
        code = exc.code if exc.code in ("PDF_LIB_MISSING", "INDEX_FAILED") else "INDEX_FAILED"
        index["failures"].append({"code": code, "detail": exc.detail})
        write_json(work / "paper_index.json", index)
        print(json.dumps({"ok": False, "reason": code, "detail": exc.detail}, ensure_ascii=False))
        return 2
    except Exception as exc:
        index["failures"].append({"code": "INDEX_FAILED", "detail": "PDF 打开失败：%s" % exc})
        write_json(work / "paper_index.json", index)
        print('{"ok": false, "reason": "INDEX_FAILED"}')
        return 2
    if getattr(doc, "_r8_backend", None) != "pymupdf":
        globals()["pymupdf"] = common.PdfCompat
    index["paper"]["backend"] = getattr(doc, "backend_detail", {"backend": "pymupdf"})
    index["paper"]["pages"] = doc.page_count
    if getattr(doc, "needs_pass", False):
        index["paper"]["encrypted"] = True
        password = case.get("paper_password") or ""
        if not password or not doc.authenticate(password):
            index["failures"].append(
                {"code": "PDF_ENCRYPTED", "detail": "PDF 需要密码，未提供有效 paper_password"}
            )
            write_json(work / "paper_index.json", index)
            print('{"ok": false, "reason": "PDF_ENCRYPTED", "pages": %d}' % doc.page_count)
            return 2
    if not getattr(doc, "renderer_available", True):
        if "NO_PAGE_RENDERER:pdf_images_only" not in index["limits"]:
            index["limits"].append("NO_PAGE_RENDERER:pdf_images_only")

    all_lines = []
    per_page = {}
    for page in doc:
        lines = line_objects(page)
        per_page[page.number + 1] = lines
        all_lines.extend(lines)

    total_text = norm_space(" ".join(l["text"] for l in all_lines))
    if len(total_text) < 20:
        index["failures"].append({"code": "PDF_NO_TEXT", "detail": "PDF 文本层为空或不足 20 字符（扫描件/图片型 PDF），未做 OCR"})
        index["limits"].append("PDF_NO_TEXT:NO_OCR")
        write_json(work / "paper_index.json", index)
        print('{"ok": false, "reason": "PDF_NO_TEXT", "pages": %d}' % doc.page_count)
        return 2

    for l in all_lines:
        sup_n = int(l.get("superscript") or 0)
        sub_n = int(l.get("subscript") or 0)
        if sup_n or sub_n:
            index["scripts"].append({
                "page": l["page"], "text": l["text"], "superscript": sup_n,
                "subscript": sub_n, "script_text": l.get("script_text", ""),
            })
    if index["scripts"]:
        index["limits"].append("SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT:%d" % len(index["scripts"]))

    base = body_size(all_lines)
    index["paper"]["body_size"] = base
    index["paper"]["layout"] = detect_layout(
        [l for l in per_page.get(1, []) if abs(l["size"] - base) < 0.6], doc[0].rect.width
    )

    # 首页页眉区：大字号标题与作者行，不参与章节识别
    front_idx = set()
    title_parts = []
    for idx, line in enumerate(per_page.get(1, [])):
        if line["bbox"][1] < 160 and line["size"] >= base * 1.4:
            front_idx.add(idx)
            title_parts.append(line["text"])
        elif line["bbox"][1] < 210 and line["size"] < base * 1.0:
            front_idx.add(idx)
    index["paper"]["title_guess"] = norm_space("".join(title_parts)) if title_parts else ""

    # 章节树：按阅读顺序把标题之间的正文归到该节
    section = None
    counters = {"fig": 0, "tab": 0, "eq": 0}
    for pno in range(1, doc.page_count + 1):
        page = doc[pno - 1]
        page_renderer_ok = getattr(getattr(page, "doc", None), "renderer_available", True)
        lines, figs, tabs, eqs, consumed = collect_page(page, base)
        if pno == 1:
            consumed = set(consumed) | front_idx

        # 表格单元格：从绘制网格或行聚类恢复，并从正文中排除，避免污染章节/截断区域
        table_grids = []
        table_boxes = []
        for item in tabs:
            grid = extract_table_grid(page, lines, item["line"], base)
            table_grids.append(grid)
            if grid.get("grid_bbox"):
                table_boxes.append(pymupdf.Rect(grid["grid_bbox"]))

        def in_table_box(l):
            r = pymupdf.Rect(l["bbox"])
            cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
            for bx in table_boxes:
                if bx.x0 - 2 <= cx <= bx.x1 + 2 and bx.y0 - 2 <= cy <= bx.y1 + 2:
                    return True
            return False

        # 正文行：排除图注、表注、图内标签与表格单元格（字号明显偏小）
        body = [
            l
            for l in lines
            if l["size"] >= base * 0.88 and not CAP_FIG_RE.match(l["text"]) and not CAP_TAB_RE.match(l["text"])
            and not in_table_box(l)
        ]

        for item in figs:
            counters["fig"] += 1
            aid = "fig:%s" % item["number"].replace(".", "-")
            line = item["line"]
            top_limit = page.rect.y0 + 24
            region_top = max(top_limit, line["bbox"][1] - 330)
            prev = [l for l in body if l["bbox"][3] <= line["bbox"][1] - 2]
            if prev:
                region_top = max(top_limit, max(l["bbox"][3] for l in prev) + 4)
            rect = (page.rect.x0 + 30, region_top, page.rect.x1 - 30, line["bbox"][1] - 3)
            page_renderer_ok = getattr(getattr(page, "doc", None), "renderer_available", True)
            asset = crop_asset(page, rect, assets, "%s_p%d.png" % (aid.replace(":", "_"), pno), args.dpi)
            drawings = page.get_drawings()
            drawing_hits = 0
            r = pymupdf.Rect(rect)
            for d in drawings:
                if d.get("rect") is not None and not pymupdf.Rect(d["rect"]).is_empty:
                    if pymupdf.Rect(d["rect"]).intersects(r):
                        drawing_hits += 1
            image_hits = 0
            for img in page.get_images(full=True):
                for ir in page.get_image_rects(img[0]):
                    if pymupdf.Rect(ir).intersects(r):
                        image_hits += 1
            asset_status = "ok"
            if asset is None:
                if not page_renderer_ok:
                    kind, extract, note = "unavailable", "none", "文本后端可用但页面渲染/图像裁剪工具不可用；保留题注与来源页锚点，不生成假图"
                    asset_status = "unavailable_no_renderer"
                    if "FIGURES_UNAVAILABLE_NO_RENDERER" not in index["limits"]:
                        index["limits"].append("FIGURES_UNAVAILABLE_NO_RENDERER")
                else:
                    kind, extract, note = "missing", "none", "裁剪区域近乎空白，判为图缺失"
                    index["failures"].append({"code": "FIG_EXTRACT_FAILED", "detail": "%s 第%d页" % (aid, pno)})
            else:
                kind = "raster" if image_hits and not drawing_hits else ("vector" if drawing_hits else "mixed")
                extract, note = "page_clip", "按图注上方区域裁剪渲染，未重绘"
            index["figures"].append(
                {
                    "id": aid,
                    "number": item["number"],
                    "caption": item["caption"],
                    "page": pno,
                    "bbox": [round(v, 1) for v in line["bbox"]],
                    "asset": common.rel_posix(asset, work) if asset else None,
                    "asset_sha256": sha256_file(asset) if asset else None,
                    "asset_status": asset_status,
                    "kind": kind,
                    "extract": extract,
                    "note": note,
                    "context": join_parts(prev[-4:])[:600] if prev else "",
                    "drawing_hits": drawing_hits,
                    "image_hits": image_hits,
                }
            )

        for ti, item in enumerate(tabs):
            counters["tab"] += 1
            aid = "tab:%s" % item["number"].replace(".", "-")
            line = item["line"]
            grid = table_grids[ti]
            grid_box = pymupdf.Rect(grid["grid_bbox"]) if grid.get("grid_bbox") else None
            table_bottom = grid_box.y1 if grid_box is not None else line["bbox"][3]
            body_below = [l for l in body if l["bbox"][1] > table_bottom + 2]
            context = ""
            above = [l for l in body if l["bbox"][3] <= line["bbox"][1] - 2]
            if above:
                context = join_parts(above[-4:])[:600]
            elif body_below:
                context = join_parts(body_below[:4])[:600]
            reasons = list(grid.get("unsupported_reasons") or [])
            if grid["grid_rows"]:
                region_text = "\n".join(" | ".join(r) for r in grid["grid_rows"])
                bbox = grid["grid_bbox"] or [round(v, 1) for v in line["bbox"]]
                kind = "grid" if grid_box is not None else "text_rows"
            else:
                bottom = min(page.rect.y1 - 30, table_bottom + 210)
                if body_below:
                    bottom = min(bottom, body_below[0]["bbox"][1] - 2)
                clip = pymupdf.Rect(page.rect.x0 + 30, line["bbox"][3], page.rect.x1 - 30, bottom)
                region_text = norm_space(page.get_text("text", clip=clip))
                kind = "text_region"
                bbox = [round(v, 1) for v in line["bbox"]]
            # 跨页续表：下一页顶部出现“续表”或重复本页表头。
            next_lines = per_page.get(pno + 1, [])
            if grid["grid_rows"] and next_lines:
                top_text = " ".join(l["text"] for l in next_lines if l["bbox"][1] < 300)
                head = [x for x in grid["grid_rows"][0] if norm_space(x)]
                if "续表" in top_text or re.search(r"(?:Table|表)\s*%s\s*[\(（]?\s*(?:cont|续)" % re.escape(str(item["number"])), top_text):
                    if "CROSS_PAGE_TABLE" not in reasons:
                        reasons.append("CROSS_PAGE_TABLE")
                elif head:
                    hit = sum(1 for h in head if h in top_text)
                    if hit >= max(2, len(head) - 1) and hit >= len(head) * 0.6:
                        if "CROSS_PAGE_TABLE" not in reasons:
                            reasons.append("CROSS_PAGE_TABLE")
            table_mode = "native_text"
            asset = None
            crop_bbox = None
            crop_scope = None
            crop_page_no = pno
            columns, rows, kept_grid = grid["columns"], grid["rows"], grid["grid_rows"]
            if reasons:
                table_mode = "text_unavailable"
                columns, rows, kept_grid = [], [], []
                crop_page = page
                if "CROSS_PAGE_TABLE" in reasons and pno < doc.page_count:
                    crop_page = doc[pno]
                    crop_page_no = pno + 1
                    crop_rect = pymupdf.Rect(crop_page.rect.x0 + 24, crop_page.rect.y0 + 24, crop_page.rect.x1 - 24, crop_page.rect.y1 * 0.58)
                    crop_scope = "next_page_top_region"
                elif grid_box is not None:
                    crop_rect = pymupdf.Rect(page.rect.x0 + 24, max(page.rect.y0 + 24, grid_box.y0 - 8), page.rect.x1 - 24, min(page.rect.y1 - 24, grid_box.y1 + 8))
                    crop_scope = "full_page_multi_column" if index["paper"].get("layout") == "two_column" else "table_band"
                    if crop_scope == "full_page_multi_column":
                        crop_rect = pymupdf.Rect(page.rect.x0 + 12, page.rect.y0 + 12, page.rect.x1 - 12, page.rect.y1 - 12)
                elif "IMAGE_ONLY_TABLE" in reasons:
                    crop_rect = pymupdf.Rect(page.rect.x0 + 24, line["bbox"][3] + 2, page.rect.x1 - 24, min(page.rect.y1 - 24, line["bbox"][3] + 360))
                    crop_scope = "table_region"
                else:
                    crop_rect = pymupdf.Rect(page.rect.x0 + 12, page.rect.y0 + 12, page.rect.x1 - 12, page.rect.y1 - 12)
                    crop_scope = "full_page"
                crop_rect = pymupdf.Rect(crop_rect) & crop_page.rect
                crop_bbox = [round(crop_rect.x0, 1), round(crop_rect.y0, 1), round(crop_rect.x1, 1), round(crop_rect.y1, 1)]
                base_name = "table_%s.png" % str(item["number"]).replace(".", "-")
                if (assets / base_name).exists():
                    base_name = "table_%s_p%d.png" % (str(item["number"]).replace(".", "-"), crop_page_no)
                if getattr(getattr(crop_page, "doc", None), "renderer_available", True):
                    asset = crop_asset(crop_page, crop_rect, assets, base_name, args.dpi)
                if asset is None:
                    asset = embedded_image_asset(doc, crop_page, crop_rect, assets, base_name)
                if asset is not None:
                    table_mode = "image_crop"
                    if "TABLE_CROP_AS_IMAGE" not in index["limits"]:
                        index["limits"].append("TABLE_CROP_AS_IMAGE")
                else:
                    table_mode = "text_unavailable"
                    tag = "TABLE_TEXT_UNAVAILABLE:%s" % aid
                    if tag not in index["limits"]:
                        index["limits"].append(tag)
                    if common.contract_requires_native_table(case):
                        index["failures"].append({
                            "code": "NATIVE_TABLE_REQUIRED_UNMET",
                            "detail": "契约要求原生表格，但 %s 结构无法可靠还原且图像不可用：%s" % (aid, ",".join(reasons)),
                            "table_id": aid,
                        })
                bbox = crop_bbox or bbox
            index["tables"].append(
                {
                    "id": aid,
                    "number": item["number"],
                    "caption": item["caption"],
                    "page": pno,
                    "source_page": crop_page_no,
                    "bbox": bbox,
                    "caption_bbox": [round(v, 1) for v in line["bbox"]],
                    "grid_bbox": grid["grid_bbox"],
                    "table_mode": table_mode,
                    "asset": common.rel_posix(asset, work) if asset else None,
                    "asset_sha256": sha256_file(asset) if asset else None,
                    "asset_status": "ok" if asset else ("unavailable_no_renderer" if not page_renderer_ok else "unavailable_no_image"),
                    "crop_bbox": crop_bbox,
                    "crop_scope": crop_scope,
                    "columns": columns,
                    "rows": rows,
                    "grid_rows": kept_grid,
                    "text": region_text[:1200],
                    "context": context,
                    "kind": "table" if reasons else kind,
                    "unsupported_reasons": reasons,
                    "raw_row_counts": grid.get("raw_row_counts") or [],
                }
            )
            if section is not None:
                section["text"] = smart_append(section["text"], item["caption"])

        for item in eqs:
            counters["eq"] += 1
            line = item["line"]
            index["equations"].append(
                {
                    "id": "eq:%s" % item["number"],
                    "number": item["number"],
                    "page": pno,
                    "text": item["text"],
                    "bbox": [round(v, 1) for v in line["bbox"]],
                    "kind": "image" if item.get("image") else "text",
                    "note": "公式为位图，保留编号，未重排" if item.get("image") else "",
                }
            )

        consumed_ids = {id(lines[i]) for i in consumed}
        for line in body:
            if id(line) in consumed_ids:
                continue
            if is_heading(line, base):
                num = heading_number(line["text"])
                level = num.count(".") + 1 if num else 1
                sid = "sec:%s" % (num if num else re.sub(r"\s+", "-", line["text"])[:16])
                if any(s["id"] == sid for s in index["sections"]):
                    sid = "%s-%d" % (sid, len(index["sections"]))
                section = {
                    "id": sid,
                    "level": level,
                    "number": num,
                    "title": line["text"],
                    "page": pno,
                    "text": "",
                }
                index["sections"].append(section)
            elif section is not None:
                section["text"] = smart_append(section["text"], line["text"])

    # 章节正文压缩空格，生成 anchor 表
    for sec in index["sections"]:
        sec["text"] = norm_space(sec["text"])
        sec["sentence_count"] = len(split_sentences(sec["text"]))
        sec["number_count"] = len(find_numbers(sec["text"]))
        index["anchors"][sec["id"]] = {
            "kind": "section",
            "title": sec["title"],
            "page": sec["page"],
            "text": sec["text"][:2000],
        }

    for fig in index["figures"]:
        mention = ""
        for sec in index["sections"]:
            pattern = r"(图|Figure|Fig\.?)\s*%s(?![0-9])" % re.escape(fig["number"])
            if re.search(pattern, sec["text"]):
                sents = [s for s in split_sentences(sec["text"]) if re.search(pattern, s)]
                mention = sents[0] if sents else ""
                break
        index["anchors"][fig["id"]] = {
            "kind": "figure",
            "title": "图 %s" % fig["number"],
            "page": fig["page"],
            "text": (fig["caption"] + " " + (mention or fig.get("context", ""))).strip()[:1200],
            "context": mention or fig.get("context", ""),
        }

    for tab in index["tables"]:
        index["anchors"][tab["id"]] = {
            "kind": "table",
            "title": "表 %s" % tab["number"],
            "page": tab["page"],
            "text": (tab["caption"] + " " + tab["text"] + " " + tab.get("context", ""))[:1600],
            "context": tab.get("context", ""),
        }

    for eq in index["equations"]:
        index["anchors"][eq["id"]] = {
            "kind": "equation",
            "title": "式 (%s)" % eq["number"],
            "page": eq["page"],
            "text": eq["text"],
        }

    if not index["sections"]:
        index["failures"].append({"code": "NO_SECTION", "detail": "未识别到任何章节标题，正文按页兜底"})
        for pno, lines in per_page.items():
            text = norm_space(" ".join(l["text"] for l in lines))
            index["sections"].append(
                {"id": "sec:p%d" % pno, "level": 1, "number": "", "title": "第%d页" % pno, "page": pno, "text": text}
            )
            index["anchors"]["sec:p%d" % pno] = {"kind": "section", "title": "第%d页" % pno, "page": pno, "text": text[:2000]}

    if not index["figures"] and not index["tables"]:
        index["limits"].append("论文未识别到图或表，证据页只能引用章节与数字")

    index["counts"] = {
        "sections": len(index["sections"]),
        "figures": len(index["figures"]),
        "tables": len(index["tables"]),
        "equations": len(index["equations"]),
        "missing_figures": len([f for f in index["figures"] if f["kind"] == "missing"]),
    }
    out = write_json(work / "paper_index.json", index)
    print(
        '{"ok": true, "sections": %d, "figures": %d, "tables": %d, "equations": %d, "layout": "%s", "out": "%s"}'
        % (
            index["counts"]["sections"],
            index["counts"]["figures"],
            index["counts"]["tables"],
            index["counts"]["equations"],
            index["paper"]["layout"],
            out.replace("\\", "/"),
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
