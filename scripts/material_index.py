"""第一步：解析研究材料，建立可回溯的材料索引 paper_index.json。

用法：
    python scripts/paper_index.py --case case.json --work work
参数：
    --case   平台输入 case.json（含 paper 路径与 output_contract）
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
    import pymupdf
except ImportError:  # 平台环境可能只提供 pdf-text-tool
    try:
        import fitz as pymupdf
    except ImportError:
        pymupdf = None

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
            out.append(
                {
                    "text": text,
                    "size": size,
                    "bold": bold,
                    "bbox": [round(v, 2) for v in line["bbox"]],
                    "page": page.number + 1,
                    "font": font,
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
    if nonwhite_ratio(page, rect) < 0.004:
        return None
    pix = page.get_pixmap(clip=rect, dpi=dpi)
    path = assets_dir / name
    pix.save(str(path))
    return path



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
    band = []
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
        band.append(r)
    grid_bbox = None
    row_ys, col_xs = [], []
    if band:
        u = pymupdf.Rect(band[0])
        for r in band[1:]:
            u |= r
        if u.width >= 40 and u.height >= 12:
            grid_bbox = u
            for r in band:
                if r.width <= 1.5 and r.height >= 8:
                    col_xs.append((r.x0 + r.x1) / 2)
                if r.height <= 1.5 and r.width >= 8:
                    row_ys.append((r.y0 + r.y1) / 2)
            col_xs = _dedup_vals(col_xs, 2.0)
            row_ys = _dedup_vals(row_ys, 2.0)

    grid_rows = []
    if grid_bbox is not None and len(col_xs) >= 2 and len(row_ys) >= 2:
        nrow, ncol = len(row_ys) - 1, len(col_xs) - 1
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
            # 不齐列补齐
            if grid_rows:
                maxc = max(len(r) for r in grid_rows)
                grid_rows = [r + [""] * (maxc - len(r)) for r in grid_rows]
            if len(grid_rows) < 2 or max((len(r) for r in grid_rows), default=0) < 2:
                grid_rows = []

    columns = grid_rows[0] if grid_rows else []
    rows = grid_rows[1:] if len(grid_rows) > 1 else []
    return {
        "grid_rows": grid_rows,
        "columns": columns,
        "rows": rows,
        "grid_bbox": [round(v, 1) for v in grid_bbox] if grid_bbox is not None else None,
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
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--dpi", type=int, default=200)
    args = ap.parse_args()

    case = common.load_case(args.case)
    case_dir = Path(args.case).resolve().parent
    paper_path = common.resolve(case_dir, case.get("paper") or case.get("material") or case.get("material_pdf"))
    work = Path(args.work).resolve()
    work.mkdir(parents=True, exist_ok=True)
    assets = work / "assets"
    assets.mkdir(parents=True, exist_ok=True)

    index = {
        "paper": {
            "path": str(paper_path),
            "sha256": sha256_file(paper_path) if paper_path.exists() else None,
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
        "failures": [],
        "limits": [],
    }

    if pymupdf is None:
        index["failures"].append({"code": "PDF_LIB_MISSING", "detail": "pymupdf/pdf-text-tool 均不可用"})
        write_json(work / "paper_index.json", index)
        print('{"ok": false, "reason": "PDF_LIB_MISSING"}')
        return 2

    doc = pymupdf.open(str(paper_path))
    index["paper"]["pages"] = doc.page_count
    if doc.needs_pass:
        index["paper"]["encrypted"] = True
        password = case.get("paper_password") or ""
        if not password or not doc.authenticate(password):
            index["failures"].append(
                {"code": "PDF_ENCRYPTED", "detail": "PDF 需要密码，未提供有效 paper_password"}
            )
            write_json(work / "paper_index.json", index)
            print('{"ok": false, "reason": "PDF_ENCRYPTED", "pages": %d}' % doc.page_count)
            return 2

    all_lines = []
    per_page = {}
    for page in doc:
        lines = line_objects(page)
        per_page[page.number + 1] = lines
        all_lines.extend(lines)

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
            if asset is None:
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
            if grid["grid_rows"]:
                region_text = "\n".join(" | ".join(r) for r in grid["grid_rows"])
                kind = "grid" if grid_box is not None else "text_rows"
                bbox = grid["grid_bbox"] or [round(v, 1) for v in line["bbox"]]
            else:
                bottom = min(page.rect.y1 - 30, table_bottom + 210)
                if body_below:
                    bottom = min(bottom, body_below[0]["bbox"][1] - 2)
                clip = pymupdf.Rect(page.rect.x0 + 30, line["bbox"][3], page.rect.x1 - 30, bottom)
                region_text = norm_space(page.get_text("text", clip=clip))
                kind = "text_region"
                bbox = [round(v, 1) for v in line["bbox"]]
            index["tables"].append(
                {
                    "id": aid,
                    "number": item["number"],
                    "caption": item["caption"],
                    "page": pno,
                    "bbox": bbox,
                    "grid_bbox": grid["grid_bbox"],
                    "columns": grid["columns"],
                    "rows": grid["rows"],
                    "grid_rows": grid["grid_rows"],
                    "text": region_text[:1200],
                    "context": context,
                    "kind": kind,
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
