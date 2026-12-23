"""paper-to-ppt 共享工具。

职责：路径与哈希、JSON 读写、句子切分、数字抽取与一致性比较、
字体度量与换行估算、case.json / output_contract 读取。

所有函数保持纯函数或只读，便于在 selftest 中重复调用并比对哈希。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import sys
from pathlib import Path

# 失败出口的显式“未生成”哨兵；契约要求必填字段非 null，这里统一常量。
NOT_GENERATED = "not_generated"


def is_generated(path_value):
    if not path_value:
        return False
    return str(path_value) != NOT_GENERATED and Path(str(path_value)).exists()


# ---------------------------------------------------------------- 路径与哈希


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def sha256_json(obj):
    return sha256_text(json.dumps(obj, ensure_ascii=False, sort_keys=True))


def read_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def write_json(path, obj):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2, sort_keys=True)
        fh.write("\n")
    return str(path)


def rel_posix(path, start):
    try:
        return Path(path).resolve().relative_to(Path(start).resolve()).as_posix()
    except ValueError:
        return Path(path).as_posix()


def norm_space(text):
    return re.sub(r"[ \t\u3000]+", " ", (text or "").replace("\r", " ")).strip()


# ---------------------------------------------------------------- 文本切分

_ABBREV = ("et al", "Fig", "Figs", "Tab", "Eq", "Ref", "Sec", "vs", "e.g", "i.e", "Refs")


def split_sentences(text):
    """按中英文句读切句，避开小数点和常见缩写。"""
    text = norm_space(text)
    if not text:
        return []
    parts = []
    buf = []
    i = 0
    while i < len(text):
        ch = text[i]
        buf.append(ch)
        if ch in "。！？；":
            parts.append("".join(buf))
            buf = []
        elif ch == ".":
            tail = "".join(buf).rstrip(".")
            j = i + 1
            nxt = text[j : j + 2]
            prev_token = re.search(r"([A-Za-z.]+)$", tail)
            token = prev_token.group(1) if prev_token else ""
            is_abbrev = token in _ABBREV or (token and len(token) <= 2 and token.isupper())
            decimals = i + 1 < len(text) and text[i + 1].isdigit()
            if (nxt.startswith(" ") or nxt.startswith("\n")) and not is_abbrev and not decimals:
                parts.append("".join(buf))
                buf = []
        i += 1
    if buf:
        parts.append("".join(buf))
    return [p.strip() for p in parts if p.strip()]


# ---------------------------------------------------------------- 数字

_UNITS = (
    "wt\\.%|at\\.%|%|‰|°C|℃|mm|cm|km|nm|μm|um|Å|kg|mg|μg|ug|mL|ml|L|μL|mol|mmol|μmol|"
    "MPa|kPa|GPa|Pa|Hz|kHz|MHz|eV|kV|mV|mA|kWh|kW|W|kJ|kcal|J|ms|min|rpm|kDa|Da|bp|kb|"
    "M|mM|μM|倍|个|例|名|人|次|小时|分钟|秒|天|年|月|周|页|条"
)

_NUMBER_RE = re.compile(
    r"(?<![A-Za-z0-9_.])"
    r"(?P<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"(?:\s*[×x]\s*10\s*(?:\^|\*\*)?\s*[-−]?\d+)?"
    r"\s*(?P<unit>" + _UNITS + r")?"
)


def normalize_number(raw):
    raw = (raw or "").replace(",", "").replace("−", "-").replace("–", "-")
    raw = raw.replace(" ", "")
    m = re.match(r"^(\d+(?:\.\d+)?)[×x]10\^?([-]?\d+)$", raw)
    if m:
        return "%se%s" % (m.group(1), m.group(2))
    return raw


def find_numbers(text):
    out = []
    for m in _NUMBER_RE.finditer(text or ""):
        num = normalize_number(m.group("num"))
        unit = (m.group("unit") or "").strip()
        out.append(
            {
                "raw": m.group(0).strip(),
                "value": num,
                "unit": unit,
                "key": (num + unit).lower(),
                "start": m.start(),
                "end": m.end(),
            }
        )
    return out


_CN_ORD = {"一": "1", "二": "2", "三": "3", "四": "4", "五": "5", "六": "6", "七": "7", "八": "8", "九": "9", "十": "10"}


def number_keys(text):
    return sorted({n["key"] for n in find_numbers(text)})


def citation_numbers(index):
    """图/表/式编号与章节编号本身不是数据，属于可引用的编号白名单。"""
    allowed = set()
    for bucket in ("figures", "tables", "equations", "sections"):
        for item in index.get(bucket, []):
            num = str(item.get("number", "")).strip()
            if num:
                allowed.add(normalize_number(num).lower())
                allowed.add(normalize_number(num).lower() + "")
    return allowed


def number_consistency(page_text, anchor_texts, allowed_citations):
    """返回 (matched_keys, unmatched_keys)。单位随数字一起比较。"""
    allowed = set(allowed_citations)
    for txt in anchor_texts:
        allowed.update(number_keys(txt))
    keys = number_keys(page_text)
    matched = [k for k in keys if k in allowed]
    unmatched = [k for k in keys if k not in allowed]
    return matched, unmatched


# ---------------------------------------------------------------- 文本重合


def shingles(text, n=12):
    clean = re.sub(r"[\s，。；、：:,.;!?！？（）()\[\]“”\"'—\-]+", "", text or "")
    if len(clean) <= n:
        return {clean} if clean else set()
    return {clean[i : i + n] for i in range(len(clean) - n + 1)}


def overlap_pairs(text_a, text_b, n=12):
    """页面文字与备注的重合 n-gram 数量，用于判定“备注抄正文”。"""
    return len(shingles(text_a, n) & shingles(text_b, n))


# ---------------------------------------------------------------- 字体度量

_FONT_CANDIDATES = [
    os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "msyh.ttc"),
    os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "simhei.ttf"),
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/System/Library/Fonts/PingFang.ttc",
]


def pick_font_path(explicit=None):
    for cand in [explicit] + _FONT_CANDIDATES:
        if cand and Path(cand).exists():
            return cand
    return None


class TextMeasurer:
    """用真实字体文件度量字宽，拿不到字体时退回字符类别估算。"""

    def __init__(self, font_path=None):
        self.font_path = pick_font_path(font_path)
        self._cache = {}
        self._font = None
        self.degraded = self.font_path is None

    def _get(self, size):
        if self.degraded:
            return None
        size = int(round(size))
        if size not in self._cache:
            from PIL import ImageFont

            self._cache[size] = ImageFont.truetype(self.font_path, size * 4)
        return self._cache[size]

    def width(self, text, size):
        text = text or ""
        if not text:
            return 0.0
        font = self._get(size)
        if font is None:
            total = 0.0
            for ch in text:
                total += size * (1.0 if ord(ch) > 0x2E80 else 0.52)
            return total
        return font.getlength(text) / 4.0

    def wrap(self, text, size, max_width):
        """按字宽贪心换行，返回行列表；不插入连字符，保持原文。"""
        lines = []
        for paragraph in (text or "").split("\n"):
            if not paragraph:
                lines.append("")
                continue
            cur = ""
            for ch in paragraph:
                trial = cur + ch
                if self.width(trial, size) > max_width and cur:
                    lines.append(cur)
                    cur = ch
                else:
                    cur = trial
            if cur:
                lines.append(cur)
        return lines

    def lines_needed(self, text, size, max_width):
        return len(self.wrap(text, size, max_width))


# ---------------------------------------------------------------- 契约

DEFAULT_CONTRACT = {
    "required_fields": [
        "case_id",
        "status",
        "pptx_path",
        "pdf_path",
        "page_count",
        "planned_page_count",
        "pdf_page_count",
        "page_count_source",
        "pages",
        "artifacts",
        "failures",
        "uncertainties",
        "limits",
    ],
    "status_enum": ["ok", "partial", "failed"],
    "page_status_enum": ["ok", "degraded", "failed"],
    "page_required_keys": ["index", "role", "claim", "anchors", "fit", "notes_ok", "status"],
    "page_count_source_enum": ["pptx", "pdf", "none"],
}


def pptx_page_count(path):
    """返回最终 PPTX 的实际页数；文件缺失或非法时返回 None。"""
    if not path:
        return None
    p = Path(path)
    if not p.exists() or p.stat().st_size <= 0:
        return None
    try:
        from pptx import Presentation
        return len(Presentation(str(p)).slides)
    except Exception:
        return None


def time_suggested_pages(deck):
    """按案例给的分钟密度推导页数建议；未给 time_minutes 时返回 None。"""
    minutes = deck.get("time_minutes")
    if minutes in (None, "", 0):
        return None
    density = float(deck.get("minutes_per_page") or 1.0)
    if density <= 0:
        density = 1.0
    return max(1, int(round(float(minutes) / density)))


def notes_char_limit(deck, page_count):
    """按每页可用讲述时间给备注字数上限；默认中文约 3.4 字/秒。"""
    minutes = deck.get("time_minutes")
    if minutes in (None, "", 0):
        return None
    per_page = float(minutes) * 60.0 / max(1, int(page_count))
    return max(40, int(round(per_page * 3.4)))


def limit_text(text, limit):
    if limit is None:
        return text or ""
    text = text or ""
    return text if len(text) <= limit else text[: max(0, limit - 1)] + "…"


def load_case(path):
    case = read_json(path)
    case.setdefault("workdir", ".")
    case.setdefault("output_dir", "output")
    case.setdefault("deck", {})
    deck = case["deck"]
    deck.setdefault("max_pages", 12)
    deck.setdefault("lang", "zh")
    deck.setdefault("audience", "group_meeting")
    deck.setdefault("ratio", "16:9")
    deck.setdefault("min_evidence_pages", 2)
    deck.setdefault("time_minutes", None)
    deck.setdefault("minutes_per_page", 1.0)
    case.setdefault("output_contract", DEFAULT_CONTRACT)
    merged = dict(DEFAULT_CONTRACT)
    merged.update(case["output_contract"] or {})
    case["output_contract"] = merged
    # 统一解析输入别名与相对路径；失败时记录结构化错误，由调用方决定是否终止。
    try:
        case["_case_path"] = str(Path(path).resolve())
        normalize_case_inputs(case, Path(path).resolve())
        case.pop("_input_resolution_error", None)
    except InputResolutionError as exc:
        case["_input_resolution_error"] = {"code": exc.code, "detail": exc.detail, "candidates": exc.candidates}
    return case


def die(msg, code=2):
    sys.stderr.write("ERROR: %s\n" % msg)
    raise SystemExit(code)


def resolve(base, value):
    p = Path(value)
    if p.is_absolute():
        return p
    return Path(base) / p

# ================================================================ v0.7.13 输入解析
import shutil
import subprocess
import tempfile


class InputResolutionError(Exception):
    def __init__(self, code, detail, candidates=None):
        super().__init__(detail)
        self.code = code
        self.detail = detail
        self.candidates = candidates or []


def _search_pdf_candidates(case_dir):
    roots = [Path(case_dir)]
    inp = Path("/input")
    if inp.exists() and inp.is_dir() and inp.resolve() != Path(case_dir).resolve():
        roots.append(inp)
    out = []
    seen = set()
    for root in roots:
        try:
            files = sorted(root.rglob("*.pdf"))
        except Exception:
            files = []
        for f in files:
            if not f.is_file():
                continue
            low = f.name.lower()
            rel = f.as_posix().lower()
            if any(x in rel for x in ("starting_deck", "template", "/assets/", "/work/", "/.git/")):
                continue
            if any(x in low for x in ("template", "starting_deck", "source_deck")):
                continue
            key = str(f.resolve())
            if key not in seen:
                seen.add(key)
                out.append(f)
    return out


def resolve_paper_input(case, case_dir):
    """解析论文/材料 PDF：支持多个别名、相对嵌套 input 路径与目录内唯一 PDF 兜底。"""
    case_dir = Path(case_dir).resolve()
    keys = ("paper", "material", "material_pdf", "paper_path", "paper_pdf", "pdf", "source_pdf", "input_pdf")
    tried = []
    for key in keys:
        val = case.get(key)
        if not val or not isinstance(val, str):
            continue
        raw = Path(val)
        cands = []
        if raw.is_absolute():
            cands = [raw]
        else:
            cands = [case_dir / raw, case_dir / "input" / raw, case_dir.parent / "input" / raw]
            if raw.parts and raw.parts[0] == "input":
                cands.append(case_dir / raw)
        for cand in cands:
            tried.append(str(cand))
            if cand.is_file():
                return cand.resolve()
        # 名称兜底：相对路径带错层级时按 basename 在 case_dir 内找
        hits = [p for p in sorted(case_dir.rglob(raw.name)) if p.is_file()]
        if len(hits) == 1:
            return hits[0].resolve()
        if len(hits) > 1:
            preferred = [p for p in hits if any(k in p.as_posix().lower() for k in ("/input/", "paper", "material"))]
            if len(preferred) == 1:
                return preferred[0].resolve()
    # 未声明或声明路径不存在：在 case 目录及 /input 递归找唯一 PDF
    files = _search_pdf_candidates(case_dir)
    if len(files) == 1:
        return files[0].resolve()
    if len(files) > 1:
        preferred = [f for f in files if any(k in f.name.lower() for k in ("paper", "material", "input"))]
        if len(preferred) == 1:
            return preferred[0].resolve()
        if preferred and len(preferred) > 1:
            # 仍多解时只接受同一规范化路径，否则结构化失败
            uniq = {str(f.resolve()) for f in preferred}
            if len(uniq) == 1:
                return preferred[0].resolve()
            files = preferred
        raise InputResolutionError(
            "PDF_INPUT_AMBIGUOUS",
            "无法唯一确定论文 PDF，请显式声明 paper_path；候选：%s" % ", ".join(str(f) for f in files),
            [str(f) for f in files],
        )
    raise InputResolutionError(
        "PDF_INPUT_NOT_FOUND",
        "未找到论文 PDF；已检查路径：%s" % (", ".join(tried[:6]) or "case 目录与 /input"),
    )


def _search_pptx_candidates(case_dir, exclude_paths=None):
    exclude = {str(Path(p).resolve()) for p in (exclude_paths or []) if p}
    roots = [Path(case_dir)]
    out = []
    seen = set()
    for root in roots:
        for f in sorted(root.rglob("*.pptx")):
            if not f.is_file():
                continue
            rp = str(f.resolve())
            if rp in seen or rp in exclude:
                continue
            rel = f.as_posix().lower()
            if any(x in rel for x in ("/work/", "/assets/", "/output/", "/_run/", "/_fixtures/")):
                continue
            if f.name.startswith("~$"):
                continue
            seen.add(rp)
            out.append(f)
    return out


def resolve_starting_deck(case, case_dir):
    case_dir = Path(case_dir).resolve()
    for key in ("starting_deck", "starting_pptx", "source_deck", "deck_path", "existing_deck", "existing_pptx", "source_pptx", "input_deck"):
        val = case.get(key)
        if not val or not isinstance(val, str):
            continue
        raw = Path(val)
        cands = [raw] if raw.is_absolute() else [case_dir / raw, case_dir / "input" / raw, case_dir.parent / "input" / raw]
        for cand in cands:
            if cand.is_file():
                return cand.resolve()
        hits = [p for p in sorted(case_dir.rglob(raw.name)) if p.is_file()]
        if len(hits) == 1:
            return hits[0].resolve()
        if len(hits) > 1:
            raise InputResolutionError(
                "STARTING_DECK_AMBIGUOUS",
                "starting_deck 路径不唯一：%s" % ", ".join(str(p) for p in hits),
                [str(p) for p in hits],
            )
        raise InputResolutionError(
            "STARTING_DECK_NOT_FOUND",
            "声明了 starting_deck 但文件不存在：%s" % val,
        )
    return None


def resolve_template_input(case, case_dir, starting_deck=None):
    case_dir = Path(case_dir).resolve()
    for key in ("template", "template_path", "template_pptx", "deck_template"):
        val = case.get(key)
        if not val or not isinstance(val, str):
            continue
        raw = Path(val)
        cands = [raw] if raw.is_absolute() else [case_dir / raw, case_dir / "input" / raw, case_dir.parent / "input" / raw]
        for cand in cands:
            if cand.is_file():
                return cand.resolve()
        hits = [p for p in sorted(case_dir.rglob(raw.name)) if p.is_file()]
        if len(hits) == 1:
            return hits[0].resolve()
        if len(hits) > 1:
            preferred = [p for p in hits if "template" in p.name.lower() or "模板" in p.name]
            if len(preferred) == 1:
                return preferred[0].resolve()
            raise InputResolutionError(
                "TEMPLATE_AMBIGUOUS",
                "template 路径不唯一：%s" % ", ".join(str(p) for p in hits),
                [str(p) for p in hits],
            )
        raise InputResolutionError(
            "TEMPLATE_NOT_FOUND",
            "声明了 template 但文件不存在：%s" % val,
        )
    # 缺省：在 case 目录找唯一非源 deck 的 .pptx 作模板
    files = _search_pptx_candidates(case_dir, [starting_deck] if starting_deck else [])
    if len(files) == 1:
        return files[0].resolve()
    if len(files) > 1:
        preferred = [f for f in files if "template" in f.name.lower() or "模板" in f.name]
        if len(preferred) == 1:
            return preferred[0].resolve()
        if len(preferred) > 1:
            files = preferred
        raise InputResolutionError(
            "TEMPLATE_AMBIGUOUS",
            "未声明 template，且 case 目录存在多个候选 .pptx：%s" % ", ".join(str(p) for p in files),
            [str(p) for p in files],
        )
    raise InputResolutionError(
        "TEMPLATE_NOT_FOUND",
        "未声明 template，且 case 目录没有可用 .pptx 模板",
    )


def discover_case_path(explicit=None, env_names=("PAPER_TO_PPT_INPUT_DIR", "ACADEMIC_DECK_INPUT_DIR", "INPUT_DIR")):
    if explicit:
        return Path(explicit).resolve()
    for name in env_names:
        base = os.environ.get(name)
        if base:
            for rel in ("case.json", "input/case.json"):
                cand = Path(base) / rel
                if cand.exists():
                    return cand.resolve()
    for cand in (Path("/input/case.json"), Path("/input/input/case.json")):
        if cand.exists():
            return cand.resolve()
    return None


def normalize_case_inputs(case, case_path):
    """统一解析 starting_deck/paper/template 并写入规范键，返回补充信息。

    starting_deck 优先：存在即走既有 deck 编辑分支，不要求 paper PDF；paper 仅作可选上下文。
    """
    case_path = Path(case_path).resolve()
    case_dir = case_path.parent
    info = {"case_dir": str(case_dir)}
    starting = resolve_starting_deck(case, case_dir)
    if starting is not None:
        info["starting_deck"] = str(starting)
        for k in ("starting_deck", "starting_pptx", "source_deck", "deck_path", "existing_deck", "existing_pptx", "source_pptx", "input_deck"):
            case[k] = str(starting)
        try:
            paper = resolve_paper_input(case, case_dir)
        except InputResolutionError as exc:
            info["paper"] = None
            info["paper_warning"] = exc.code
        else:
            info["paper"] = str(paper)
            case["paper"] = str(paper)
    else:
        paper = resolve_paper_input(case, case_dir)
        info["paper"] = str(paper)
        case["paper"] = str(paper)
    try:
        template = resolve_template_input(case, case_dir, starting)
    except InputResolutionError as exc:
        if starting is not None and exc.code in ("TEMPLATE_NOT_FOUND", "TEMPLATE_AMBIGUOUS"):
            info["template"] = None
            info["template_warning"] = exc.code
        else:
            raise
    else:
        info["template"] = str(template)
        for k in ("template", "template_path", "template_pptx", "deck_template"):
            if k in case or k == "template":
                case[k] = str(template)
    case["_case_dir"] = str(case_dir)
    return info


def contract_requires_native_table(case):
    if not isinstance(case, dict):
        return False
    for key in ("requires_native_table", "native_table_required"):
        if case.get(key):
            return True
    contract = case.get("output_contract") or {}
    for key in ("requires_native_table", "native_table_required", "native_tables"):
        if contract.get(key):
            return True
    return False


# ================================================================ v0.7.13 PDF 后端链
class PdfBackendError(Exception):
    def __init__(self, code, detail=""):
        super().__init__(detail or code)
        self.code = code
        self.detail = detail or code


class RendererUnavailable(Exception):
    pass


class Rect:
    """轻量矩形兼容 pymupdf.Rect 的常用接口。"""

    def __init__(self, x0=0.0, y0=0.0, x1=0.0, y1=0.0):
        if isinstance(x0, Rect):
            x0, y0, x1, y1 = x0.x0, x0.y0, x0.x1, x0.y1
        elif isinstance(x0, (tuple, list)) and len(x0) == 4:
            x0, y0, x1, y1 = x0
        elif hasattr(x0, "x0") and hasattr(x0, "y0"):
            r = x0
            x0, y0, x1, y1 = r.x0, r.y0, r.x1, r.y1
        try:
            vals = [float(x0), float(y0), float(x1), float(y1)]
        except Exception:
            vals = [0.0, 0.0, 0.0, 0.0]
        if vals[2] < vals[0]:
            vals[2] = vals[0]
        if vals[3] < vals[1]:
            vals[3] = vals[1]
        self.x0, self.y0, self.x1, self.y1 = vals

    @property
    def width(self):
        return max(0.0, self.x1 - self.x0)

    @property
    def height(self):
        return max(0.0, self.y1 - self.y0)

    @property
    def is_empty(self):
        return self.width <= 0.001 or self.height <= 0.001

    def get_area(self):
        return self.width * self.height

    def intersects(self, other):
        o = Rect(other)
        return not (self.x1 <= o.x0 or o.x1 <= self.x0 or self.y1 <= o.y0 or o.y1 <= self.y0)

    def __and__(self, other):
        o = Rect(other)
        if not self.intersects(o):
            return Rect(0.0, 0.0, 0.0, 0.0)
        return Rect(max(self.x0, o.x0), max(self.y0, o.y0), min(self.x1, o.x1), min(self.y1, o.y1))

    def __or__(self, other):
        o = Rect(other)
        if self.is_empty:
            return Rect(o)
        if o.is_empty:
            return Rect(self)
        return Rect(min(self.x0, o.x0), min(self.y0, o.y0), max(self.x1, o.x1), max(self.y1, o.y1))

    def __repr__(self):
        return "Rect(%.1f, %.1f, %.1f, %.1f)" % (self.x0, self.y0, self.x1, self.y1)


class PixmapCompat:
    def __init__(self, image):
        if image.mode != "RGB":
            image = image.convert("RGB")
        self._image = image
        self.width, self.height = image.size
        self.samples = image.tobytes()

    def save(self, path):
        self._image.save(path)

    def crop(self, rect):
        from PIL import Image

        box = (max(0, int(round(rect.x0))), max(0, int(round(rect.y0))),
               min(self.width, int(round(rect.x1))), min(self.height, int(round(rect.y1))))
        return PixmapCompat(self._image.crop(box))


def _parse_page_size(spec):
    m = re.search(r"([0-9.]+)\s*x\s*([0-9.]+)", spec or "")
    if not m:
        return 595.0, 842.0
    return float(m.group(1)), float(m.group(2))


def _resource_commands(case_dir):
    """从 environment/resources.yaml 解析 pdf-text-tool / pdf-render-tool 声明命令。"""
    text_cmd = render_cmd = None
    src = None
    cands = []
    if case_dir:
        cd = Path(case_dir).resolve()
        cands += [cd / "environment" / "resources.yaml", cd.parent / "environment" / "resources.yaml", cd / "resources.yaml"]
    envp = os.environ.get("RESOURCES_YAML")
    if envp:
        cands.append(Path(envp))
    cands += [Path.cwd() / "environment" / "resources.yaml", Path("/app/environment/resources.yaml"), Path(__file__).resolve().parent.parent / "environment" / "resources.yaml"]
    path = next((p for p in cands if p.exists() and p.is_file()), None)
    if path is None:
        return None, None, None
    try:
        import yaml
        data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except Exception:
        return None, None, str(path)

    def walk(obj, keyhint=""):
        nonlocal text_cmd, render_cmd
        if isinstance(obj, dict):
            for k, v in obj.items():
                walk(v, str(k))
        elif isinstance(obj, list):
            if "pdf" in keyhint.lower() or "text" in keyhint.lower() or "render" in keyhint.lower():
                vals = [str(x) for x in obj if isinstance(x, (str, int, float))]
                if vals and not obj or (vals and all(isinstance(x, str) for x in obj)):
                    cmd = " ".join(vals)
                    if not is_available_cmd(cmd):
                        return
                    kl = keyhint.lower()
                    if "pdf" in kl and ("render" in kl or "raster" in kl):
                        render_cmd = render_cmd or cmd
                    elif "pdf" in kl and ("text" in kl or "extract" in kl):
                        text_cmd = text_cmd or cmd
        elif isinstance(obj, str):
            if not is_available_cmd(obj):
                return
            kl = keyhint.lower()
            if "pdf" in kl and ("render" in kl or "raster" in kl):
                render_cmd = render_cmd or obj
            elif "pdf" in kl and ("text" in kl or "extract" in kl):
                text_cmd = text_cmd or obj

    walk(data)
    return text_cmd, render_cmd, str(path)


def _cmd_tokens(cmd):
    import shlex
    try:
        return shlex.split(cmd)
    except Exception:
        return cmd.split()


def is_available_cmd(cmd):
    if not cmd or not isinstance(cmd, str):
        return False
    toks = _cmd_tokens(cmd)
    if not toks:
        return False
    exe = toks[0]
    return bool(shutil.which(exe) or Path(exe).exists())


def _expand_cmd(cmd, mapping):
    out = cmd
    for k, v in mapping.items():
        out = out.replace("{" + k + "}", str(v))
    return out


class _CliPage:
    def __init__(self, doc, number):
        self.doc = doc
        self.number = number
        self._lines = None
        self.rect = Rect(0, 0, doc.page_width, doc.page_height)

    def _ensure_lines(self):
        if self._lines is None:
            self._lines = self.doc._extract_page_lines(self.number)
        return self._lines

    def get_text(self, mode="text", clip=None):
        lines = self._ensure_lines()
        if clip is not None:
            cr = Rect(clip)
            lines = [l for l in lines if Rect(l["bbox"]).intersects(cr)]
        if mode == "dict":
            blocks = []
            for l in lines:
                size = float(l.get("size") or 10.0)
                blocks.append({
                    "type": 0,
                    "bbox": l["bbox"],
                    "lines": [{
                        "bbox": l["bbox"],
                        "spans": [{
                            "text": l["text"],
                            "size": size,
                            "font": "Bold" if l.get("bold") else "Regular",
                            "flags": 16 if l.get("bold") else 0,
                            "origin": (l["bbox"][0], l["bbox"][3]),
                        }],
                    }],
                })
            return {"blocks": blocks}
        return "\n".join(l["text"] for l in lines)

    def get_images(self, full=True):
        return [[im["xref"], 0, im["source_width"], im["source_height"]] for im in self.doc._page_images(self.number)]

    def get_image_rects(self, xref):
        return [Rect(im["rect"]) for im in self.doc._page_images(self.number) if im["xref"] == xref]

    def get_drawings(self):
        # CLI 后端无矢量图元接口：按页面渲染像素扣除已抽取文本区域，估计图形/线条带块。
        if not getattr(self.doc, "renderer_available", False):
            return []
        cache = getattr(self.doc, "_drawing_cache", None)
        if cache is None:
            cache = {}
            self.doc._drawing_cache = cache
        if self.number in cache:
            return cache[self.number]
        out = []
        try:
            import numpy as np
            pix = self.doc._render_page(self.number, rect=None, dpi=72)
            arr = np.asarray(pix._image.convert("L"))
            h, w = arr.shape
            sx = w / max(1.0, float(self.rect.width))
            sy = h / max(1.0, float(self.rect.height))
            mask = arr < 245
            for line in self._ensure_lines():
                bb = line.get("bbox") or [0, 0, 0, 0]
                y0 = max(0, int(bb[1] * sy) - 1)
                y1 = min(h, int(bb[3] * sy) + 2)
                x0 = max(0, int(bb[0] * sx) - 1)
                x1 = min(w, int(bb[2] * sx) + 2)
                mask[y0:y1, x0:x1] = False
            row_has = mask.sum(axis=1) > 1
            runs = []
            start = None
            gap = 0
            for y in range(h):
                if row_has[y]:
                    if start is None:
                        start = y
                    gap = 0
                elif start is not None:
                    gap += 1
                    if gap > 3:
                        runs.append((start, y - gap + 1))
                        start = None
                        gap = 0
            if start is not None:
                runs.append((start, h))
            for y0, y1 in runs:
                if y1 - y0 < 8:
                    continue
                sub = mask[y0:y1]
                cols = sub.sum(axis=0) > 0
                xs = np.where(cols)[0]
                if not len(xs):
                    continue
                x0, x1 = int(xs[0]), int(xs[-1]) + 1
                if x1 - x0 < 12:
                    continue
                out.append({"rect": [x0 / sx, y0 / sy, x1 / sx, y1 / sy]})
        except Exception:
            out = []
        cache[self.number] = out
        return out

    def get_pixmap(self, clip=None, dpi=72):
        return self.doc._render_page(self.number, rect=clip, dpi=dpi)


class _CliDoc:
    def __init__(self, path, case_dir=None, password=None, text_cmd=None, render_cmd=None, images_available=True):
        self.path = Path(path)
        self.backend = "cli"
        self.case_dir = case_dir
        self.password = password or ""
        self.text_cmd_decl = text_cmd
        self.render_cmd_decl = render_cmd
        self._tmpdir = None
        self._pages_lines = {}
        self._images_by_page = None
        self._image_cache = {}
        self.page_sizes = {}
        self.page_width, self.page_height = 595.0, 842.0
        self.page_count = 0
        self.needs_pass = False
        self.encrypted = False
        self.renderer_available = False
        self.image_extract_available = False
        self.backend_detail = {}
        self._load_info()

    def _run(self, args, timeout=60):
        return subprocess.run(args, capture_output=True, text=True, timeout=timeout)

    def _pw_args(self, flag="-upw"):
        return [flag, self.password] if self.password else []

    def _load_info(self):
        pdf = str(self.path)
        info = self._run(["pdfinfo"] + self._pw_args() + [pdf])
        if info.returncode != 0 and "Incorrect password" in (info.stderr or ""):
            self.needs_pass = True
            self.encrypted = True
            # try owner/no pw to get page count only
            info2 = self._run(["pdfinfo", pdf])
            for line in (info2.stdout or "").splitlines():
                if line.startswith("Pages:"):
                    try:
                        self.page_count = int(line.split(":", 1)[1].strip())
                    except Exception:
                        pass
                if line.startswith("Page size:"):
                    self.page_width, self.page_height = _parse_page_size(line.split(":", 1)[1])
            return
        if info.returncode != 0:
            raise PdfBackendError("INDEX_FAILED", "pdfinfo 打开失败：%s" % ((info.stderr or "").strip()[:200]))
        for line in (info.stdout or "").splitlines():
            if line.startswith("Pages:"):
                try:
                    self.page_count = int(line.split(":", 1)[1].strip())
                except Exception:
                    pass
            elif line.startswith("Encrypted:"):
                self.encrypted = not line.split(":", 1)[1].strip().lower().startswith("no")
            elif line.startswith("Page size:"):
                self.page_width, self.page_height = _parse_page_size(line.split(":", 1)[1])
        self.needs_pass = self.encrypted and bool(self.password) and False
        if self.encrypted and not self.password:
            self.needs_pass = True
        # 文本后端：声明命令优先，其次 pdftotext
        self.text_tool = None
        if self.text_cmd_decl and is_available_cmd(self.text_cmd_decl):
            self.text_tool = ("declared", self.text_cmd_decl)
        elif shutil.which("pdftotext"):
            self.text_tool = ("pdftotext", shutil.which("pdftotext"))
        elif self._pypdf_available():
            self.text_tool = ("pypdf", "pypdf")
        if self.text_tool is None:
            raise PdfBackendError("PDF_LIB_MISSING", "pymupdf、resources.yaml 文本命令、pdftotext 与 pypdf 均不可用")
        # 渲染后端：声明命令优先，其次 pdftoppm
        self.render_tool = None
        if self.render_cmd_decl and is_available_cmd(self.render_cmd_decl):
            self.render_tool = ("declared", self.render_cmd_decl)
        elif shutil.which("pdftoppm"):
            self.render_tool = ("pdftoppm", shutil.which("pdftoppm"))
        self.renderer_available = self.render_tool is not None
        self.image_extract_available = bool(shutil.which("pdfimages"))
        self.backend_detail = {
            "backend": "cli",
            "text_tool": self.text_tool[0] if self.text_tool else None,
            "render_tool": self.render_tool[0] if self.render_tool else None,
            "image_extract_tool": "pdfimages" if self.image_extract_available else None,
            "resources_yaml_used": bool(self.text_cmd_decl or self.render_cmd_decl),
        }

    def _pypdf_available(self):
        try:
            import pypdf  # noqa: F401
            return True
        except Exception:
            return False

    def authenticate(self, password):
        if not self.needs_pass:
            return True
        p = password or ""
        if not p:
            return False
        pdf = str(self.path)
        res = self._run(["pdfinfo", "-upw", p, pdf])
        if res.returncode == 0:
            self.password = p
            self.needs_pass = False
            self._load_info()
            return True
        return False

    def __len__(self):
        return self.page_count

    def __getitem__(self, idx):
        if idx < 0:
            idx += self.page_count
        if not 0 <= idx < self.page_count:
            raise IndexError(idx)
        return _CliPage(self, idx)

    def __iter__(self):
        for i in range(self.page_count):
            yield self[i]

    def _parse_bbox_xml(self, xml_text, pno):
        import xml.etree.ElementTree as ET
        try:
            root = ET.fromstring(xml_text)
        except Exception:
            return None, None, None
        pages = []
        for el in root.iter():
            if el.tag.split("}")[-1] == "page":
                pages.append(el)
        if not pages:
            return None, None, None
        pg = pages[0]
        w = float(pg.attrib.get("width") or self.page_width)
        h = float(pg.attrib.get("height") or self.page_height)
        lines = []
        for ln in pg.iter():
            if ln.tag.split("}")[-1] != "line":
                continue
            words = []
            for wd in ln.iter():
                if wd.tag.split("}")[-1] == "word" and (wd.text or "").strip():
                    words.append(wd.text.strip())
            text = norm_space(" ".join(words))
            if not text:
                continue
            x0 = float(ln.attrib.get("xMin") or 0)
            y0 = float(ln.attrib.get("yMin") or 0)
            x1 = float(ln.attrib.get("xMax") or x0)
            y1 = float(ln.attrib.get("yMax") or y0)
            size = round(max(6.0, (y1 - y0) * 0.75) * 2) / 2.0
            lines.append({
                "text": text,
                "size": size,
                "bold": False,
                "bbox": [round(x0, 2), round(y0, 2), round(x1, 2), round(y1, 2)],
                "page": pno + 1,
                "font": "",
                "origin": (x0, y1),
            })
        return lines, w, h

    def _extract_page_lines(self, pno):
        if pno in self._pages_lines:
            return self._pages_lines[pno]
        pdf = str(self.path)
        page_no = pno + 1
        lines = None
        if self.text_tool:
            kind, tool = self.text_tool
            if kind == "pdftotext":
                args = [tool, "-bbox-layout", "-enc", "UTF-8", "-f", str(page_no), "-l", str(page_no)] + self._pw_args() + [pdf, "-"]
                res = self._run(args)
                if res.returncode == 0 and res.stdout:
                    lines, w, h = self._parse_bbox_xml(res.stdout, pno)
                    if w and h:
                        self.page_sizes[pno] = (w, h)
                if lines is None:
                    args2 = [tool, "-layout", "-enc", "UTF-8", "-f", str(page_no), "-l", str(page_no)] + self._pw_args() + [pdf, "-"]
                    res = self._run(args2)
                    if res.returncode == 0:
                        lines = self._plain_lines(res.stdout, pno)
            elif kind == "declared":
                toks = _cmd_tokens(tool)
                if any("{input}" in t or "{output}" in t or "{page}" in t for t in toks):
                    cmd = _expand_cmd(tool, {"input": pdf, "output": "-", "page": page_no})
                    res = self._run(_cmd_tokens(cmd))
                else:
                    res = self._run(toks + ["-layout", "-enc", "UTF-8", "-f", str(page_no), "-l", str(page_no)] + self._pw_args() + [pdf, "-"])
                if res.returncode == 0:
                    lines, w, h = self._parse_bbox_xml(res.stdout, pno)
                    if lines is None:
                        lines = self._plain_lines(res.stdout, pno)
            elif kind == "pypdf":
                try:
                    from pypdf import PdfReader
                    reader = PdfReader(pdf, password=self.password or None)
                    txt = reader.pages[pno].extract_text() or ""
                    lines = self._plain_lines(txt, pno)
                except Exception:
                    lines = []
        if lines is None:
            lines = []
        self._pages_lines[pno] = lines
        return lines

    def _plain_lines(self, text, pno):
        lines = []
        w = self.page_sizes.get(pno, (self.page_width, self.page_height))[0]
        h = self.page_sizes.get(pno, (self.page_width, self.page_height))[1]
        y = 48.0
        for raw in (text or "").replace("\r", "").splitlines():
            t = norm_space(raw)
            if not t:
                continue
            lead = len(raw) - len(raw.lstrip(" "))
            x0 = 30.0 + min(120.0, lead * 3.0)
            x1 = max(x0 + 20.0, min(w - 24.0, x0 + 7.0 * len(t)))
            lines.append({
                "text": t, "size": 10.0, "bold": False,
                "bbox": [round(x0, 2), round(y, 2), round(x1, 2), round(y + 12.0, 2)],
                "page": pno + 1, "font": "", "origin": (x0, y + 12.0),
            })
            y += 14.0
        return lines

    def _load_images(self):
        if self._images_by_page is not None:
            return
        self._images_by_page = {i: [] for i in range(self.page_count)}
        if not self.image_extract_available or not shutil.which("pdfimages"):
            return
        pdf = str(self.path)
        res = self._run(["pdfimages", "-list"] + self._pw_args() + [pdf])
        rows_by_page = {}
        if res.returncode == 0:
            for line in (res.stdout or "").splitlines()[2:]:
                cols = line.split()
                if len(cols) < 12 or not cols[0].isdigit():
                    continue
                try:
                    pno = int(cols[0]) - 1
                    typ = cols[2]
                    if typ != "image":
                        continue
                    iw, ih = int(cols[3]), int(cols[4])
                    xppi = float(cols[12]) if len(cols) > 12 and re.match(r"^[0-9.]+$", cols[12]) else 72.0
                    if xppi <= 0:
                        xppi = 72.0
                except Exception:
                    continue
                rows_by_page.setdefault(pno, []).append({"w": iw, "h": ih, "xppi": xppi})
        if not rows_by_page:
            return
        tmp = tempfile.mkdtemp(prefix="r8_pdfimg_")
        try:
            for pno, rows in rows_by_page.items():
                prefix = os.path.join(tmp, "p%d" % pno)
                cmd = ["pdfimages", "-png", "-j", "-f", str(pno + 1), "-l", str(pno + 1)] + self._pw_args() + [pdf, prefix]
                rr = self._run(cmd)
                files = sorted(f for f in os.listdir(tmp) if f.startswith("p%d-" % pno) and f.lower().endswith(".png"))
                used = set()
                pw, ph = self.page_width, self.page_height
                for idx, row in enumerate(rows):
                    # 按尺寸匹配提取文件；匹配不上时按顺序取
                    match = None
                    for fn in files:
                        if fn in used:
                            continue
                        try:
                            from PIL import Image
                            with Image.open(os.path.join(tmp, fn)) as im:
                                if im.size == (row["w"], row["h"]):
                                    match = fn
                                    break
                        except Exception:
                            continue
                    if match is None:
                        match = next((fn for fn in files if fn not in used), None)
                    if match is None:
                        continue
                    used.add(match)
                    data = Path(tmp, match).read_bytes()
                    xref = 1000 + pno * 100 + idx
                    dispw = min(pw - 60.0, row["w"] / row["xppi"] * 72.0)
                    disph = dispw * row["h"] / max(1, row["w"])
                    disph = min(disph, ph * 0.55)
                    dispw = disph * row["w"] / max(1, row["h"])
                    left = (pw - dispw) / 2.0
                    top = max(40.0, ph * 0.34)
                    entry = {
                        "xref": xref, "source_width": row["w"], "source_height": row["h"],
                        "width": row["w"], "height": row["h"], "ext": "png", "image": data,
                        "rect": [left, top, left + dispw, top + disph],
                    }
                    self._images_by_page[pno].append(entry)
                    self._image_cache[xref] = entry
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def _page_images(self, pno):
        self._load_images()
        return self._images_by_page.get(pno, [])

    def extract_image(self, xref):
        self._load_images()
        return self._image_cache.get(xref)

    def _render_page(self, pno, rect=None, dpi=72):
        if not self.renderer_available or not self.render_tool:
            raise RendererUnavailable("no_page_renderer")
        from PIL import Image
        cache_key = (pno, int(dpi))
        if not hasattr(self, "_render_cache"):
            self._render_cache = {}
        if cache_key not in self._render_cache:
            tmp = tempfile.mkdtemp(prefix="r8_pdfrender_")
            try:
                prefix = os.path.join(tmp, "page")
                kind, tool = self.render_tool
                if kind == "pdftoppm":
                    cmd = [tool, "-png", "-r", str(int(dpi)), "-f", str(pno + 1), "-l", str(pno + 1), "-singlefile"] + self._pw_args() + [str(self.path), prefix]
                else:
                    toks = _cmd_tokens(tool)
                    mapping = {"input": str(self.path), "output": prefix, "page": pno + 1, "dpi": dpi}
                    if any("{input}" in t or "{output}" in t or "{page}" in t for t in toks):
                        cmd = _cmd_tokens(_expand_cmd(tool, mapping))
                    else:
                        cmd = toks + ["-png", "-r", str(int(dpi)), "-f", str(pno + 1), "-l", str(pno + 1), "-singlefile"] + self._pw_args() + [str(self.path), prefix]
                res = self._run(cmd, timeout=120)
                if res.returncode != 0:
                    raise RendererUnavailable("render_failed:%s" % (res.stderr or "")[:120])
                png = prefix + ".png"
                if not os.path.exists(png):
                    cand = [os.path.join(tmp, f) for f in os.listdir(tmp) if f.lower().endswith(".png")]
                    if not cand:
                        raise RendererUnavailable("render_no_png")
                    png = cand[0]
                with Image.open(png) as im:
                    self._render_cache[cache_key] = im.convert("RGB")
            finally:
                shutil.rmtree(tmp, ignore_errors=True)
        img = self._render_cache[cache_key]
        if rect is not None:
            r = Rect(rect)
            scale = int(dpi) / 72.0
            crop = (max(0, int(r.x0 * scale)), max(0, int(r.y0 * scale)),
                    min(img.width, int(r.x1 * scale)), min(img.height, int(r.y1 * scale)))
            if crop[2] <= crop[0] or crop[3] <= crop[1]:
                return PixmapCompat(Image.new("RGB", (1, 1), "white"))
            img = img.crop(crop)
        return PixmapCompat(img)


class PdfCompat:
    """兼容入口：pymupdf/fitz → 声明命令 → pdftotext/pdfinfo/pdftoppm/pdfimages → pypdf。"""

    Rect = Rect

    @staticmethod
    def Pixmap(path):
        from PIL import Image
        with Image.open(path) as im:
            return PixmapCompat(im)

    @staticmethod
    def open(path, case_dir=None, disable_env=("PAPER_TO_PPT_DISABLE_PYMUPDF", "ACADEMIC_DECK_DISABLE_PYMUPDF", "P2P_DISABLE_PYMUPDF", "ADE_DISABLE_PYMUPDF")):
        disabled = any(os.environ.get(k) in ("1", "true", "TRUE", "yes") for k in disable_env)
        native = None
        if not disabled:
            try:
                import pymupdf as _pym
                native = _pym
            except Exception:
                try:
                    import fitz as _pym
                    native = _pym
                except Exception:
                    native = None
        if native is not None:
            doc = native.open(str(path))
            doc._r8_backend = "pymupdf"
            return doc
        text_cmd, render_cmd, _ = _resource_commands(case_dir)
        return _CliDoc(path, case_dir=case_dir, text_cmd=text_cmd, render_cmd=render_cmd)

    @staticmethod
    def open_with_password(path, password, case_dir=None):
        doc = PdfCompat.open(path, case_dir=case_dir)
        if getattr(doc, "needs_pass", False):
            ok = doc.authenticate(password or "")
            if not ok:
                return doc, False
        return doc, True


# 兼容 indexer 内 `pymupdf.Rect(...)` / `pymupdf.Rect` 的调用；native 返回的 Rect 也能被 Rect 兼容类接受。
def pdf_rect(value):
    return Rect(value)
