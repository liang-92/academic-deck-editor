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

# 失败出口的显式“未生成”哨兵；平台契约要求必填字段非 null，这里统一常量。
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
    return case


def die(msg, code=2):
    sys.stderr.write("ERROR: %s\n" % msg)
    raise SystemExit(code)


def resolve(base, value):
    p = Path(value)
    if p.is_absolute():
        return p
    return Path(base) / p