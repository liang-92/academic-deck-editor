"""第二步：按场景（组会/开题/中期/答辩/评审）生成第一版学术演示稿骨架。

同一份材料，不同场景的取舍不同：页数预算、证据页数量、是否要“计划/下一步”。
骨架只做取舍与页序，不做美化；后续用 edit_page.py 做局部编辑。

用法：
    python scripts/deck_skeleton.py --case case.json --work work [--profile group_meeting] [--out work/deck.pptx]
输出：
    work/page_plan.json、work/deck.pptx、work/deck_snapshot.json，并写入 history 的 v1
返回：
    stdout 一行 JSON {profile, pages, evidence_pages, bullets}
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common
import deck_state
from common import TextMeasurer, norm_space, split_sentences, write_json

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

EMU = 12700
FONT_STEPS = [28, 26, 24, 22, 20, 18, 17, 16]
LAYOUT_HINTS = {
    "title_slide": ["title slide", "标题幻灯片", "标题页"],
    "title_content": ["title and content", "标题和内容", "内容和标题", "正文"],
}
SCHEMATIC_RE = __import__("re").compile(r"(示意|流程|路线|架构|框架|方案|装置图|流程图)")

PROFILES = {
    "group_meeting": {"slots": ["problem", "method", "evidence:2", "conclusion"], "max_pages": 8, "bullets": 4},
    "opening": {"slots": ["problem", "method", "plan", "expected"], "max_pages": 10, "bullets": 4},
    "midterm": {"slots": ["problem", "method", "evidence:2", "plan", "conclusion"], "max_pages": 12, "bullets": 4},
    "defense": {"slots": ["problem", "method", "evidence:3", "conclusion", "limitation"], "max_pages": 16, "bullets": 5},
    "review": {"slots": ["problem", "method", "evidence:2", "conclusion"], "max_pages": 12, "bullets": 5},
}

SECTION_KEYWORDS = {
    "problem": ["引言", "前言", "背景", "introduction", "摘要", "abstract"],
    "method": ["材料与方法", "方法", "methods", "method", "模型", "approach", "实验设计"],
    "plan": ["计划", "方案", "技术路线", "下一步", "工作安排", "plan", "future"],
    "expected": ["预期", "目标", "意义", "创新", "expected", "goal"],
    "conclusion": ["结论", "总结", "conclusion", "讨论", "discussion"],
    "limitation": ["局限", "不足", "展望", "limitation", "future"],
}

ROLE_LABEL = {
    "cover": "题目页",
    "problem": "问题与动机",
    "method": "方法与设计",
    "evidence": "关键结果",
    "plan": "计划与安排",
    "expected": "预期与意义",
    "conclusion": "结论",
    "limitation": "局限与展望",
}


def pt(v):
    return Emu(int(round(v * EMU)))


def theme_fonts(prs):
    import re

    major, minor = "Calibri", "Calibri"
    for part in prs.part.package.iter_parts():
        if str(part.partname).endswith("theme1.xml"):
            xml = part.blob.decode("utf-8", "ignore")
            m = re.search(r"<a:majorFont>.*?<a:latin typeface=\"([^\"]*)\"", xml, re.S)
            if m and m.group(1):
                major = m.group(1)
            m = re.search(r"<a:minorFont>.*?<a:latin typeface=\"([^\"]*)\"", xml, re.S)
            if m and m.group(1):
                minor = m.group(1)
            break
    return major, minor


def find_layout(prs, kind):
    for layout in prs.slide_layouts:
        name = (layout.name or "").lower()
        if any(h.lower() in name for h in LAYOUT_HINTS[kind]):
            return layout
    return prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else prs.slide_layouts[-1]


def ph(slide, types):
    for shape in slide.placeholders:
        try:
            if shape.placeholder_format.type in types:
                return shape
        except ValueError:
            continue
    return None


def fill(shape, lines, font, size, bold=False):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.clear()
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(6)
        run = p.add_run()
        run.text = line
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold


def best_size(measurer, lines, width, height, ceiling=26):
    need, size = 0.0, FONT_STEPS[-1]
    for size in FONT_STEPS:
        if size > ceiling:
            continue
        need = sum(measurer.lines_needed(line or " ", size, width) * size * 1.32 + 6 for line in lines)
        if need <= height:
            return size
    return size


def trim(text, limit=54):
    text = norm_space(text)
    if len(text) <= limit:
        return text
    cut = text[: limit + 1]
    for sep in ("，", "；", "、", ",", ";"):
        pos = cut.rfind(sep)
        if pos > limit * 0.45:
            return cut[:pos].rstrip("，；、,; ")
    return cut[:limit]


def pick_bullets(text, limit):
    sents = [s for s in split_sentences(text) if 12 <= len(s) <= 140]
    scored = sorted(enumerate(sents), key=lambda kv: (-(len(common.find_numbers(kv[1])) * 3 + (2 if 18 <= len(kv[1]) <= 70 else 0)), kv[0]))
    out, seen = [], []
    for _, sent in scored:
        if len(out) >= limit:
            break
        if any(common.overlap_pairs(sent, s) > 6 for s in seen):
            continue
        out.append(trim(sent))
        seen.append(sent)
    return out


def choose_section(index, keywords, used):
    best, score0 = None, 0.0
    for sec in index["sections"]:
        if sec["id"] in used or len(sec.get("text", "")) < 30:
            continue
        title = sec["title"].lower()
        score = 0.0
        for pos, kw in enumerate(keywords):
            if kw.lower() in title:
                score = max(score, (len(keywords) - pos) * 2.0)
        if score > score0:
            best, score0 = sec, score
    return best


def evidence_items(index):
    items = []
    for fig in index["figures"]:
        if fig["kind"] == "missing":
            continue
        items.append(
            {
                "kind": "fig",
                "id": fig["id"],
                "number": fig["number"],
                "asset": fig.get("asset"),
                "asset_status": fig.get("asset_status"),
                "page": fig["page"],
                "caption": fig["caption"],
                "schematic": bool(SCHEMATIC_RE.search(fig["caption"])),
            }
        )
    for tab in index["tables"]:
        if tab.get("kind") == "table_unsupported":
            continue
        mode = tab.get("table_mode")
        has_grid = bool(tab.get("columns") and tab.get("rows"))
        if not (has_grid or mode == "image_crop" or mode == "text_unavailable"):
            continue
        items.append(
            {
                "kind": "tab",
                "id": tab["id"],
                "number": tab["number"],
                "asset": tab.get("asset"),
                "asset_status": tab.get("asset_status"),
                "table_mode": mode,
                "page": tab["page"],
                "caption": tab["caption"],
                "schematic": False,
            }
        )
    data = [it for it in items if not it["schematic"]]
    data.sort(key=lambda it: (it["page"], it["number"]))
    return data


def extra_anchors(index, bullets, have):
    """要点若取自图注上下文而非图注本身，把提供该句的章节补成第二锚点。"""
    def flat(text):
        return re.sub(r"[，。；、,.;%\s]", "", text or "")

    pool = {sec["id"]: flat(sec.get("text", "")) for sec in index["sections"]}
    extra, known = [], list(have)
    for bullet in bullets:
        core = flat(bullet)[:12]
        if not core:
            continue
        if any(core in flat(index["anchors"].get(a, {}).get("text", "")) for a in known):
            continue
        for sid, text in pool.items():
            if core in text and sid not in known:
                extra.append(sid)
                known.append(sid)
                break
    return extra


def cap_notes(notes, limit):
    if limit is None:
        return notes
    out = {}
    remaining = max(12, int(limit))
    for key in ("transition", "emphasis", "backup"):
        text = (notes or {}).get(key, "") or ""
        if len(text) > remaining:
            text = text[: max(0, remaining - 1)] + "…"
        out[key] = text
        remaining = max(0, remaining - len(text))
    return out


def build_plan(index, case, profile_name):
    profile = PROFILES.get(profile_name) or PROFILES["group_meeting"]
    target_pages = case["deck"].get("target_pages") or case["deck"].get("template_pages")
    time_pages = common.time_suggested_pages(case["deck"])
    if target_pages:
        budget = int(target_pages)
    else:
        budget = min(int(profile["max_pages"]), int(case["deck"]["max_pages"]))
        if time_pages is not None:
            budget = min(budget, time_pages)
    bullets_max = int(profile["bullets"])
    title = trim(index["paper"].get("title_guess") or case.get("title") or "研究进展汇报", 46)
    used_sections, used_texts = set(), []
    pages = [
        {
            "index": 1,
            "role": "cover",
            "title": title,
            "claim": "汇报主线：%s" % trim(title, 32),
            "bullets": [
                "%s · %s" % (case.get("venue", "课题组"), ROLE_LABEL.get(profile_name, profile_name)),
            ],
            "figure": None,
            "anchor_ids": [index["sections"][0]["id"]] if index["sections"] else [],
            "profile": profile_name,
        }
    ]
    ev = evidence_items(index)
    ev_cursor = 0
    for slot in profile["slots"]:
        if slot.startswith("evidence:"):
            want = int(slot.split(":")[1])
            for _ in range(want):
                if ev_cursor >= len(ev) or len(pages) >= budget:
                    break
                item = ev[ev_cursor]
                ev_cursor += 1
                anchor = index["anchors"].get(item["id"], {})
                caption = __import__("re").sub(r"^\s*(图|Figure|Fig\.?|表|Table)\s*[0-9.\-]+\s*[：:.、]?\s*", "", item["caption"]).strip()
                bullets = pick_bullets(anchor.get("context") or anchor.get("text", ""), 3)
                if not bullets:
                    bullets = [trim(caption)]
                anchor_ids = [item["id"]] + extra_anchors(index, bullets, [item["id"]])
                pages.append(
                    {
                        "index": len(pages) + 1,
                        "role": "evidence",
                        "title": ("图 %s " if item["kind"] == "fig" else "表 %s ") % item["number"] + trim(caption, 26),
                        "claim": trim(bullets[0], 34),
                        "bullets": bullets[:3],
                        "figure": {"anchor_id": item["id"], "asset": item.get("asset"), "number": item["number"], "kind": item["kind"], "caption": item["caption"], "page": item["page"]},
                        "anchor_ids": anchor_ids,
                    }
                )
                used_texts.extend(bullets)
        else:
            sec = choose_section(index, SECTION_KEYWORDS.get(slot, [slot]), used_sections)
            if sec is None or len(pages) >= budget:
                continue
            bullets = [b for b in pick_bullets(sec["text"], bullets_max + 2) if not any(common.overlap_pairs(b, u) > 6 for u in used_texts)][:bullets_max]
            if not bullets:
                continue
            pages.append(
                {
                    "index": len(pages) + 1,
                    "role": slot,
                    "title": trim(sec["title"], 32),
                    "claim": trim(bullets[0], 34),
                    "bullets": bullets,
                    "figure": None,
                    "anchor_ids": [sec["id"]],
                }
            )
            used_sections.add(sec["id"])
            used_texts.extend(bullets)

    if not any(p["role"] == "conclusion" for p in pages):
        sec = choose_section(index, SECTION_KEYWORDS["conclusion"], used_sections)
        if sec is not None and len(pages) < budget:
            bullets = pick_bullets(sec["text"], bullets_max)
            if bullets:
                pages.append(
                    {
                        "index": len(pages) + 1,
                        "role": "conclusion",
                        "title": trim(sec["title"], 32),
                        "claim": trim(bullets[0], 34),
                        "bullets": bullets,
                        "figure": None,
                        "anchor_ids": [sec["id"]],
                    }
                )

    while target_pages and len(pages) < budget:
        added = False
        for sec in index["sections"]:
            if sec["id"] in used_sections or len(sec.get("text", "")) < 60:
                continue
            bullets = [b for b in pick_bullets(sec["text"], bullets_max) if not any(common.overlap_pairs(b, u) > 6 for u in used_texts)]
            if not bullets:
                continue
            pages.append(
                {
                    "index": len(pages) + 1,
                    "role": "backup",
                    "title": trim(sec["title"], 32),
                    "claim": trim(bullets[0], 34),
                    "bullets": bullets[:bullets_max],
                    "figure": None,
                    "anchor_ids": [sec["id"]],
                }
            )
            used_sections.add(sec["id"])
            used_texts.extend(bullets)
            added = True
            break
        if not added:
            break

    coverage = enforce_coverage(index, case, profile_name, budget, pages)

    for i, page in enumerate(pages, start=1):
        page["index"] = i
        page.setdefault("notes", {"transition": "", "emphasis": "", "backup": ""})
        page["notes"] = cap_notes(page["notes"], common.notes_char_limit(case["deck"], len(pages)))
    return {
        "coverage": coverage,
        "deck": {
            "title": title,
            "profile": profile_name,
            "max_pages": budget,
            "used_pages": len(pages),
            "lang": case["deck"]["lang"],
            "target_pages": target_pages,
            "time": {
                "time_minutes": case["deck"].get("time_minutes"),
                "minutes_per_page": case["deck"].get("minutes_per_page", 1.0),
                "suggested_pages": time_pages,
                "notes_char_limit": common.notes_char_limit(case["deck"], len(pages)),
                "time_budget_applied": bool(time_pages is not None and not target_pages),
                "priority": "target_pages > template_pages > time_suggested_pages > max_pages",
            },
        },
        "pages": pages,
    }


def _pad_rows(rows):
    if not rows:
        return []
    width = max(len(r) for r in rows)
    return [list(r) + [""] * (width - len(r)) for r in rows]



def _evidence_page_from_item(index, item, page_index, profile_name):
    caption = re.sub(r"^\s*(图|Figure|Fig\.?|表|Table)\s*[0-9.\-]+\s*[：:.、]?\s*", "", item["caption"]).strip()
    anchor = index["anchors"].get(item["id"], {})
    bullets = pick_bullets(anchor.get("context") or anchor.get("text", ""), 3)
    if not bullets:
        bullets = [trim(caption)]
    anchor_ids = [item["id"]] + extra_anchors(index, bullets, [item["id"]])
    return {
        "index": page_index,
        "role": "evidence",
        "title": ("图 %s " if item["kind"] == "fig" else "表 %s ") % item["number"] + trim(caption, 26),
        "claim": trim(bullets[0], 34),
        "bullets": bullets[:3],
        "figure": {
            "anchor_id": item["id"], "asset": item.get("asset"), "asset_status": item.get("asset_status"),
            "table_mode": item.get("table_mode"), "number": item["number"],
            "kind": item["kind"], "caption": item["caption"], "page": item["page"],
        },
        "anchor_ids": anchor_ids,
        "profile": profile_name,
    }


def _paper_key_numbers(index):
    """论文关键数字：摘要/背景/结果/讨论/结论中的带单位数值与图注数值。

    方法段的试剂用量/温度等操作参数不纳入“关键结果数字”覆盖（它们已保留在正文 bullet 中），
    避免把实验步骤参数误判为必须逐个贴页的结论数字。
    """
    toks = set()
    unit_re = re.compile(
        r"(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)\s*"
        r"(%|‰|mg/L|g/L|μg/L|ug/L|mg|g|mL|L|℃|°C|eV|m²/g|m2/g|m/g|cm/g|cm³/g|cm3/g|nm|μm|um|mm|min|h|W|kW|mW|rpm)"
    )
    key_sec_re = re.compile(r"摘要|背景|引言|结果|讨论|结论|abstract|introduction|background|result|discussion|conclusion", re.I)
    pool = [sec.get("text", "") for sec in index.get("sections", []) if key_sec_re.search(sec.get("title", "") or "")]
    pool += [f.get("caption", "") for f in index.get("figures", [])]
    for text in pool:
        for m in unit_re.finditer(text):
            toks.add(m.group(1))
    return sorted(toks, key=lambda x: (-len(x), x))

def _plan_text(page):
    parts = [page.get("title", ""), page.get("claim", "")] + list(page.get("bullets", []))
    return norm_space(" ".join(parts))


def _find_sentence_for_number(index, token):
    pat = re.compile(r"(?<![A-Za-z0-9.])%s(?![0-9])" % re.escape(token))
    for sec in index.get("sections", []):
        for sent in split_sentences(sec.get("text", "")):
            if pat.search(sent):
                return sec["id"], sent
    for tab in index.get("tables", []):
        for row in tab.get("grid_rows", []):
            joined = " ".join(row)
            if pat.search(joined):
                return tab["id"], joined
    for fig in index.get("figures", []):
        if pat.search(fig.get("caption", "")):
            return fig["id"], fig["caption"]
    return None, ""


def enforce_coverage(index, case, profile_name, budget, pages):
    """生成前覆盖检查：图表锚点与论文关键数字必须落到计划页，否则补页/替换或记录 failure。"""
    coverage = {"figures_missing": [], "tables_missing": [], "tables_unsupported": [], "paper_numbers_missing": [], "repairs": [], "failures": [], "figures_omitted": []}
    for tab in index.get("tables", []):
        if tab.get("kind") == "table_unsupported":
            coverage["tables_unsupported"].append({"id": tab["id"], "page": tab.get("page"), "reasons": tab.get("unsupported_reasons", [])})
    ev = evidence_items(index)
    # 1) 图表覆盖：缺图/表时替换末尾非封面非证据页，或在不超 max_pages 时追加
    coverage["figures_omitted"] = []
    for item in ev:
        present = any((p.get("figure") or {}).get("anchor_id") == item["id"] for p in pages)
        if present:
            continue
        # 表格必须落页（漏表=阻断 failure）；text_unavailable 仅保留题注，不作必需表缺失阻断。
        if item["kind"] != "tab" or item.get("table_mode") == "text_unavailable":
            coverage["figures_omitted"].append(item["id"])
            continue
        new_page = _evidence_page_from_item(index, item, len(pages) + 1, profile_name)
        replace_idx = None
        if len(pages) >= budget:
            for i in range(len(pages) - 1, 0, -1):
                if pages[i]["role"] not in ("cover", "evidence"):
                    replace_idx = i
                    break
        if replace_idx is not None:
            pages[replace_idx] = new_page
            coverage["repairs"].append({"action": "replace", "index": replace_idx + 1, "anchor": item["id"]})
        else:
            max_pages = int(case["deck"].get("max_pages") or budget or len(pages) + 1)
            if len(pages) < max_pages:
                pages.append(new_page)
                coverage["repairs"].append({"action": "append", "index": len(pages), "anchor": item["id"]})
            else:
                coverage["tables_missing"].append(item["id"])
                coverage["failures"].append({"code": "TABLE_MISSING", "detail": item["id"]})
    # 证据页按原论文顺序排列（图1在表1前），保证编辑目标页稳定
    ev_order = {it["id"]: i for i, it in enumerate(ev)}
    ev_slots = [i for i, p in enumerate(pages) if p.get("role") == "evidence"]
    sorted_pages = sorted((pages[i] for i in ev_slots), key=lambda p: ev_order.get((p.get("figure") or {}).get("anchor_id"), 999))
    for i, pg in zip(ev_slots, sorted_pages):
        pages[i] = pg
    # 2) 论文关键数字覆盖：优先补到表页/非 compress 目标页，保留数字来源锚点
    key_numbers = _paper_key_numbers(index)
    compress_pages = {
        int(e.get("page"))
        for e in (case.get("edits") or [])
        if isinstance(e, dict) and e.get("op") == "compress" and isinstance(e.get("page"), int)
    }
    for token in key_numbers:
        if any(token in _plan_text(p) for p in pages):
            continue
        sid, sent = _find_sentence_for_number(index, token)
        if not sent:
            coverage["paper_numbers_missing"].append(token)
            coverage["failures"].append({"code": "PAPER_NUMBER_MISSING", "detail": token})
            continue
        bullet = trim(sent, 62)
        if token not in bullet:
            bullet = trim(token + "：" + sent, 62)
        candidates = [i for i, p in enumerate(pages) if p["role"] == "evidence" and (p.get("figure") or {}).get("kind") == "tab"]
        candidates += [i for i, p in enumerate(pages) if (i + 1) not in compress_pages and p["role"] != "cover"]
        candidates += [i for i, p in enumerate(pages) if p["role"] != "cover"]
        done = False
        for i in candidates:
            pg = pages[i]
            if any(common.overlap_pairs(bullet, b) > 12 for b in pg.get("bullets", [])):
                continue
            replaced = None
            if len(pg.get("bullets", [])) >= 5:
                # 页面已满：替换最后一条不含关键数字的普通要点，保证关键数字不被挤出
                key_re = re.compile(r"\d+(?:\.\d+)?")
                for j in range(len(pg["bullets"]) - 1, -1, -1):
                    if not key_re.search(pg["bullets"][j]):
                        replaced = pg["bullets"][j]
                        pg["bullets"][j] = bullet
                        break
                if replaced is None:
                    continue
            else:
                pg.setdefault("bullets", []).append(bullet)
            if sid and sid not in pg.setdefault("anchor_ids", []):
                pg["anchor_ids"].append(sid)
            coverage["repairs"].append({"action": "add_number_bullet", "index": i + 1, "token": token, "bullet": bullet, "anchor": sid, "replaced": replaced})
            done = True
            break
        if not done:
            coverage["paper_numbers_missing"].append(token)
            coverage["failures"].append({"code": "PAPER_NUMBER_NOT_PLACED", "detail": token})
    for i, pg in enumerate(pages, start=1):
        pg["index"] = i
    return coverage

def parse_table(text):
    """解析表格文本：支持 Markdown 管道表、对齐表、短表（>=2 行）和不齐列。"""
    raw = [l.strip() for l in (text or "").split("\n") if l.strip()]
    if not raw:
        return []
    # 1) Markdown 管道表 / 对齐表
    pipe_lines = [l for l in raw if "|" in l]
    if len(pipe_lines) >= 2:
        rows = []
        for l in pipe_lines:
            cells = [norm_space(c) for c in l.strip().strip("|").split("|")]
            if cells and all(re.fullmatch(r":?-{2,}:?", c or "") for c in cells):
                continue
            rows.append(cells)
        if len(rows) >= 2:
            return _pad_rows(rows)
    # 2) 制表符或整行等宽列文本
    lines = []
    for l in raw:
        if "\t" in l:
            lines.extend([c.strip() for c in l.split("\t") if c.strip()])
        else:
            lines.append(l)
    if len(lines) < 2:
        return []
    numeric = re.compile(r"^[-+]?[0-9]+([.,][0-9]+)?\s*(%|mg/L|g/L|mL|mg|g|℃|天|例|名|个)?$")

    def is_num(value):
        return bool(numeric.match(value.strip()))

    total = len(lines)
    best = None
    for cols in range(2, 9):
        if cols > total:
            break
        if total % cols:
            continue
        rows = [lines[i:i + cols] for i in range(0, total, cols)]
        if len(rows) < 2 or any(is_num(c) for c in rows[0]):
            continue
        data = rows[1:]
        label_col = sum(1 for r in data if not is_num(r[0])) / len(data)
        num_fill = sum(1 for r in data for c in r[1:] if is_num(c)) / max(1, len(data) * (cols - 1))
        key = (label_col + num_fill, -cols)
        if best is None or key > best[0]:
            best = (key, rows)
    if best is not None:
        return best[1]
    # 3) 末尾短表兜底：若前若干行是表头（含 2+ 非数字单元格），按该列数切分并补齐
    head = next((i for i, l in enumerate(lines) if i > 0 and is_num(l)), 0)
    if head >= 2:
        head = min(head, 6)
        rows = [lines[i:i + head] for i in range(0, total, head)]
        rows = [r for r in rows if len(r) == head]
        if len(rows) >= 2:
            return rows
    return []


def add_table(slide, rows, left, top, width, height, font):
    shape = slide.shapes.add_table(len(rows), len(rows[0]), pt(left), pt(top), pt(width), pt(height))
    table = shape.table
    col_w = width / len(rows[0])
    for i in range(len(rows[0])):
        table.columns[i].width = pt(col_w)
    row_h = max(18.0, height / len(rows))
    for r, row in enumerate(rows):
        table.rows[r].height = pt(row_h)
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = val
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(10)
                    run.font.name = font
                    run.font.bold = r == 0
    return shape


def add_caption(slide, figure, left, width, font, slide_h, note=""):
    cap = slide.shapes.add_textbox(pt(left), pt(slide_h - 74), pt(width), pt(26))
    cap.name = "T_caption"
    cap.text_frame.word_wrap = True
    raw = re.sub(r"^\s*(图|Figure|Fig\.?|表|Table)\s*[0-9.\-]+\s*[：:.、]?\s*", "", norm_space(figure.get("caption", "")))
    label = "表" if figure.get("kind") == "tab" else "图"
    text = "%s %s %s（源：第 %s 页）" % (label, figure.get("number", ""), raw[:60], figure.get("page", "?"))
    if note:
        text = text + "，" + note
    cap.text_frame.text = text[:170]
    for p in cap.text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(9)
            r.font.name = font


def render(plan, template, work, out_path, index=None):
    prs = Presentation(str(template))
    major, minor = theme_fonts(prs)
    slide_w, slide_h = prs.slide_width / EMU, prs.slide_height / EMU
    margin = 46.0
    measurer = TextMeasurer()
    from PIL import Image

    table_texts = {}
    table_rows_by_id = {}
    for tab in (index or {}).get("tables", []):
        table_texts[tab["id"]] = tab.get("text", "")
        grid_rows = tab.get("grid_rows") or []
        if not grid_rows and tab.get("columns"):
            grid_rows = [tab.get("columns") or []] + (tab.get("rows") or [])
        if len(grid_rows) >= 2 and len(grid_rows[0]) >= 2:
            table_rows_by_id[tab["id"]] = grid_rows

    for page in plan["pages"]:
        cover = page["role"] == "cover"
        layout = find_layout(prs, "title_slide" if cover else "title_content")
        slide = prs.slides.add_slide(layout)
        title_ph = ph(slide, [PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE])
        body_ph = ph(slide, [PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE])

        t_size = 34 if cover else 24
        t_top = 104.0 if cover else 42.0
        t_w = slide_w - 2 * margin
        t_lines = measurer.lines_needed(page["title"] or " ", t_size, t_w - 14.4)
        t_h = t_lines * t_size * 1.30 + 26
        if title_ph is not None:
            title_ph.left, title_ph.top, title_ph.width, title_ph.height = pt(margin), pt(t_top), pt(t_w), pt(t_h)
            fill(title_ph, [page["title"]], major, t_size, bold=True)
        else:
            box = slide.shapes.add_textbox(pt(margin), pt(t_top), pt(t_w), pt(t_h))
            box.name = "T_title"
            fill(box, [page["title"]], major, t_size, bold=True)

        figure = page.get("figure") or {}
        asset = work / figure["asset"] if figure.get("asset") else None
        has_pic = bool(asset and asset.exists())
        rows = []
        if figure.get("kind") == "tab":
            rows = table_rows_by_id.get(figure.get("anchor_id"), [])
            if not rows:
                rows = parse_table(table_texts.get(figure.get("anchor_id"), ""))
        has_side = has_pic or bool(rows)

        body_top = t_top + t_h + (26 if cover else 14)
        body_bottom = slide_h - 54
        body_h = max(80.0, body_bottom - body_top)
        text_w = (slide_w - 2 * margin) * 0.48 - 12 if has_side else slide_w - 2 * margin
        size = 20 if cover else best_size(measurer, page["bullets"], text_w - 14.4, body_h - 14.4, 22)
        if body_ph is not None:
            body_ph.left, body_ph.top, body_ph.width, body_ph.height = pt(margin), pt(body_top), pt(text_w), pt(body_h)
            fill(body_ph, page["bullets"], minor, size)
        else:
            box = slide.shapes.add_textbox(pt(margin), pt(body_top), pt(text_w), pt(body_h))
            box.name = "T_body"
            fill(box, page["bullets"], minor, size)

        if has_side:
            area_left = margin + text_w + 22
            area_w = slide_w - margin - area_left
            if has_pic:
                with Image.open(asset) as img:
                    ratio = img.size[0] / max(1, img.size[1])
                pic_h = min(body_h - 56, area_w / ratio)
                pic_w = pic_h * ratio
                slide.shapes.add_picture(
                    str(asset),
                    pt(area_left + (area_w - pic_w) / 2),
                    pt(body_top + (body_h - 56 - pic_h) / 2),
                    pt(pic_w),
                    pt(pic_h),
                )
                add_caption(slide, figure, area_left, area_w, minor, slide_h)
            else:
                table_h = min(body_h - 56, len(rows) * 28)
                add_table(slide, rows, area_left, body_top, area_w, table_h, minor)
                add_caption(slide, figure, area_left, area_w, minor, slide_h, note="数字取自原表，未重算")
        elif figure and (figure.get("kind") == "tab" or figure.get("asset_status") == "unavailable_no_renderer"):
            add_caption(slide, figure, margin, slide_w - 2 * margin, minor, slide_h, note="图像不可用，仅保留题注与来源页")

        footer = slide.shapes.add_textbox(pt(margin), pt(slide_h - 30), pt(slide_w - 2 * margin), pt(16))
        footer.name = "T_footer"
        footer.text_frame.text = "%s · %d / %d" % (plan["deck"]["title"][:26], page["index"], len(plan["pages"]))
        for p in footer.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(9)
                r.font.name = minor
        if page.get("notes"):
            n = page["notes"]
            text = "\n".join(["过渡：" + n.get("transition", ""), "强调：" + n.get("emphasis", ""), "补充证据：" + n.get("backup", "")]).strip()
            slide.notes_slide.notes_text_frame.text = text
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="work")
    ap.add_argument("--profile", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    case = common.load_case(args.case)
    case_dir = Path(args.case).resolve().parent
    work = Path(args.work).resolve()
    index = common.read_json(work / "paper_index.json")
    profile = args.profile or case["deck"].get("audience") or "group_meeting"
    if profile not in PROFILES:
        profile = "group_meeting"
    plan = build_plan(index, case, profile)
    template = Path(case["template"])
    if not template.is_absolute():
        template = case_dir / template
    out = Path(args.out).resolve() if args.out else work / "deck.pptx"
    render(plan, template, work, out, index)
    write_json(work / "page_plan.json", plan)
    entry = deck_state.record(work, out, "v1 骨架 %s" % profile)
    print(
        json.dumps(
            {
                "profile": profile,
                "pages": len(plan["pages"]),
                "evidence_pages": len([p for p in plan["pages"] if p["role"] == "evidence"]),
                "bullets": sum(len(p["bullets"]) for p in plan["pages"]),
                "version": entry["version"],
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())