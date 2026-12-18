"""契约守卫：解析 output_contract 并校验 result.json，缺字段非零退出。

用法：
    python scripts/contract_guard.py --case case.json --result work/result.json [--index work/paper_index.json]
返回：
    stdout 一行 JSON {ok, errors, checks}
退出码：
    0 通过；1 不通过（平台可用退出码判定，不能只看日志）
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import common

TYPE_MAP = {
    "object": dict,
    "array": list,
    "string": str,
    "integer": int,
    "number": (int, float),
    "boolean": bool,
    "null": type(None),
}


def validate_schema(node, schema, path, errors):
    """极简 JSON Schema 子集：type / required / properties / items / enum / minimum。"""
    if not isinstance(schema, dict):
        return
    expected = schema.get("type")
    if expected:
        types = expected if isinstance(expected, list) else [expected]
        pytypes = tuple(TYPE_MAP[t] for t in types if t in TYPE_MAP)
        if pytypes and not isinstance(node, pytypes):
            errors.append("%s: 期望 %s，实际 %s" % (path, expected, type(node).__name__))
            return
        if "integer" in types and isinstance(node, bool):
            errors.append("%s: 布尔值不能当整数" % path)
    if "enum" in schema and node not in schema["enum"]:
        errors.append("%s: 取值 %r 不在 enum %r" % (path, node, schema["enum"]))
    if "minimum" in schema and isinstance(node, (int, float)) and node < schema["minimum"]:
        errors.append("%s: 小于最小值 %s" % (path, schema["minimum"]))
    if isinstance(node, dict):
        for key in schema.get("required", []):
            if key not in node:
                errors.append("%s: 缺少必需键 %s" % (path, key))
        for key, sub in (schema.get("properties") or {}).items():
            if key in node:
                validate_schema(node[key], sub, "%s.%s" % (path, key), errors)
    if isinstance(node, list) and isinstance(schema.get("items"), dict):
        for idx, item in enumerate(node):
            validate_schema(item, schema["items"], "%s[%d]" % (path, idx), errors)


def guard(case, result_path, index_path=None):
    errors = []
    result = common.read_json(result_path)
    contract = case["output_contract"]

    for field in contract["required_fields"]:
        if field not in result:
            errors.append("result.json 缺少字段 %s" % field)

    for key in ("status",):
        if key in result and result[key] not in contract["status_enum"]:
            errors.append("%s=%r 不在 %r" % (key, result[key], contract["status_enum"]))

    pages = result.get("pages") or []
    if not isinstance(pages, list):
        errors.append("pages 必须是数组")
        pages = []
    for idx, page in enumerate(pages):
        for key in contract["page_required_keys"]:
            if key not in page:
                errors.append("pages[%d] 缺少 %s" % (idx, key))
        if page.get("status") not in contract["page_status_enum"]:
            errors.append("pages[%d].status=%r 非法" % (idx, page.get("status")))
    if result.get("page_count") != len(pages):
        errors.append("page_count=%r 与 pages 长度 %d 不一致" % (result.get("page_count"), len(pages)))
    indices = [p.get("index") for p in pages]
    if indices != list(range(1, len(pages) + 1)):
        errors.append("pages 索引必须从 1 连续编号，实际 %r" % indices)

    # 页数语义（对齐官方契约）：顶层 page_count 是最终成稿页数，必须等于最终 PPTX
    # 实际页数（仅 PDF 时取 PDF 实际页数）；planned_page_count 只记录计划页数。
    source_enum = contract.get("page_count_source_enum") or ["pptx", "pdf", "none"]
    planned = result.get("planned_page_count")
    pdf_count = result.get("pdf_page_count")
    source = result.get("page_count_source")
    page_count = result.get("page_count")
    if not isinstance(page_count, int) or isinstance(page_count, bool) or page_count < 0:
        errors.append("page_count=%r 非法，应为非负整数" % (page_count,))
    if not isinstance(planned, int) or isinstance(planned, bool) or planned < 0:
        errors.append("planned_page_count=%r 非法，应为非负整数" % (planned,))
    if source is not None and source not in source_enum:
        errors.append("page_count_source=%r 不在 %r" % (source, source_enum))
    pptx = result.get("pptx_path")
    pdf = result.get("pdf_path")
    pptx_pages = common.pptx_page_count(pptx) if pptx else None
    if source == "pptx":
        if pptx_pages is None:
            errors.append("page_count_source=pptx 但 pptx_path 缺失或不可读取")
        elif page_count != pptx_pages:
            errors.append("page_count_source=pptx 但 page_count=%r 与 PPTX 实际页数 %r 不一致" % (page_count, pptx_pages))
    elif pptx_pages is not None:
        errors.append("最终 PPTX 存在（%d 页）时 page_count_source 必须为 pptx，实际 %r" % (pptx_pages, source))
    if source == "pdf":
        if pdf_count is None:
            errors.append("page_count_source=pdf 但 pdf_page_count 为 null")
        elif page_count != pdf_count:
            errors.append("page_count_source=pdf 但 page_count=%r 与 pdf_page_count=%r 不一致" % (page_count, pdf_count))
        if not pdf or not Path(pdf).exists():
            errors.append("page_count_source=pdf 但 pdf_path 不存在")
    if source == "none":
        if page_count != 0:
            errors.append("page_count_source=none 但 page_count=%r 非 0" % (page_count,))
        if pptx_pages is not None or (pdf and Path(pdf).exists()):
            errors.append("page_count_source=none 但仍存在有效 pptx/pdf 路径")
    if pdf_count is not None:
        if not isinstance(pdf_count, int) or isinstance(pdf_count, bool) or pdf_count < 0:
            errors.append("pdf_page_count=%r 非法，应为非负整数或 null" % (pdf_count,))
        elif page_count != pdf_count:
            codes = {f.get("code") for f in (result.get("failures") or []) if isinstance(f, dict)}
            if "PAGE_COUNT_MISMATCH" not in codes and "PAGE_COUNT_MISMATCH" not in set(result.get("limits") or []):
                errors.append("pdf_page_count=%r 与最终成稿 page_count=%r 不一致但未记录 PAGE_COUNT_MISMATCH" % (pdf_count, page_count))

    if pptx and not Path(pptx).exists():
        errors.append("pptx_path 不存在：%s" % pptx)
    if not pptx and result.get("status") != "failed" and source == "pptx":
        errors.append("非 failed 状态下 pptx_path 不能为空")
    if pdf and not Path(pdf).exists():
        errors.append("pdf_path 不存在：%s" % pdf)
    if not pdf and not ({"NO_RENDERER", "PIPELINE_ABORTED"} & set(result.get("limits") or [])):
        errors.append("pdf_path 为空但 limits 未声明 NO_RENDERER / PIPELINE_ABORTED")

    for name, path in (result.get("artifacts") or {}).items():
        if path is None:
            continue
        if result.get("status") == "failed" and not Path(path).exists():
            continue
        if not Path(path).exists():
            errors.append("artifacts.%s 不存在：%s" % (name, path))

    if index_path and Path(index_path).exists():
        index = common.read_json(index_path)
        known = set(index.get("anchors", {}))
        for page in pages:
            for anchor in page.get("anchors") or []:
                if anchor not in known:
                    errors.append("第%s页锚点 %s 不在 paper_index.anchors 中" % (page.get("index"), anchor))

    if "result_schema" in contract:
        validate_schema(result, contract["result_schema"], "result", errors)

    return {"ok": not errors, "errors": errors, "checks": ["required_fields", "enums", "page_keys", "paths", "anchors", "schema", "page_count_semantics"]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--result", required=True)
    ap.add_argument("--index", default=None)
    args = ap.parse_args()
    case = common.load_case(args.case)
    report = guard(case, args.result, args.index)
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())