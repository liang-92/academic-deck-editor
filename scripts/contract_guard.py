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

    pptx = result.get("pptx_path")
    if pptx and not Path(pptx).exists():
        errors.append("pptx_path 不存在：%s" % pptx)
    if not pptx and result.get("status") != "failed":
        errors.append("非 failed 状态下 pptx_path 不能为空")
    pdf = result.get("pdf_path")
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

    return {"ok": not errors, "errors": errors, "checks": ["required_fields", "enums", "page_keys", "paths", "anchors", "schema"]}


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