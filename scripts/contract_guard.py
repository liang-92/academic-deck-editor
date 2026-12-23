"""契约守卫：解析 output_contract 并校验 result.json，缺字段非零退出。

用法：
    python scripts/contract_guard.py --case case.json --result work/result.json [--index work/paper_index.json]
返回：
    stdout 一行 JSON {ok, errors, checks}
退出码：
    0 通过；1 不通过（调用方可用退出码判定，不能只看日志）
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

# required_fields 的期望类型（契约按 JSON 类型判缺失；null 一律视为缺失）。
FIELD_TYPES = {
    "case_id": str,
    "status": str,
    "pptx_path": str,
    "pdf_path": str,
    "page_count": int,
    "planned_page_count": int,
    "pdf_page_count": int,
    "page_count_source": str,
    "pages": list,
    "artifacts": dict,
    "failures": list,
    "uncertainties": list,
    "limits": list,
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

    # 契约口径：required_fields 里存在但为 null 的键按缺失处理，因此这里
    # 既查存在性也查非空性；失败出口必须写显式占位（not_generated / 0 / []）。
    for field in contract["required_fields"]:
        if field not in result:
            errors.append("result.json 缺少字段 %s" % field)
        elif result[field] is None:
            errors.append("字段 %s 为 null（契约按缺失处理；失败出口请写显式占位）" % field)
    for field, want in FIELD_TYPES.items():
        if field in result and result[field] is not None and not isinstance(result[field], want):
            errors.append("字段 %s 类型错误：期望 %s，实际 %s" % (field, want.__name__, type(result[field]).__name__))
        if want is int and isinstance(result.get(field), bool):
            errors.append("字段 %s 不能是布尔值" % field)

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

    # 页数语义（对齐契约）：顶层 page_count 是最终成稿页数，必须等于最终 PPTX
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
    # not_generated 是失败出口的显式哨兵，等价于“没有该产物”，不参与路径存在性检查。
    pptx_missing = (not pptx) or str(pptx) == common.NOT_GENERATED
    pdf_missing = (not pdf) or str(pdf) == common.NOT_GENERATED
    pptx_pages = common.pptx_page_count(pptx) if not pptx_missing else None
    if source == "pptx":
        if pptx_pages is None:
            errors.append("page_count_source=pptx 但 pptx_path 缺失或不可读取")
        elif page_count != pptx_pages:
            errors.append("page_count_source=pptx 但 page_count=%r 与 PPTX 实际页数 %r 不一致" % (page_count, pptx_pages))
    elif pptx_pages is not None:
        errors.append("最终 PPTX 存在（%d 页）时 page_count_source 必须为 pptx，实际 %r" % (pptx_pages, source))
    if source == "pdf":
        if pdf_missing:
            errors.append("page_count_source=pdf 但 pdf_path 未指向真实文件（%r）" % (pdf,))
        if pdf_count is None:
            errors.append("page_count_source=pdf 但 pdf_page_count 为 null")
        elif page_count != pdf_count:
            errors.append("page_count_source=pdf 但 page_count=%r 与 pdf_page_count=%r 不一致" % (page_count, pdf_count))
    if source == "none":
        if page_count != 0:
            errors.append("page_count_source=none 但 page_count=%r 非 0" % (page_count,))
        if pptx_pages is not None or not pdf_missing:
            errors.append("page_count_source=none 但 pptx/pdf 仍指向真实产物")
        if not pptx_missing or not pdf_missing:
            errors.append("page_count_source=none 但 pptx_path / pdf_path 不是 not_generated 哨兵")
    if pdf_count is not None:
        if not isinstance(pdf_count, int) or isinstance(pdf_count, bool) or pdf_count < 0:
            errors.append("pdf_page_count=%r 非法，应为非负整数或 null" % (pdf_count,))
        elif pdf_missing:
            if pdf_count != 0:
                errors.append("未生成 PDF（pdf_path=%r）时 pdf_page_count 必须为 0，实际 %r" % (pdf, pdf_count))
        elif page_count != pdf_count:
            codes = {f.get("code") for f in (result.get("failures") or []) if isinstance(f, dict)}
            if "PAGE_COUNT_MISMATCH" not in codes and "PAGE_COUNT_MISMATCH" not in set(result.get("limits") or []):
                errors.append("pdf_page_count=%r 与最终成稿 page_count=%r 不一致但未记录 PAGE_COUNT_MISMATCH" % (pdf_count, page_count))

    if not pptx_missing and not Path(pptx).exists():
        errors.append("pptx_path 不存在：%s" % pptx)
    if pptx_missing and result.get("status") != "failed" and source == "pptx":
        errors.append("非 failed 状态下 pptx_path 不能为空")
    if not pdf_missing and not Path(pdf).exists():
        errors.append("pdf_path 不存在：%s" % pdf)
    if pdf_missing and not ({"NO_RENDERER", "PIPELINE_ABORTED"} & set(result.get("limits") or [])):
        errors.append("pdf_path 未生成但 limits 未声明 NO_RENDERER / PIPELINE_ABORTED")
    if pptx_missing and pdf_missing and result.get("status") != "failed":
        errors.append("pptx 与 pdf 均未生成时 status 必须为 failed，实际 %r" % (result.get("status"),))
    if pdf_missing and result.get("status") == "failed" and not any(
        str(item).startswith("no_deck_generated:") for item in (result.get("limits") or [])
    ):
        errors.append("失败出口 limits 缺少 no_deck_generated:<CODE> 说明")

    artifacts = result.get("artifacts")
    if isinstance(artifacts, dict):
        for name, path in artifacts.items():
            if path is None:
                continue
            if str(path) == common.NOT_GENERATED:
                errors.append("artifacts.%s 不能用 not_generated 占位，未生成请置 null 或删除该键" % name)
            elif not Path(path).exists():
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

    status_detail = result.get("status_detail")
    if isinstance(status_detail, dict):
        if result.get("status") == "ok" and status_detail.get("blocking_codes"):
            errors.append(
                "status=ok 但 status_detail.blocking_codes 非空：%r" % (status_detail.get("blocking_codes"),)
            )
        delivery_status = status_detail.get("delivery_status")
        if delivery_status is not None and delivery_status not in ("ok", "incomplete", "failed"):
            errors.append("status_detail.delivery_status=%r 非法" % (delivery_status,))
        audit_status = status_detail.get("audit_status")
        if audit_status is not None and audit_status not in ("ok", "warnings"):
            errors.append("status_detail.audit_status=%r 非法" % (audit_status,))
        verification_status = status_detail.get("verification_status")
        if verification_status is not None and verification_status not in ("verified", "unverified", "stub_unverified"):
            errors.append("status_detail.verification_status=%r 非法" % (verification_status,))
        # 有效成稿 + 审计/验证受限时允许 status=ok：只要求 ok 不带阻断码，不要求 warnings 为空。

    return {"ok": not errors, "errors": errors, "checks": ["required_fields", "required_fields_non_null", "field_types", "enums", "page_keys", "paths", "artifacts", "anchors", "schema", "page_count_semantics", "delivery_audit_verification_split"]}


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