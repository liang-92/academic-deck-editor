# 示例：12 页导入 deck（默认执行 edits，可显式关闭）与 1 页导入/越界拒绝

示例输入全部由纯代码生成，包内不携带 PPTX/PDF。先在包根目录生成夹具：

```text
$ python examples/make_demo.py --out examples/_fixtures
{"out": ".../examples/_fixtures", "template": ".../template.pptx", "decks": {"bad_deck_12p.pptx": {"path": "...", "pages": 12}, "bad_deck_1p.pptx": {"path": "...", "pages": 1}}, ...}
```

`examples/_fixtures` 与 `examples/_run` 是生成/运行产物，合规扫描时排除。

## 12 页 starting_deck + 3 条 edits（主用例）

`examples/case_exp.json` 显式声明 `"apply_edits": true`（兼容写法），导入 12 页 deck 后执行 retitle 第 2 页、set_notes 第 1 页、compress 第 3 页三条编辑并记录 `edit_apply`/`edit_log`/`page_diff`。导入路径默认执行非空 `case["edits"]`：移除 `apply_edits` 字段后同样 3/3 生效、version=2、`status=ok`；显式 `apply_edits=false` 或 `edits` 为空/缺失时只改版式不改内容，`status=ok`、version=1、`edits_requested=0`、`limits` 含 `STARTING_DECK_IMPORT_ONLY`。该 case 显式包含 `output_contract`（`required_fields`、`status_enum`、`page_status_enum`、`page_required_keys`、`page_count_source_enum`，与 `scripts/contract_guard.py` 及实际 `result.json` 必需字段一致），可用 `python scripts/contract_guard.py --case examples/case_exp.json --result <work>/result.json` 复核最终含 `guard` 的 `result.json`，返回码 0 表示契约通过。`required_fields` 含 `planned_page_count`/`pdf_page_count`/`page_count_source`。

```text
$ python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run/12p
{"status": "ok", "pages": 12, "layout_changes": 12, "content_pass": true, "edits_requested": 3, "edits_applied": 3, "edits_rejected": 0, "export_ok": true, "guard": true, "errors": []}
```

result.json 关键字段：`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`page_count_source="pptx"`、`version=2`、`edits_requested=3`、`edits_applied=3`、`edits_rejected=0`、`export_ok=true`、`guard=true`、`preview_ok=true`；`page_diffs[0]` 指向 `diff_v1_v2.json`，`pages_from=12`、`pages_to=12`，`pages_changed=[1,2,3]`、`pass=true`；`history_audit.chain_ok=true`（2 版快照/备份 digest 一致）；`edit_trace.ok=true`、`shape_isolation_ok=true`；`page_gold.pass_rate=1.0`（37 项检查）；`export.checks={page_count:true,fonts:true,images:true,bounds:true}`、`export.pdf_sha256` 由当次导出的 `deck.pdf` 实际计算并写入 `result.json`（PDF 含生成时间元数据，不在文档中固定哈希）。

版面对比（`edit_log.json.layout`）：位移 0、非目标页位移 0、字号变化 0、行距变化 0、`pass=true`；压缩页只改文本长度，正文框几何与字号保持不变。

## 1 页 starting_deck（空 edits 导入；未写 apply_edits 的越界编辑默认执行但不降级）

示例夹具 `examples/_fixtures/cases/case_starting_deck_1p.json` 不含 edits（空编辑），导入：

```text
$ python scripts/run_pipeline.py --case examples/_fixtures/cases/case_starting_deck_1p.json --work examples/_run/1p
{"status": "ok", "pages": 1, "layout_changes": 1, "content_pass": true, "edits_requested": 0, "edits_applied": 0, "edits_rejected": 0, "export_ok": true, "guard": true, "errors": []}
```

result.json：`status=ok`、`page_count=1`、`planned_page_count=1`、`pdf_page_count=1`、`page_count_source="pptx"`、`version=1`、`edits_requested=0`、`edits_applied=0`、`edits_rejected=0`、`limits=["STARTING_DECK_IMPORT_ONLY"]`。自测另构造 1p 越界编辑用例，且不写 `apply_edits`：默认执行 retitle 第 2 页，`edit_page` 拒绝该条并写 `rejected=[{"reason":"PAGE_NOT_FOUND"}]`，`edits_requested=1`、`edits_applied=0`、`edits_rejected=1`、`edit_apply.no_op=true`、`status` 仍为 `ok`，`failures/limits` 记 `EDIT_OPS_REJECTED`，不创建空版本。

## 手工编辑基线对照

```text
$ python scripts/baseline_compare.py --case examples/case_exp.json --work examples/_run/12p
{"版本快照层数": 2, "history版本历史": 2, "edit_log行数": 3, "形状级隔离通过": true, "真实回退能力": true, "页级金标准通过率": 1.0, "页级金标准检查项": 37, "导出检查通过率": 1.0, "导出检查明细": {"bounds": true, "fonts": true, "images": true, "page_count": true}, "页数": 12, ...}
{"gain_report": ".../baseline/gain_report.json"}
```

对照产物 `manual_baseline.pptx`、`manual_baseline_raw.json`（基线与技能逐页文本、哈希与 meta）和 `gain_report.json`：版本快照 0→2、history 0→2、edit_log 0→3、形状级隔离 false→true、真实回退 false→true、页级金标准检查项 17→37（通过率 1.0→1.0）、导出四查 1.0→1.0。

## 失败分支

```text
$ python selftest/failure_branches.py --work examples/_run/12p --out examples/_run/failure_branches
{"out": ".../failure_branches.json", "cases": 8, "pass": true}
```

| 分支 | 降级/拒绝结果 |
|---|---|
| 找不到标题形状 | 拒绝改写并保留原页，不新建标题占位符（`TITLE_SHAPE_MISSING`） |
| 正文占位符为空 | 保留空占位符，另插 `T_body_fallback` 文本框写入压缩结果（`TEXTBOX_INSERTED`） |
| 字体缺失 | 保留模板声明字体并记录 `available=false`/`fallback_reason`，度量用已装字体，不硬改模板字体 |
| 母版 bytes 被改 | `MASTER_MODIFIED` 拒绝，目标 deck SHA256 前后一致 |
| 非目标 shape 被改 | `UNEXPECTED_SHAPE_BYTES_CHANGE` 拒绝，非目标 shape 字节不变 |
| 历史 parent 错误 | `HISTORY_PARENT_MISMATCH` 拒绝，不改写历史链 |
| 缺 Poppler | 受控 PATH/stub 触发 `POPPLER_MISSING`，清空 PDF 产物 |
| 缺 LibreOffice | 受控 PATH/stub 触发 `LIBREOFFICE_MISSING`，清空导出产物 |

## 自测

```text
$ python selftest/make_fixtures.py --out selftest/_fixtures
$ python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest
{"passed": 19, "failed": 0, "determinism": true}
```

若 `selftest/_fixtures` 不存在，`run_selftest.py` 会自动调用 `make_fixtures.py --out <fixtures>` 补齐夹具（报告 `fixtures.generated=true`）；生成失败输出 `FIXTURES_MISSING` / `FIXTURES_GENERATE_FAILED` / `FIXTURES_INCOMPLETE` 的 JSON 并返回 1。自测断言顶层 `page_count_source=="pptx"` 且等于实际最终 PPTX 页数，`planned_page_count` 与 `pdf_page_count` 分列；页数偏差时 `page_count=6`、`planned_page_count=6`、`pdf_page_count=7`、记 `PAGE_COUNT_MISMATCH`、主状态保持 ok；合成计划 8/成稿 7 记 `PAGE_COUNT_PLAN_VARIANCE`。自测另覆盖真实回退（快照匹配/版本链）、形状级隔离、图表四件套（无单位拒 `UNIT_MISSING`/显式单位成功且四项全真）、页级金标准正反例、手工编辑基线对照与证据包内一致自检（`examples/result_evidence.json` 无外部绝对路径、`package_internal=true`、`key_file_sha256` 全匹配）。失败分支复跑：`python selftest/failure_branches.py --work <12p work> --out selftest/_run/failure_branches`，输出 8 类全 pass；独立复核 `python selftest/independent_assertions.py --fixtures selftest/_fixtures --out selftest/_run/indep`，输出 `passed=10, failed=0`。

## 合规复跑

```text
$ python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run --exclude examples/_fixtures --exclude examples/_run
```

`compliance_check.py` 默认只跳过 `.git`、`__pycache__`、`work`、`output`、`node_modules`、`.pytest_cache`；`selftest/_fixtures`、`selftest/_run`、`examples/_fixtures`、`examples/_run` 必须用 `--exclude` 显式排除或打包时排除。

根目录 `gain_report.json` 是主用例手工编辑基线 vs 技能编辑实测对照（`baseline_compare.py` 在 `starting_deck` 用例上的产物），与每个运行目录内单例 `gain_report.json` 同源。