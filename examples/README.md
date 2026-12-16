# 示例：12 页导入 deck 与 1 页 no-op

示例输入全部由纯代码生成，包内不携带 PPTX/PDF。先在包根目录生成夹具：

```text
$ python examples/make_demo.py --out examples/_fixtures
{"out": ".../examples/_fixtures", "template": ".../template.pptx", "decks": {"bad_deck_12p.pptx": {"path": "...", "pages": 12}, "bad_deck_1p.pptx": {"path": "...", "pages": 1}}, ...}
```

`examples/_fixtures` 与 `examples/_run` 是生成/运行产物，合规扫描时排除。

## 12 页 starting_deck + 3 条 edits（主用例）

`examples/case_exp.json` 导入 12 页 deck，再执行 retitle 第 2 页、set_notes 第 1 页、compress 第 3 页三条编辑。该 case 显式包含 `output_contract`（`required_fields`、`status_enum`、`page_status_enum`、`page_required_keys`，与 `scripts/contract_guard.py` 及实际 `result.json` 必需字段一致），可用 `python scripts/contract_guard.py --case examples/case_exp.json --result <work>/result.json` 复核，返回码 0 表示契约通过。

```text
$ python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run/12p_v071
{"status": "ok", "pages": 12, "layout_changes": 12, "content_pass": true, "edits_requested": 3, "edits_applied": 3, "edits_rejected": 0, "export_ok": true, "guard": true, "errors": []}
```

result.json 关键字段：`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`version=2`、`edits_requested=3`、`edits_applied=3`、`edits_rejected=0`、`export_ok=true`、`guard=true`、`preview_ok=true`；`page_diff` 指向 `diff_v1_v2.json`，`pages_from=12`、`pages_to=12`，变化页 1/2/3。

版面对比（`edit_log.json.layout`）：位移 0、非目标页位移 0、字号变化 0、行距变化 0、`pass=true`；压缩页只改文本长度，正文框几何与字号保持不变。

## 1 页 starting_deck（明确 no-op）

```text
$ python scripts/run_pipeline.py --case examples/_fixtures/cases/case_starting_deck_1p.json --work examples/_run/1p_v071
{"status": "partial", "pages": 1, "layout_changes": 1, "content_pass": true, "edits_requested": 1, "edits_applied": 0, "edits_rejected": 1, "export_ok": true, "guard": true, "errors": []}
```

result.json：`status=partial`、`page_count=1`、`edits_applied=0`、`edits_rejected=1`、`no_op=true`、`failures` 含 `INSUFFICIENT_PAGES`、`limits=["INSUFFICIENT_PAGES","NO_OP"]`；不静默改单页 deck。

## 失败分支

```text
$ python selftest/failure_branches.py --work examples/_run/12p_v071 --out examples/_run/failure_branches_v071
{"out": ".../failure_branches.json", "cases": 3, "pass": true}
```

| 分支 | 降级结果 |
|---|---|
| 找不到标题形状 | 拒绝改写并保留原页，不新建标题占位符（`TITLE_SHAPE_MISSING`） |
| 正文占位符为空 | 保留空占位符，另插 `T_body_fallback` 文本框写入压缩结果（`TEXTBOX_INSERTED`） |
| 字体缺失 | 切换已安装 CJK 字体并记录 `fallback_reason` |

## 自测

```text
$ python selftest/make_fixtures.py --out selftest/_fixtures
$ python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest_v071
{"passed": 13, "failed": 0, "determinism": true}
```

若 `selftest/_fixtures` 不存在，`run_selftest.py` 会自动调用 `make_fixtures.py --out <fixtures>` 补齐夹具（报告 `fixtures.generated=true`）；生成失败输出 `FIXTURES_MISSING` / `FIXTURES_GENERATE_FAILED` / `FIXTURES_INCOMPLETE` 的 JSON 并返回 1。失败分支复跑：`python selftest/failure_branches.py --work <12p work> --out selftest/_run/failure_branches`，输出 `{"cases": 3, "pass": true}`。

## 合规复跑

```text
$ python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run --exclude examples/_fixtures --exclude examples/_run
```

`compliance_check.py` 默认只跳过 `.git`、`__pycache__`、`work`、`output`、`node_modules`、`.pytest_cache`；`selftest/_fixtures`、`selftest/_run`、`examples/_fixtures`、`examples/_run` 必须用 `--exclude` 显式排除。

根目录 `gain_report.json` 是 n=3 真实基线汇总（含 `efficiency` 实测耗时与命令轮次），与 `scripts/baseline_compare.py` 产出的单例 `gain_report.json` 区分：前者是包级报告，后者在运行目录中生成。