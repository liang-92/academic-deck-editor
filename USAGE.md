# USAGE

## 脚本清单

| 脚本 | 输入 | 输出 | 退出码 |
| --- | --- | --- | --- |
| material_index.py | --case --work | paper_index.json、assets/ | 0 成功，2 加密或无文字层 |
| deck_skeleton.py | --case --work --profile | page_plan.json、deck.pptx、v1 快照 | 0 |
| edit_page.py | --work --ops | deck.pptx、page_plan.json、新版本 | 0 |
| insert_chart.py | --work --page --anchor [--unit] | 图 + 图注 + 新版本 | 0 插入，4 拒绝 |
| page_diff.py | --work --from --to 或 --revert N | diff_vN_vM.json 或回退 | 0，4 备份缺失 |
| export_verify.py | --work [--pptx --pdf] | export_verify.json | 0 一致，3 无渲染器，4 不一致 |
| fit_check.py | --work [--strict] | fit_report.json | 0，3 有溢出 |
| deck_state.py | record/list/show/verify | history.json、snapshots/ | 0 |
| make_result.py | --case --work | result.json | 0 |
| contract_guard.py | --case --result | 校验结论 | 0 合法，1 不合法 |
| baseline_compare.py | --case --work --baseline | gain_report.json | 0 |
| compliance_check.py | --root [--exclude] | 文件数/体积/问题 | 0，1 有问题 |
| run_pipeline.py | --case --work [--profile] [--skip-pdf] | 全套产物 | 0，2 失败 |
| common.py / pdf_export.py | 公共库 | — | — |

## 常用命令

生成组会稿：

```
python scripts/run_pipeline.py --case examples/case_exp.json --work work --profile group_meeting
```

换成答辩稿（同一份材料，页数与证据配额自动变）：

```
python scripts/run_pipeline.py --case examples/case_exp.json --work work_defense --profile defense
```

只改一页的标题并回退：

```
python scripts/edit_page.py --work work --ops ops_title.json
python scripts/page_diff.py --work work --from 1 --to 2
python scripts/page_diff.py --work work --revert 1
```

插图（四件套不齐会返回 4，不会插替代曲线）：

```
python scripts/insert_chart.py --work work --page 3 --anchor fig:1 --unit "%"
```

## ops.json 写法

见 references/edit-ops.md，字段与拒绝码都在那里。

## result.json 页数字段

顶层 `page_count` 取最终成稿实际页数：有最终 PPTX 时为实际幻灯片数，仅 PDF 时为 PDF 页数，无有效输出为 0；`page_count_source` 取 `"pptx" | "pdf" | "none"`。`planned_page_count` 单列计划页数（可与最终成稿不同），`pdf_page_count` 单列最终 PDF 实际页数（未导出为 `0`）。计划与最终成稿不一致记 `PAGE_COUNT_PLAN_VARIANCE`，最终成稿与 PDF 不一致记 `PAGE_COUNT_MISMATCH`，均只进 failures/limits，不降级主状态；`contract_guard.py` 校验 `page_count==len(pages)`、来源枚举与真实产物一致，并要求 `pptx` 来源时 `page_count` 等于 PPTX 实际页数。

## 结果证据字段

`result.json` 另含：`history_audit`（每版 snapshot/pptx_backup/ops/target_pages 与页哈希链、回退匹配）、`page_diffs`（`diff_v*_v*.json` 的变化页与 sha256）、`edit_trace`（指令→页→形状映射与形状级隔离）、`chart_audit`（图表四件套与 `chart_check.json`）、`page_gold`（页级金标准逐项检查）、`export`（字体清单/替换、图片对象、文字越界坐标与四查布尔值）。这些字段只作证据记录，不改变正常用例 `status=ok`。

`scripts/baseline_compare.py --case case.json --work work` 在 starting_deck 用例上生成手工编辑基线对照：`manual_baseline.pptx`、`manual_baseline_raw.json`（前后逐页文本与哈希）、`gain_report.json`（版本层数、edit_log、隔离、回退、金标准、导出检查对比）。

## 环境

- Python 3.10+，需要 python-pptx、pymupdf、Pillow；PDF 导出优先 PowerPoint COM（Windows），其次 LibreOffice（soffice）。
- 无渲染器时 `--skip-pdf` 仍能出 pptx，`pdf_path="not_generated"`、`pdf_page_count=0`，limits 记 `NO_RENDERER`，对 `pdf_ok=false` 降 `partial`（有真实渲染且四查通过才保持 ok）；fake_office_renderer 桩记 `RENDERER_STUB_UNVERIFIED`，不冒充真实渲染证明。
- 字体建议在模板里显式指定（如 Microsoft YaHei），导出核对会逐个比对字体名。