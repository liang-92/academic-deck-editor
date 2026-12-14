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

## 环境

- Python 3.10+，需要 python-pptx、pymupdf、Pillow；PDF 导出优先 PowerPoint COM（Windows），其次 LibreOffice（soffice）。
- 无渲染器时 `--skip-pdf` 仍能出 pptx，result.json 的 status 为 partial，limits 记 NO_RENDERER。
- 字体建议在模板里显式指定（如 Microsoft YaHei），导出核对会逐个比对字体名。