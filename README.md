# academic-deck-editor

把一份论文材料按汇报场景生成为可编辑的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出一致性核对。

包体：v0.7.2，47 个文本文件；包内未压缩总字节 353,516（以包根 `compliance_check.py` 实测为准）。根目录 `gain_report.json` 为 n=3 真实基线 vs 技能汇总（含实测耗时/命令轮次）。

## 它解决什么

同一篇论文，组会讲 8 页、开题讲计划、中期讲进度、答辩要证据、评审重结论。多数工具只能“一份材料出一版 PPT”，改稿就重做。

这个包把“场景取舍”和“局部改稿”拆开：场景决定页序与配额，改稿只动目标页，每一版都能 diff、能回退、能核对导出结果。

## 工作流

```
材料 PDF → 索引(章节/图表/锚点) → 场景骨架 v1 → 局部编辑 → 导出核对 → result.json
                                        ↓              ↓
                                    history 快照     diff / revert
```

## 快速开始

```
python scripts/material_index.py --case case.json --work work
python scripts/deck_skeleton.py --case case.json --work work --profile group_meeting
python scripts/edit_page.py --work work --ops work/ops.json
python scripts/export_verify.py --work work
python scripts/make_result.py --case case.json --work work
python scripts/contract_guard.py --case case.json --result work/result.json
```

或者一条命令：`python scripts/run_pipeline.py --case case.json --work work`

## 实测数据（本机 Windows + LibreOffice 导出）

主用例 `examples/case_exp.json`（12 页 starting_deck + 3 条 edits，组会场景）：

- 12 页、PDF 12 页、2 个版本、3 条编辑全部生效、0 条拒绝
- 导出四查：页数一致、字体一致、图片对象一致、文字零出界
- `page_diff` 变化页 1/2/3，版面对比位移 0、字号变化 0、行距变化 0
- 1 页 starting_deck 用例明确 no-op：`INSUFFICIENT_PAGES`，不静默改稿

自测：`13 passed / 0 failed / determinism true`，覆盖五类场景、12p/1p 导入编辑、页数上限、加密材料、回退、重复运行、页数门禁（计划 6 页、PDF 7 页 → `partial` + `PAGE_COUNT_MISMATCH`）。干净解压后直接运行 `python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest` 会先自动调用 `make_fixtures.py` 生成缺失夹具；直接跑两次均 13/13，失败分支 3/3，不出现 traceback。夹具生成不可用时输出明确 JSON 错误码并返回非零。

`examples/case_exp.json` 显式携带 `output_contract`（`required_fields`/`status_enum`/`page_status_enum`/`page_required_keys`），按文档生成夹具后主路径 `contract_guard.py` 返回 0；根 `gain_report.json` 为 n=3 真实基线汇总，`efficiency` 记录实测耗时（主路径平均 7.876 s + 基线对照 4.677 s = 12.553 s，2 条命令/case、0 重试，逐例 13.03 / 12.755 / 11.874 s）。

## 文件

| 路径 | 作用 |
| --- | --- |
| SKILL.md | 技能入口说明 |
| scripts/ | 15 个脚本，见 USAGE.md |
| references/ | 场景槽位、编辑指令、版本回退三份规范 |
| examples/ | 可直接跑的 case 与真实输出摘录（`case_exp.json` 内置 `output_contract`） |
| gain_report.json | 根目录增益报告：三例基线 vs 技能指标、耗时与命令轮次（n=3 实测） |
| selftest/ | 夹具生成与自测运行器 |
| defect_log.md | 14 条真实缺陷的定位与修法 |

## 边界

只做结构与一致性，不做审美；材料必须有文字层与可识别的章节/图表题注。详见 LIMITS.md。