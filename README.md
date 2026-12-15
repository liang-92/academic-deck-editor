# academic-deck-editor

把一份论文材料按汇报场景生成为可编辑的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出一致性核对。

包体：46 个文本文件；包内未压缩总字节 323062（与包外 05_四件套.json 一致）。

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

## 实测数据（本机 Windows + PowerPoint COM 导出）

主用例 `case_exp_12p`（12 页论文材料，组会场景）：

- 6 页、2 个版本、3 条编辑全部生效、0 条拒绝
- 导出四查：页数一致、字体一致（Microsoft YaHei）、图片对象一致、文字零出界
- 图表引用完整率 0.0 → 1.0（基线一页一章原文堆叠，没有图表页）

自测：`11 passed / 0 failed / determinism true`，覆盖五类场景、页数上限、加密材料、回退、重复运行、页数门禁（计划 6 页、PDF 7 页 → `partial` + `PAGE_COUNT_MISMATCH`）。

## 文件

| 路径 | 作用 |
| --- | --- |
| SKILL.md | 技能入口说明 |
| scripts/ | 15 个脚本，见 USAGE.md |
| references/ | 场景槽位、编辑指令、版本回退三份规范 |
| examples/ | 可直接跑的 case 与真实输出摘录 |
| selftest/ | 夹具生成与自测运行器 |
| defect_log.md | 14 条真实缺陷的定位与修法 |

## 边界

只做结构与一致性，不做审美；材料必须有文字层与可识别的章节/图表题注。详见 LIMITS.md。