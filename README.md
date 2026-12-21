# academic-deck-editor

把一份论文材料按汇报场景生成为可编辑的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出一致性核对。

包体：v0.7.10，49 个文本文件（包内未压缩总字节以包根 `compliance_check.py` 实测为准）。根目录 `gain_report.json` 为手工编辑基线 vs 技能编辑的本机实测对照，标 non-agent。

## 它解决什么

同一篇论文，组会讲 8 页、开题讲计划、中期讲进度、答辩要证据、评审重结论。多数工具只能“一份材料出一版 PPT”，改稿就重做。

这个包把“场景取舍”和“局部改稿”拆开：场景决定页序与配额，改稿只动目标页，每一版都能 diff、能回退、能核对导出结果。

## 工作流

```
材料 PDF → 索引(章节/图表/锚点) → 场景骨架 v1 → 局部编辑 → 导出核对 → result.json
                                        ↓              ↓
                                    history 快照     diff / revert / page_gold / trace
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

主用例 `examples/case_exp.json`（12 页 starting_deck + 3 条 edits，显式 `apply_edits=true` 兼容，组会场景）：

- `status=ok`、`version=2`、`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`page_count_source="pptx"`；顶层 `page_count` 是最终成稿实际页数，计划页数与 PDF 实际页数分列；`failures=[]`、`limits=[]`、`contract_guard.py` rc=0
- 3 条 edits 全部生效（`edit_apply.applied=3/requested=3`、`rejected=[]`），`edit_log` 3 行；`diff_v1_v2.json` 变化页 `[1,2,3]`（页 1 改备注、页 2 改标题、页 3 压缩正文），`page_diffs[0].pass=true`
- `history_audit`：2 个版本快照与备份齐全且 digest 一致、`chain_ok=true`、母版未变；真实回退会新建版本并复用目标快照哈希
- `edit_trace.ok=true`、`shape_isolation_ok=true`：页 1 只改备注，页 2 只改 `T_title`，页 3 只改 `T_body`，其余 9 页哈希不变；retitle 改写保留原 run 粗体/字体/字号，页 2 标题字重与页 1/3 同层级标题一致
- `page_gold`：12 页金标准 38 项检查全过（`pass_rate=1.0`），未改页 4–12 与 v1 页哈希一致
- 导出四查：`page_count/fonts/images/bounds` 全 true，`pdf_sha256=3bd383e2c0af6d908143f7872a7f99b2f893e8a8c291829bb54681be4135add8`，`fonts_in_pdf=["Calibri","MicrosoftYaHei","NotoSansSC-Bold","NotoSansSC-Regular"]`，越界 0
- `case["edits"]` 非空且未写 `apply_edits` 时默认执行并记录 `edit_apply`/`edit_log`/`page_diff`；显式 `apply_edits=true` 兼容；显式 `apply_edits=false` 或 `edits` 为空/缺失时只导入，`status=ok`、`version=1`、`STARTING_DECK_IMPORT_ONLY`
- 1 页 starting_deck：空 edits 正常导入 ok；未写 `apply_edits` 的越界编辑默认执行并被拒，只记 `EDIT_OPS_REJECTED`，主状态仍 ok

手工编辑基线对照（`python scripts/baseline_compare.py --case examples/case_exp.json --work <work>`）：基线直接载入起始 deck 按页朴素改写文本，不做形状隔离、不写快照/edit_log、无回退与页级金标准，产物 `manual_baseline.pptx`、`manual_baseline_raw.json`；对照结果：版本快照 0→2、history 版本历史 0→2、edit_log 0→3、形状级隔离 false→true、真实回退 false→true、页级金标准检查项 17→38 且通过率 1.0→1.0、导出四查 1.0→1.0。

自测：`{"passed": 17, "failed": 0, "determinism": true}`；`failure_branches.py` 8/8（5 类新增破损负例：`MASTER_BYTES_MODIFIED`、`NON_TARGET_SHAPE_CHANGED`、`HISTORY_PARENT_MISMATCH`、`POPPLER_MISSING`、`LIBREOFFICE_MISSING`，拒绝前后目标 deck SHA256 一致、非目标 shape 字节不变）；独立复核 `python selftest/independent_assertions.py --fixtures selftest/_fixtures --out selftest/_run/indep` 10/10。覆盖五类场景、无文本 PDF（PDF_NO_TEXT + 哨兵契约）、fake_office_renderer 桩降级、单页样式 diff 指纹与隔离、上下标观测、合并表 TABLE_UNSUPPORTED、12p 默认执行 edits 与显式兼容、空 edits 只导入、1p 导入与越界编辑默认拒绝不改主状态、页数上限、加密材料、真实回退（快照匹配/版本链）、重复运行、页数偏差（计划 6 页、PDF 7 页 → `status=ok` + `PAGE_COUNT_MISMATCH`，`page_count=6`、`planned_page_count=6`、`pdf_page_count=7`、`page_count_source="pptx"`；合成计划 8 页/deck 7 页 → `PAGE_COUNT_PLAN_VARIANCE`）、隔离与 trace 形状级检查、NL 指令、图表四件套（无单位拒 `UNIT_MISSING`、显式单位插入成功且四项检查全真、编号唯一、引用含图号页码）、页级金标准正反例、手工编辑基线对照。夹具生成不可用时输出明确 JSON 错误码并返回非零。

`examples/case_exp.json` 显式携带 `output_contract`（`required_fields`/`status_enum`/`page_status_enum`/`page_required_keys`/`page_count_source_enum=["pptx","pdf","none"]`，与 `common.py` 默认契约一致），按文档生成夹具后主路径 `contract_guard.py` 返回 0。

## 文件

| 路径 | 作用 |
| --- | --- |
| SKILL.md | 技能入口说明 |
| scripts/ | 20 个脚本（含材料索引、骨架、编辑、图表、回退、金标准、导出与守卫），见 USAGE.md |
| references/ | 场景槽位、编辑指令、版本回退三份规范 |
| examples/ | 可直接跑的 case 与真实输出摘录（`case_exp.json` 内置 `output_contract`） |
| gain_report.json | 根目录增益报告：手工编辑基线 vs 技能编辑实测 |
| selftest/ | 夹具生成与自测运行器 |
| defect_log.md | 真实缺陷的定位与修法 |

## 边界

只做结构与一致性，不做审美；扫描件/图片 PDF 无文字层直接 `PDF_NO_TEXT` 失败（不 OCR）；双栏顺序仍为近似；合并单元格、跨页表、多层表头显式 `TABLE_UNSUPPORTED`；上下标压平有 limits 说明；样式 diff 覆盖字体/字号/颜色/边框/对齐指纹。详见 LIMITS.md。