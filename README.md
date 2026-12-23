# academic-deck-editor

把一份论文材料按汇报场景生成为可编辑的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出一致性核对。

包体：v0.7.15，49 个文本文件（包内未压缩总字节以包根 `compliance_check.py` 实测为准）。根目录 `gain_report.json` 为手工编辑基线 vs 技能编辑的本地脚本对照。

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

或者一条命令：`python scripts/run_pipeline.py --case case.json --work work`（未给 `--case` 时探测 `/input/case.json` 或 `/input/input/case.json`，`--work` 默认 `/app/work`，`--output` 默认 `/app/output`；显式参数优先）。

## 实测数据（本机 Windows + LibreOffice 导出）

主用例 `examples/case_exp.json`（12 页 starting_deck + 3 条 edits，显式 `apply_edits=true` 兼容，组会场景）：

- `status=ok`、`version=2`、`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`page_count_source="pptx"`；顶层 `page_count` 是最终成稿实际页数，计划页数与 PDF 实际页数分列；`failures=[]`、`limits=[]`、`contract_guard.py` rc=0
- 3 条 edits 全部生效（`edit_apply.applied=3/requested=3`、`rejected=[]`），`edit_log` 3 行；`diff_v1_v2.json` 变化页 `[1,2,3]`（页 1 改备注、页 2 改标题、页 3 压缩正文），`page_diffs[0].pass=true`
- `history_audit`：2 个版本快照与备份齐全且 digest 一致、`chain_ok=true`、母版未变；真实回退会新建版本并复用目标快照哈希
- `edit_trace.ok=true`、`shape_isolation_ok=true`：页 1 只改备注，页 2 只改 `T_title`，页 3 只改 `T_body`，其余 9 页哈希不变；retitle 改写保留原 run 粗体/字体/字号，页 2 标题字重与页 1/3 同层级标题一致
- `page_gold`：12 页金标准 37 项检查全过（`pass_rate=1.0`），未改页 4–12 与 v1 页哈希一致
- 导出四查：`page_count/fonts/images/bounds` 全 true，`export.pdf_sha256` 由当次导出的 `deck.pdf` 实际计算并写入 `result.json`（PDF 含生成时间元数据，不在文档中固定哈希），`fonts_in_pdf=["Calibri","MicrosoftYaHei","NotoSansSC-Bold","NotoSansSC-Regular"]`，越界 0
- `case["edits"]` 非空且未写 `apply_edits` 时默认执行并记录 `edit_apply`/`edit_log`/`page_diff`；字符串 edits 或对象数组（`instruction`/`command`/`text` 无 `op`）先走 `nl_parse.py`，低置信记 `SKIPPED_LOW_CONFIDENCE` + `alternatives` 不崩不影响其他编辑；显式 `apply_edits=true` 兼容；显式 `apply_edits=false` 或 `edits` 为空/缺失时只导入，`status=ok`、`version=1`、`STARTING_DECK_IMPORT_ONLY`
- 1 页 starting_deck：空 edits 正常导入 ok；未写 `apply_edits` 的越界编辑默认执行并被拒，只记 `EDIT_OPS_REJECTED`，主状态仍 ok

手工编辑基线对照（`python scripts/baseline_compare.py --case examples/case_exp.json --work <work>`）：基线直接载入起始 deck 按页朴素改写文本，不做形状隔离、不写快照/edit_log、无回退与页级金标准，产物 `manual_baseline.pptx`、`manual_baseline_raw.json`；对照结果：版本快照 0→2、history 版本历史 0→2、edit_log 0→3、形状级隔离 false→true、真实回退 false→true、页级金标准检查项 17→37 且通过率 1.0→1.0、导出四查 1.0→1.0。

自测：`{"passed": 19, "failed": 0, "determinism": true}`；`failure_branches.py` 8/8（5 类新增破损负例：`MASTER_BYTES_MODIFIED`、`NON_TARGET_SHAPE_CHANGED`、`HISTORY_PARENT_MISMATCH`、`POPPLER_MISSING`、`LIBREOFFICE_MISSING`，拒绝前后目标 deck SHA256 一致、非目标 shape 字节不变）；独立复核 `python selftest/independent_assertions.py --fixtures selftest/_fixtures --out selftest/_run/indep` 10/10。覆盖五类场景、无文本 PDF（PDF_NO_TEXT + 哨兵契约）、状态拆分（辅助审计告警仍 `ok`，无渲染器/桩渲染仍 `ok` 且 PDF 字段诚实，真实内容缺失/必需编辑全失败/真实溢出/缺页降 `partial`，损坏 deck 为 `failed`）、单页样式 diff 指纹与隔离、上下标观测、复杂表 `image_crop`/`text_unavailable` 不阻断、12p 默认执行 edits 与显式兼容、空 edits 只导入、1p 导入与越界编辑默认拒绝不改主状态、页数上限、加密材料、真实回退（快照匹配/版本链）、重复运行、页数偏差（计划 6 页、PDF 7 页 → `status=ok` + `PAGE_COUNT_MISMATCH`，`page_count=6`、`planned_page_count=6`、`pdf_page_count=7`、`page_count_source="pptx"`；合成计划 8 页/deck 7 页 → `PAGE_COUNT_PLAN_VARIANCE`）、隔离与 trace 形状级检查、NL 指令、图表四件套（默认 3/3 生效、自动从图注推断单位；显式无单位拒 `UNIT_MISSING`、显式 `%` 插入成功且四项检查全真、编号唯一、引用含图号页码）、页级金标准正反例、手工编辑基线对照。夹具生成不可用时输出明确 JSON 错误码并返回非零。状态语义：`status_detail` 分列 `delivery_status`/`audit_status`/`verification_status`；仅交付硬缺陷降 `partial`，辅助审计写 `warnings`/`audit_failures`，无真实渲染器或桩渲染写 `verification_limited`/`export_unverified`，PDF 路径保持 `not_generated`、页数 `0`。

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

## v0.7.15 新增

- 示例证据包内一致：`examples/result_evidence.json` 由包内相对命令在干净包内重建，`independent_assertions` 的 `inputs` 与输出均使用包内相对路径（`selftest/_fixtures`、`selftest/_run/...`），全文件无旧工作区或其它外部绝对路径；`evidence_index.package_internal=true` 与 note 真实成立，`key_file_sha256` 刷新为 v0.7.15 实际值。
- 自检：`selftest/failure_branches.py` 的 stdout 输出路径在包内运行时打印包内相对路径；`selftest/run_selftest.py` 的 `v0714_regressions_check` 新增 `evidence_package_internal_consistent`（第 7 项，检查版本/包内相对声明、无外部路径、`inputs` 相对形式、`key_file_sha256` 逐项匹配与独立断言 10/10）；顶层自测结果仍 19/19，正常编辑行为不变，不新增包内文件。

## v0.7.14 新增

- `starting_deck`-only 输入（无 paper PDF）：`common.normalize_case_inputs` 与 `starting_deck.py` 先解析起始 deck 及其别名（`starting_deck/starting_pptx/source_deck/deck_path/existing_deck` 等），存在即走既有稿编辑分支，不因缺 paper 报 `PDF_INPUT_NOT_FOUND`；显式起始路径不存在返回结构化失败。
- `set_audience`：自然语言缺页号时不再对 `None` 调 `.get`，按确定性规则选首个含正文占位符的可编辑页并把 `page`/`target_pages`/`page_selection` 写入 `edit_apply` 与 trace；正文非数字文本真实改写且保留数字；`trace_check.py` 按 op 允许集合把 `set_audience` 的目标页正文/内容占位符纳入允许变化，`expected_targets`/`actual_changed`/`unexpected` 进报告，`result.json` 顶层输出 `edit_trace_ok`/`shape_isolation_ok`；非目标形状真实变化仍拒绝。
- 回归：现有 selftest 并入 `v0714_regressions_check`（6 项：starting_deck-only 别名无 PDF、缺页 set_audience 选页、必需编辑 `partial`、可选低置信保持 `ok`、显式 set_audience trace 通过、三条编辑隔离且非目标页 XML 字节不变），自测 19/19；不新增包内文件。

## v0.7.13 新增

- 输入别名与默认入口：论文键兼容 `material/paper/material_pdf/paper_path/paper_pdf/pdf/source_pdf/input_pdf`，模板键兼容 `template/template_path/template_pptx/deck_template`，起始 deck 兼容 `starting_deck/starting_pptx/source_deck`；相对路径按 case 目录及 `input/` 解析，缺省递归找唯一 PDF/非源 `.pptx`，多解优先名含 paper/material/input，仍多解 `PDF_INPUT_AMBIGUOUS`；无 `--case` 探测 `/input/case.json`、`/input/input/case.json`，无 case 写 `CASE_NOT_FOUND` 退出 2。
- PDF 后端链：`pymupdf/fitz → environment/resources.yaml` 声明命令 `→ pdftotext -layout/pdfinfo/pdftoppm/pdfimages → pypdf`（仅文本）；文本可用无渲染器时仍产索引，图写 `asset_status="unavailable_no_renderer"`、limits `FIGURES_UNAVAILABLE_NO_RENDERER`，不造假图。
- 复杂表证据裁图：`table_mode="image_crop"`、`assets/table_<n>.png`、`asset_sha256/bbox/source_page/caption/crop_scope`、limits `TABLE_CROP_AS_IMAGE`；无渲染/图像写 `table_mode="text_unavailable"`、limits `TABLE_TEXT_UNAVAILABLE`；仅契约要求原生表未满足记 `NATIVE_TABLE_REQUIRED_UNMET`。
- 编辑：`change_language` 支持 work 下 `translations.json`（dict 或 `{"translations":{}}`）及 ops 的 `translations`/`translation_map`/`target_title`/`target_bullets`/`target_notes`，保持数字/单位/术语/引用，原数字丢失记 `NUMBER_LOST`，lang 别名 `en/english/英文`、`zh/中文`、`bilingual`；字符串 edits 与英文 NL 指令经 `nl_parse.py`（retitle/compress/expand/set_notes/move_page/swap_pages/delete_page/translate/set_audience），修复 move_page 分组；`set_audience` 只改备注或按给定 bullets 重写非数字文本并保留数字/单位/引用/科学限定语；必需编辑失败（`required=true`/`required_edits`/`page_gold`）记 `EDIT_REQUIRED_FAILED` 降 `partial`，可选编辑被拒只进 `warnings`/`edits_rejected`。
- 回归：现有 selftest 内合并 `v0713_regressions_check`（10 项：别名/默认入口/缺 case 结构化失败/禁用 pymupdf CLI 链/仅文本无渲染器/合并表 `image_crop`/任意中文标题翻译保数字/字符串与英文 NL/换受众/必需与可选编辑），不新增包内文件。

## 边界

只做结构与一致性，不做审美；扫描件/图片 PDF 无文字层直接 `PDF_NO_TEXT` 失败（不 OCR）；双栏顺序仍为近似；合并单元格、跨页表、多层表头等复杂表改裁 `assets/table_<n>.png`（`table_mode=image_crop`，limits `TABLE_CROP_AS_IMAGE`）或 `table_mode=text_unavailable`，不阻断有效 deck；上下标压平有 limits 说明；样式 diff 覆盖字体/字号/颜色/边框/对齐指纹。详见 LIMITS.md。