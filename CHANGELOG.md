## v1.19.0 / 交付包 v0.7.15（示例证据包内相对重建与一致性自检）

包体：49 个文本文件；以包内 `compliance_check.py` 实测为准。

- 证据重建：`examples/result_evidence.json` 在干净包内用相对命令复跑后重建，`case_id=evidence_v0.7.15`、`version=v0.7.15`；`independent_assertions.assertions[].inputs` 共 20 条改为包内相对路径（`selftest/_fixtures/...`、`selftest/_run/indep/...`），`detail.stdout_tail` 中的失败分支输出路径同为包内相对路径；全文件扫描旧工作区绝对路径与系统用户目录前缀零命中，`evidence_index.package_internal=true` 的 note 真实成立。
- 关键文件哈希：`evidence_index.key_file_sha256` 按 v0.7.15 最终文件实际 SHA256 重算（含 `SKILL.md`、`selftest/run_selftest.py`、`selftest/failure_branches.py`、`selftest/independent_assertions.py`、`scripts/` 10 个脚本）。
- 自检：`selftest/failure_branches.py` 在包内运行时 stdout 的 `out` 输出包内相对路径；`selftest/run_selftest.py` 的 `v0714_regressions_check` 新增 `evidence_package_internal_consistent`，断言例子包版本、`package_internal` 声明、无旧工作区或外部绝对路径、`inputs` 相对形式、`key_file_sha256` 逐项匹配与独立断言 10/10；顶层自测 19/19、失败分支 8/8、独立断言 10/10，正常编辑行为不变，不新增包内文件。
- 文档：`SKILL.md`/`README.md`/`SUBMISSION.md`/`USAGE.md`/`defect_log.md`/`innovation.md`/`references/rubric-map.md`/`examples/README.md`/`examples/selftest_output.txt`/`examples/result_evidence.json`/`gain_report.json` 同步 v0.7.15。

## v1.18.0 / 交付包 v0.7.14（starting_deck-only 入口、受众缺页选页与 trace 允许集合）

包体：49 个文本文件；以包内 `compliance_check.py` 实测为准。

- 起始稿分支优先：`scripts/common.py` `normalize_case_inputs` 先解析 `starting_deck` 及别名（新增 `deck_path`/`existing_deck`/`existing_pptx`/`source_pptx`/`input_deck`）；存在起始稿时不要求 paper PDF（paper 仅可选上下文，缺省记 `paper_warning` 不失败）；`starting_deck.py` 自身也解析别名并校验存在；显式路径不存在返回 `STARTING_DECK_NOT_FOUND` 结构化失败，默认论文生成路径不变。
- `set_audience` 缺页号：`edit_page.py` 增加 `_select_audience_target`，`page=None` 时优先选首个非封面且正文占位符有内容的可编辑页（理由 `first_content_page_with_body_placeholder`），把解析页写入 op/`edit_apply` 的 `page`/`target_pages`/`page_selection`；无给定 bullets 时对正文加受众导向前缀并保留数字/单位/科学限定语，不再只写备注或抛 `AttributeError`。
- 形状隔离允许集合：`trace_check.py` 把 `set_audience` 映射为允许目标页正文/内容占位符变化；trace 行与报告新增 `expected_targets`/`actual_changed`/`unexpected`，`ok` 同步写 `edit_trace_ok`；`make_result.py` 顶层输出 `edit_trace_ok`/`shape_isolation_ok` 并在 `edit_trace` 带上述字段；非目标页/形状/母版/媒体变化仍硬失败。
- 回归：`selftest/run_selftest.py` 内合并 `v0714_regressions_check`（6 项：starting_deck-only 别名无 PDF、缺页 set_audience 选页、必需编辑 `partial`、可选低置信 `ok`、显式 set_audience trace 通过、三条编辑隔离与非目标页字节不变），全量自测 19/19；不新增包内文件。
- 文档：`SKILL.md`/`README.md`/`SUBMISSION.md`/`USAGE.md`/`defect_log.md`/`innovation.md`/`references/rubric-map.md`/`examples/`/`gain_report.json` 同步 v0.7.14。

## v1.17.0 / 交付包 v0.7.13（输入入口、PDF 后端链、复杂表裁图与编辑语义）

包体：49 个文本文件；以包内 `compliance_check.py` 实测为准。

- 输入与默认入口：`common.py` 统一解析论文/模板/起始 deck 键别名与嵌套相对路径；缺省递归找唯一 PDF（排除模板/起始 deck）/唯一非源 `.pptx`，多解优先名含 paper/material/input，仍多解结构化 `PDF_INPUT_AMBIGUOUS`；`run_pipeline.py` 未给 `--case` 探测 `/input/case.json`、`/input/input/case.json`，`--work` 默认 `/app/work`，`--output` 默认 `/app/output`，无 case 写 `CASE_NOT_FOUND` 退出 2。
- PDF 后端链：`pymupdf/fitz → environment/resources.yaml` 声明命令 `→ pdftotext -layout/pdfinfo/pdftoppm/pdfimages → pypdf`（仅文本）；修复 `Rect` tuple 解包、CLI `get_drawings()` 像素带检测；文本可用无渲染器时仍产索引，图写 `kind="unavailable"`、`asset_status="unavailable_no_renderer"`、limits `FIGURES_UNAVAILABLE_NO_RENDERER`，不造假图；全部文本后端不可用/无文字层/加密无密码才 failed。
- 复杂表：不再写 `TABLE_UNSUPPORTED` 或降 `partial`；有渲染/嵌入图像时裁 `assets/table_<n>.png`，记 `kind="table"`、`table_mode="image_crop"`、`asset/asset_sha256/bbox/source_page/caption/crop_scope`、limits `TABLE_CROP_AS_IMAGE`，骨架证据页插图配题注/编号/来源页；无渲染/图像写 `table_mode="text_unavailable"`、limits `TABLE_TEXT_UNAVAILABLE` 不硬阻断；仅契约要求原生表未满足记 `NATIVE_TABLE_REQUIRED_UNMET`；`make_result.py` 阻断集合同步。
- 编辑：`change_language` 支持 work 下 `translations.json`（dict 或 `{"translations":{}}`）与 ops 的 `translations`/`translation_map`/`target_title`/`target_bullets`/`target_notes`，保持数字/单位/科学术语/引用，原数字丢失记 `NUMBER_LOST`，lang 别名 `en/english/英文`、`zh/中文`、`bilingual`；`case.json` edits/ops/instructions 支持字符串与对象数组，字符串或含 `instruction`/`command`/`text` 无 `op` 的对象走 `nl_parse.py`（补英文与中文同义表达、修复 `move_page` 分组、新增 `set_audience`），低置信记 `SKIPPED_LOW_CONFIDENCE` + `alternatives` 不崩不影响其他编辑；`set_audience` 只改备注或按给定 bullets 重写非数字文本并保留数字/单位/引用/科学限定语；`deck_skeleton.py` 对字符串 edits 加 `isinstance(dict)` 过滤；修复 `edit_page.py` 局部 `reject()` 误递归为 `rejected.append(entry)`。
- 状态口径：仅 `required=true` 或 `required_edits`/`page_gold` 必需编辑失败记 `EDIT_REQUIRED_FAILED` 降 `partial`；可选编辑拒绝只进 `warnings`/`edits_rejected` 并逐条列 applied/rejected；辅助审计与无渲染器/桩渲染只写 `warnings`/`audit_failures`/`verification_limited`，PDF 字段诚实。
- 回归：现有 selftest 内合并 `v0713_regressions_check` 10 项，不新增包内文件；既有 selftest/失败分支/独立断言/三组外部案例不回退。
- 文档：各文档更新至 v0.7.13 并改为中性本地验证说明。

## v1.16.0 / 交付包 v0.7.12（状态语义拆分与文档净化）

包体：49 个文本文件；以包内 `compliance_check.py` 实测为准。

- 状态拆分：`scripts/make_result.py` 新增 `status_detail`（`delivery_status`/`audit_status`/`verification_status`）、`warnings`、`audit_failures`、`verification_limited`、`export_unverified`、`pdf_required`；有效 `deck.pptx` 可打开且无交付硬缺陷为 `ok`；仅真实内容缺失、必需编辑全部失败、真实溢出/结构破坏、页数不符计划、`TABLE_UNSUPPORTED`、`PAGE_UNBOUND`、契约要求 PDF 且转换器可用但导出失败、无效或损坏 deck 才 `partial`/`failed`；`edit_trace.ok=false`、`NUMBER_UNTRACEABLE`、母版/历史父链/隔离/layout/coverage/page_gold 审计异常、单个可选编辑被拒、无渲染器/桩渲染/PDF 未验证只写告警与验证受限字段，不自动降级。
- `scripts/run_pipeline.py` 在收口前写 `edit_apply_summary.json` 并把可选编辑拒绝同步进审计字段；`contract_guard.py` 同步允许“有效成稿 + 审计/验证受限”的 `ok`。
- 无渲染器与桩渲染：有效成稿保持 `status=ok`、`pdf_path="not_generated"`、`pdf_page_count=0`、`export_verified=false`、`export_unverified=true`。
- 回归：`selftest/run_selftest.py` 新增无渲染器 ok、辅助 trace 审计失败 ok+warnings、真实内容缺失/`PAGE_UNBOUND` partial、必需编辑全失败 partial、真实溢出 partial、缺页 partial 六类断言；`failure_branches.py` 与 `independent_assertions.py` 保留五类破损输入结构化失败码与目标 SHA256 不变断言，`result_status` 允许有效 deck + 验证受限的 `ok`；既有 17 项、10 项、8 类失败分支不回退。
- 文档净化：清理包内非产品侧来源标识、具体用例编号、历史评价数据与未经验证的跨实现对比话术；`SKILL.md`/`README.md`/`SUBMISSION.md`/`LIMITS.md`/`innovation.md`/`defect_log.md`/`gain_report.json`/`references/`/`examples/` 同步；`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="script_baseline"`、`measured_gain=0.0`。

## v1.15.0 / 交付包 v0.7.11（默认图表动作自动推断单位，避免无单位插入自拒）

包体：49 个文本文件（以包内 `compliance_check.py` 实测为准）。

- `scripts/run_pipeline.py` 的 `demo_ops`：无显式 edits 时从尚未使用的图件候选中按序调用 `insert_chart.infer_unit(anchor, figure)`，首个可推断单位的图件才追加 `insert_chart` 并携带推断单位；无任何可推断候选时不追加必拒动作。修复默认第一条未使用图 `fig:1` 硬写空单位、触发 `UNIT_MISSING` 导致 `EDIT_OPS_REJECTED` 的问题；`case_exp_12p` 默认 3/3 生效（自动选 `fig:3`，单位 `%`）。
- 回归：`selftest/run_selftest.py` 的 `chart_four_checks_case` 分设自动目录与显式目录，新增 `default_ops_all_applied`（`edits_requested=3`、`edits_applied=3`、`edits_rejected=0` 且无 `EDIT_OPS_REJECTED`），保留显式无单位拒 `UNIT_MISSING` 与显式 `%` 插入全真检查；保持 17/17、失败分支 8/8、独立复核 10/10。
- 文档与证据：README/SUBMISSION/SKILL/innovation/examples 同步 v0.7.11；`examples/result_evidence.json` 更新为 `evidence_v0.7.11` 并刷新关键文件 SHA256；`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="script_baseline"`、`measured_gain=0.0`。

## v1.14.0 / 交付包 v0.7.10（P2 收尾：retitle 保留原 run 字重/字体与样式一致）

包体：49 个文本文件（以包内 `compliance_check.py` 实测为准）。

- `scripts/edit_page.py` 的 `rewrite()` 在清理文本框前克隆首个非空 run 的 `a:rPr`，重建 run 时保留原粗体、字体、字号与颜色等字符样式（显式 `size` 参数可覆盖字号）；显式编辑主用例 retitle 后第 2 页标题字重与第 1/3 页粗体标题一致，不再偏细。
- 回归：`selftest/run_selftest.py` 在既有 12p `edit_checks` 内新增 `retitle_title_weight_preserved`；`selftest/independent_assertions.py` 在既有正向断言内新增 `retitle_title_style` 独立比对 slide1/2/3 标题 run 的 bold/size/name；不新增包内文件，保持 17/17 与 10/10。
- 不回退：`edit_trace.ok=true`、`shape_isolation_ok=true`、母版/历史 parent/非目标 shape 隔离与 8 类失败分支、PDF 页数核对保持通过；`examples/result_evidence.json`、`examples/selftest_output.txt` 与 `gain_report.json` 更新至 v0.7.10，`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="script_baseline"`、`measured_gain=0.0`。

## v1.13.0 / 交付包 v0.7.9（5 类破损负例、独立复核入口与当前证据索引）

包体：49 个文本文件（以包内 `compliance_check.py` 实测为准）。

- 5 类破损输入负例：母版 bytes 被改（`MASTER_MODIFIED` 拒绝）、非目标 shape 被改（`UNEXPECTED_SHAPE_BYTES_CHANGE`/`EDIT_TRACE_FAILED`）、历史 parent 错误（`HISTORY_PARENT_MISMATCH` 拒绝）、缺 Poppler（`POPPLER_MISSING`）、缺 LibreOffice（`LIBREOFFICE_MISSING`）；受控 `DECK_TOOL_PATH` + `DECK_DISABLE_SYSTEM_FALLBACKS=1` 触发，不靠宿主机恰好缺工具；拒绝前后目标 deck SHA256 一致、非目标 shape 字节不变。
- `selftest/failure_branches.py` 扩至 8 类；新增 `selftest/independent_assertions.py`（不 import 生成器，10 项断言，含 8 类失败分支），输出逐项结果与 `independent_assertions.json`。
- 文档与证据：README/SUBMISSION/SKILL/innovation/references/examples 同步 v0.7.9、49 文件、8 类分支与独立复核入口；`examples/result_evidence.json` 更新为 `evidence_v0.7.9` 并含 `evidence_index` 关键脚本 SHA256 与包内复核命令，清理 `evidence/v079_v078` 包外路径。
- 增益口径：`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="script_baseline"`、`measured_gain=0.0`。

## v1.12.0 / 交付包 v0.7.8（状态一致性与边界显式化；独立断言与 脚本基线增益声明）

包体：48 个文本文件（以包根 `compliance_check.py` 实测为准）。

- 显式编辑主用例假成功修复：`common.py` 数字抽取正则修复中文“图1/表1”被误抽成数字 1 的问题；`trace_check.py` 允许 `change_language` 更新标题/正文占位符；`make_result.py` 在 `edit_trace.ok=false` 或 `NUMBER_UNTRACEABLE` 时进入阻断并降 `partial`，不再静默 `ok`。
- 失败与解析边界：扫描件/图片 PDF 无文字层直接写 `PDF_NO_TEXT`（不做 OCR），13 项必填非 null、产物路径用 `not_generated` 哨兵、无产物文件；合并单元格/缺格、跨页表、多层表头与异常网格统一标 `TABLE_UNSUPPORTED`（`kind=table_unsupported`，不生成伪表），进入阻断并降 `partial`。
- 上下标与样式：`material_index.py` 观测 `<sub>/<sup>` 记 `scripts` 列表与 `SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT:<n>` 限制；`edit_page.py` 改写时若段落含上下标 run 且文本变化记 `SUPERSCRIPT_SUBSCRIPT_FLATTENED`，全同文本保留原 run。`deck_state.py` 快照新增字体、字号、粗斜体、颜色、对齐、段距、边框、填充与上下标基线指纹；`page_diff.py` 输出 `style` 指纹 delta 并验证非目标页结构/XML 字节不变。
- 渲染器边界：`export_verify.py` 检测 `fake_office_renderer` 桩，`renderer_is_stub=true`、`RENDERER_STUB_UNVERIFIED`、`verification_level=stub_unverified`，不生成 preview；`make_result.py` 对 stub 或未验证 PDF 不记真实渲染证明，有效稿降 `partial` 并写 `NO_REAL_RENDERER`。
- 契约守卫：`contract_guard.py` 与 A 同步为 required_fields 存在且非 null、字段类型（bool 拒绝整数）、`not_generated` 哨兵语义、`source=none` 必须哨兵+0 页、`artifacts` 仅允许真实存在文件、失败出口 limits 必含 `no_deck_generated:<CODE>`。
- 证据与增益：新增不 import 生成器的独立断言集；`gain_report.json` 显式标 `arm="script_baseline"`，说明增益 0 因未做其它运行方式对照；公开项目结构对照结论记录在交付报告（未额外增加文件以免突破 50 文件上限）。
- 文档与版本：`SKILL.md` 压至 7256 B（≤7500 B），README/SUBMISSION/USAGE/LIMITS/references/examples 同步 v0.7.8；自测扩至 17 组（新增无文本 PDF、stub、样式 diff、上下标、合并表），`passed=17, failed=0, determinism=true`。

## v1.11.0 / 交付包 v0.7.7（最终复核修复：master 闭包、整页压缩预算、整页翻译、短表与数字覆盖）

包体：48 个文本文件（以包根 `compliance_check.py` 实测为准）。

- `deck_state.py`：`master_digest` 只比较 slides 实际引用的 slideMaster/slideLayout/theme1 关系闭包，排除 notesMaster/notesSlide/theme2；`history_audit` 增 `master_parts`，重跑 A p1 后 all_master_unchanged=true 且无 MASTER_MODIFIED。
- `edit_page.py`/`page_gold_check.py`：compress 改为整页预算（len(bullets)<=max_bullets 且 sum(len(b))<=max_chars），数字/单位安全截断不切断；不可行时 rejected/BUDGET_INFEASIBLE/NUMBER_LOST、applied=false；layout.pass 与 guard/result 同源，失败传播 `LAYOUT_AUDIT_FAILED`。
- `edit_page.py`：change_language 整页翻译标题+正文+备注并核验 CJK=0（无法翻译 rejected/UNSUPPORTED_TRANSLATION，applied=false），不再只加英文前缀。
- `material_index.py`/`deck_skeleton.py`：表格网格/对齐表/管道表/短表/不齐列解析；`enforce_coverage` 强制补表与论文关键数字覆盖，缺表/数字写 TABLE_MISSING/PAPER_NUMBER_MISSING/NUMBER_NOT_PLACED。
- `export_verify.py`：字体替换兼容映射（Calibri→Carlito、Microsoft YaHei→Noto CJK 等）区分 compatible/unexpected，未知替换仍失败；保留默认执行非空 edits、空 edits 导入、拒绝不降级与 guard 终态复核。
- 自测 16/16、determinism=true；最终复核 4 项关键错误清零（见 `fix_report.md` 与独立审计证据）。

## v1.10.0 / 交付包 v0.7.6（页数语义、编辑证据链、页级金标准与手工基线对照）

包体：48 个文本文件（新增 `scripts/page_gold_check.py`）；包内未压缩总字节以包根 `compliance_check.py` 实测为准。

- 页数语义对齐契约：顶层 `page_count` 改为最终成稿实际页数（PPTX 实际页数；仅 PDF 时取 PDF 页数；无输出为 0），`page_count_source` 枚举改为 `["pptx","pdf","none"]`；`planned_page_count` 单列计划页数，`pdf_page_count` 单列 PDF 实际页数。`common.py` 增 `pptx_page_count()`；`make_result.py`/`starting_deck.py`/`run_pipeline.py` 同步；`contract_guard.py` 重写 `page_count_semantics`，校验来源与真实产物一致、计划与最终不同记 `PAGE_COUNT_PLAN_VARIANCE`、最终与 PDF 不一致强制 `PAGE_COUNT_MISMATCH`。
- 编辑证据链：`make_result.py` 新增 `history_audit`（每版 snapshot/pptx_backup/ops/target_pages、digest、页哈希链、真实回退匹配）、`page_diffs`（`diff_v*_v*.json` 的变化页/详情数/sha256/pass，修复列表形式 `pages_changed` 被解析为空的问题）、`edit_trace`、`page_gold`、`chart_audit`；`versions` 增快照与备份路径字段；`export` 增四查布尔值、导出字体/图片核对明细、`bounds_violations` 与 `pdf_sha256`；可选 artifacts 不存在时写 `null`。
- 形状级隔离与真实回退：`trace_check.py` 新增 `shape_isolation_checks`，按每个目标页的 op 类型核对允许变化的形状，额外变更记 `UNEXPECTED_SHAPE_CHANGE`；历史回退新建版本并复用目标快照哈希，自测断言 `matches_version` 与回退后历史链一致。
- 页级金标准：新增 `scripts/page_gold_check.py`，按 `case["page_gold"]` 校验页数、逐页标题/要点/备注/要点数/字数约束以及未改页与 v1 的页哈希；写 `page_gold_report.json`，未声明时 enabled=false/pass=true，失败返回 1；主路径 `run_pipeline.py` 在 `make_result` 前自动运行 trace 与 page_gold 检查，但不改变正常主状态。
- 图表四件套：`insert_chart.py` 增加 `unit_present`/`four_checks`，单位只认显式 `unit`、锚点标题或图注，无单位拒绝 `UNIT_MISSING`；`edit_page.py` 写 `work/chart_check.json` 与 `edit_log`；自测覆盖拒绝与成功插入两条路径。
- 手工编辑基线对照：`baseline_compare.py` 对 `starting_deck` 用例生成 `manual_baseline.pptx`、`manual_baseline_raw.json` 与 `gain_report.json`（版本快照、history、edit_log、隔离、回退、金标准、导出检查对比）；根 `gain_report.json` 替换为本轮实测。
- 自测扩至 16 项并同步新契约；默认执行非空 `case["edits"]`、空/缺失 edits 只导入、被拒不降级、guard 终态复跑行为保持不变；文档、示例证据与缺陷日志同步。

## v1.9.0 / 交付包 v0.7.5（`page_count_source` 语义修正与契约守卫同步）

包体：47 个文本文件；包内未压缩总字节 384,693（以包根 `compliance_check.py` 实测为准）。

- 修正 `result.page_count_source` 语义：`page_count` 与 `planned_page_count` 均取计划页数（`len(pages)`），`page_count_source` 固定为 `"plan"`；`pdf_page_count` 单列最终 PDF 实际页数（未渲染为 `null`），不再在存在 PDF 时把计划页数的来源误标为 `"pdf"`。`make_result.py` 与 `starting_deck.py` 同步；`starting_deck.finalize` 补算实际 PDF 页数并在计划/PDF 不一致时记录 `PAGE_COUNT_MISMATCH` 到 failures/limits，不改主状态。
- 契约与守卫同步：`common.py` 默认契约、`examples/case_exp.json`、`selftest/make_fixtures.py` 的 `required_fields` 增加 `planned_page_count`/`pdf_page_count`/`page_count_source` 并声明 `page_count_source_enum=["plan","pdf"]`；`contract_guard.py` 新增 `page_count_semantics` 检查：`planned_page_count==page_count==len(pages)`、来源枚举合法、`plan` 对应计划页数、`pdf` 必须等于实际 PDF 页数、计划与 PDF 不一致时必须记录 `PAGE_COUNT_MISMATCH`。
- 自测同步：`run_case`、12p 默认/显式/空 edits、1p 导入与越界编辑、页数偏差 6/7 用例均新增 `page_count_source=="plan"`、`planned_page_count==page_count` 检查；示例证据、README/SKILL/SUBMISSION/USAGE/rubric-map/defect_log 同步新语义与 v0.7.5。
- 自测 13/13、`determinism=true`；失败分支 3/3；12p 主用例默认/显式 edits 均 3/3、version=2、status=ok；页数偏差 6/7 仍 status=ok + `PAGE_COUNT_MISMATCH`。

## v1.8.0 / 交付包 v0.7.4（导入路径默认执行非空 edits，guard 终态复跑契约）

包体：47 个文本文件；包内未压缩总字节 374,827（以包根 `compliance_check.py` 实测为准）。

- 恢复默认编辑能力：`run_pipeline.run_import` 在 `case["edits"]` 非空且未显式关闭时默认执行 edits，写入 `edit_apply`/`edit_log`/`page_diff`；`apply_edits=true` 仍兼容，显式 `apply_edits=false` 可主动关闭；`edits` 为空列表或缺失时只导入，`status=ok`、`version=1`、`limits` 含 `STARTING_DECK_IMPORT_ONLY`，不报错不降级。
- 删除的是编辑降级门禁，不是默认执行能力：被拒、no-op、returncode 非 0、页数失配仍只记录 `EDIT_OPS_REJECTED`/`EDIT_PIPELINE_FAILED` 到 `failures`/`limits`，有效 pptx 已写出时主状态保持 `ok`。
- `guard` 写入时机与契约兼容：`finish_with_guard()` 先写契约字段并跑 `contract_guard.py`，通过后写入 `guard=true`，再对最终含 `guard` 的 `result.json` 复跑 `contract_guard.py` 并返回第二次结果；`guard` 不在一级 `required_fields` 中，但校验器允许额外字段，最终返回码 0。
- 自测 `selftest/run_selftest.py` 更新回归：`starting_deck_12p` 增加“含 edits 但未写 apply_edits”默认执行 3/3、version=2、edit_log 3 行、page_diff 12→12 的检查；保留显式 `apply_edits=true` 兼容与空 edits 只导入检查；`starting_deck_1p` 覆盖空 edits 导入与未写 `apply_edits` 的越界编辑默认执行被拒、只记 `EDIT_OPS_REJECTED`、status 仍 ok。`selftest/make_fixtures.py` 的 1p 示例 case 改为空 edits；文档同步语义与版本号。
- 自测 13/13、失败分支 3/3；主用例 12p 3/3、默认与显式路径均 `status=ok`、`guard=true`、`export_ok=true`。

## v1.7.0 / 交付包 v0.7.3（恢复基线语义与默认导入只读）

包体：47 个文本文件；包内未压缩总字节 366,099（以包根 `compliance_check.py` 实测为准）。

- 恢复基线导入主路径：`run_pipeline.run_import` 默认只导入、改版式与页序，不自动执行 `case["edits"]`，结果加 `STARTING_DECK_IMPORT_ONLY`（`status=ok`、`version=1`）；仅当案例显式声明 `apply_edits=true` 时才顺带执行 edits 并记录 `edit_apply`/`edit_log`。`examples/case_exp.json` 显式声明 `apply_edits=true`，文档化 12 页 + 3 条 edits 主路径仍为 3/3 生效。
- 恢复基线主状态：`make_result.py` 与 `starting_deck.finalize` 在有效 `deck.pptx` 已写出时保持 `status=ok`；编辑被拒、no-op、页数偏差、无渲染器、母版/隔离等辅助检查只写 `failures`/`limits` 与逐页状态，不强制 `partial`。只有无有效 pptx 才 `failed`。
- `page_count` 对齐 `pages` 数组长度（契约守卫稳定通过），PDF 实际页数保留在 `pdf_page_count`，不一致记 `PAGE_COUNT_MISMATCH` 但不改主状态。
- `edits` 为空列表或缺失时视为零条编辑，不报错、不加版本；`edit_page.apply_ops` 在 0 条生效时不创建空版本并返回 `no_op=true`；无编辑版本时 `edit_log.summary.pass=true`，不再误伤正常导入。
- 模板字体缺失不再硬切 Microsoft YaHei：保留模板声明的 `chosen=requested`，记录 `available=false` 与 `fallback_reason`，仅用已装字体做度量。
- LibreOffice 导出改用独立临时档案并在短暂并发失败时重试 3 次，避免共用用户档案锁导致假 `NO_RENDERER`。
- 自测 13/13、失败分支 3/3；主用例 12p 3/3、默认导入 12p 0 edits、1p 导入 ok、1p 显式编辑被拒 ok、页数不符 6/7 页 `page_count=6`/`pdf_page_count=7`/status ok。
- 根 `gain_report.json` 保留 n=3 基线汇总与实测耗时/尝试次数，数值来自 v0.7.2 同代码主路径，未重新编造。

## v1.6.0 / 交付包 v0.7.2（根增益报告、契约显式化与交付说明三块）

包体：47 个文本文件；包内未压缩总字节 353,516（以包根 `compliance_check.py` 实测为准）。

- 将示例目录下的增益汇总迁移为根目录 `gain_report.json`（文件数保持 47，未新增文件）：保留 n=3 真实基线 vs 技能指标，并新增 `efficiency` 分项，记录本机 `time.perf_counter` 实测墙钟耗时与命令级尝试次数——每个 case 2 条命令（`run_pipeline.py` + `baseline_compare.py`）、6 条命令全部 rc=0、0 重试；主路径平均 7.876 s、基线对照 4.677 s、单 case 合计平均 12.553 s，逐例为 13.03 / 12.755 / 11.874 s。
- `examples/case_exp.json` 显式补入 `output_contract`（`required_fields`、`status_enum`、`page_status_enum`、`page_required_keys`，与 `scripts/common.py` 默认契约和 `scripts/contract_guard.py` 校验口径一致），文档化主路径 `contract_guard.py` 返回 0。
- `SUBMISSION.md` 增加“好任务 / 好作品 / 好效果”三块明确标题与摘要，原有“一、这是什么”至“八、复现”全部保留；`examples/README.md` 同步说明 `output_contract` 与根 `gain_report.json`。
- 同步 `README.md`、`SUBMISSION.md`、`SKILL.md`、`references/rubric-map.md`、`examples/edit_log.md`、`examples/result_evidence.json`、`examples/selftest_output.txt` 的路径与版本标识为 v0.7.2；功能逻辑不改，12p/1p/失败分支/自测/干净解压行为保持 v0.7.1 冻结态。

## v1.5.0 / 交付包 v0.7.1（夹具、12 页编辑与 1 页 no-op）

包体：47 个文本文件；包内未压缩总字节 344,140（以包根 `compliance_check.py` 实测为准）。

- 新增 `examples/make_demo.py`：纯代码生成 12 页 / 1 页 starting_deck、模板与 case；包内不携带 PPTX/PDF。
- `make_fixtures.build_starting_deck` 支持 `pages`、`case_id`、`filename`、`edits`，新增 12p 与 1p case；12p 三条 edits 为 retitle 第 2 页、set_notes 第 1 页、compress 第 3 页。
- `run_pipeline.run_import` 对 1 页 deck 明确写 `INSUFFICIENT_PAGES` + `NO_OP`，`edits_applied=0`，`status=partial`，不静默编辑。
- `result.json` 增加顶层 `edits_requested/edits_applied/edits_rejected/export_ok/guard`，与 stdout 摘要一致；导入路径补 `page_diff`。
- 12p 实测 `status=ok`、12 页、PDF 12 页、`version=2`、3/3 生效、`export_ok=true`、`guard=true`、`preview_ok=true`；1p 实测 `partial`、0/1、`no_op=true`。
- 自测新增 12p 与 1p 检查，全量 13/0（原 11/0）。
- 新增真实 12p `examples/edit_log.md`、`examples/result_evidence.json` 与三例 gain 聚合。
- `selftest/run_selftest.py` 新增 `ensure_fixtures()`：关键夹具缺失时自动调用 `selftest/make_fixtures.py --out <fixtures>` 生成，生成失败输出 `FIXTURES_MISSING` / `FIXTURES_GENERATE_FAILED` / `FIXTURES_INCOMPLETE` 的明确 JSON 并返回 1，不再抛 `FileNotFoundError` traceback；报告增加 `fixtures.generated` 字段。干净解压后直接运行 `python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest` 两次均 13/13、`failure_branches` 3/3；`SKILL.md` 自查命令改为两步并注明自动生成。

## v1.4.0 / 交付包 v0.7.0（实测补证）

包体：46 个文本文件；包内未压缩总字节 323062（与包外 05_四件套.json 一致）。

- 修复一键导入不执行 edits：`run_pipeline.run_import()` 导入后读取 `case["edits"]`，落 `edits.json` 并调 `edit_page.py`；`result.json` 增加 `edit_apply`，写申请/实际生效/拒绝数，未全生效记 `EDIT_OPS_REJECTED` 或 `EDIT_PIPELINE_FAILED`。
- 修复 compress 无正文占位符只报错：`edit_page.py` 在无正文或正文为空时补 `T_body_fallback` 文本框继续执行，`edit_log` 记 `fallback=TEXTBOX_INSERTED`；无要点可压才明确 `skipped`。
- 新增 starting deck + 3 edits 用例：4 页导入 deck，3 条 edits 实际生效 3、版本 2、无 `STARTING_DECK_IMPORT_ONLY`；新增页数门禁用例（计划 6 页、PDF 7 页 → `partial` + `PAGE_COUNT_MISMATCH`），全量 11/0。
- 修复真实渲染：LibreOffice 真机导出 `deck.pdf`，`environment.selected=libreoffice`、`renderer_is_stub=false`，并从 PDF 首帧渲染 `preview.png`；`result.json` 增加 `preview_path/preview_ok`。
- 新增 `edit_log.py`：逐条记录指令、页、元素、改前、改后；`result.json` 增加 `edit_log`、`layout_diff`、`failure_branches`。
- 修复 `rewrite()` 清空文本后丢失字号/行距的问题，压缩正文时保留原字号与行距。
- 新增三类失败分支实测：目标形状缺失、正文占位符为空、字体未安装。
- 新增 `examples/edit_log.md`、`examples/result_evidence.json`、源目录增益汇总（v0.7.2 起移至根 `gain_report.json`）、`examples/selftest_output.txt` 与 `references/rubric-map.md`。
# CHANGELOG

## v1.3（复核修订）

- 新增 `nl_parse.py`：自由中文指令映射到 9 种 op，带 `confidence`、`reject_code`、`alternatives`；低于 0.7 记 `LOW_CONFIDENCE`，缺页号/页号越界/图表缺锚点分别记 `PAGE_REQUIRED`/`PAGE_OUT_OF_RANGE`/`PARAM_REQUIRED`，拒绝时不改版本。
- `edit_page.py` 加 `--instruction`：先解析再执行；`applied` 每条带 `instruction`、`page`、`element`，history 的 ops 同步落盘，供 `trace_check` 逐版核。
- `trace_check.py` 增加三字段硬校验：缺指令记 `NO_INSTRUCTION`，缺页记 `NO_PAGE`，缺元素记 `NO_ELEMENT`。
- 自测从 8 项扩到 9 项，新增 `nl_instruction_parse`（9 种 op 全覆盖 + 低置信度拒绝 + 端到端回溯），未删旧项；该测试 14/14 子检查通过。
- SKILL.md 补自然语言入口、拒绝码、三字段回溯，体积 4,974 B。

## v1.2（复核修订）

- `trace_check.py` 判据写死为"一个版本 + 一个具体页 + 一个具体元素"，5 版实跑 `checked=4, ok=true, failures=[]`；v2 三条指令改动页 [1,2,3]，v3 [3]，v4 [2]，v5 [1]。
- 隔离判据保持"目标页结构哈希与 slide 字节都变、其余页两者都不变"；v4→v5 `structure_changed_pages=[1]`，`non_target_structure_changed=[]`、`non_target_bytes_changed=[]`。
- SKILL.md 补 `--per-op`、`--isolation`、`trace_check` 的判据说明，体积 4,330 B。
- 自测 8 项，本轮新增 `isolation_and_trace`（含 edit_applied、isolation_p1/p2/p3、trace_ok 五个子检查），未合并旧项。

## v1.1（复核修订）

- 每页记 `page_sha256`（shapes + notes + layout），版本历史另记 `ops` 与 `target_pages`。
- `page_diff.py` 加 `slide_bytes()`（读 `ppt/slides/slideN.xml` 字节哈希）与 `isolation()`：判据改为"目标页变了、非目标页结构与字节都没变"，CLI `--isolation N`。
- `edit_page.py` 加 `--per-op`：每条指令单独记一版，便于逐条回溯。
- 新增 `trace_check.py`：真实改动页必须等于记录的 `target_pages`，改动元素必须与指令类型相符。
- 基线加"有图无图注"变体，判定函数 `judge_pptx()` 对基线与技能输出共用，输出逐页判定表 `baseline_pages.md`。
- 自测扩到 8 项：新增单页编辑隔离（三次）与回溯校验。

## v1.0（当前）

- 五套场景 profile 可用：group_meeting / opening / midterm / defense / review，页数与要点上限按场景生效。
- 图表页支持真图片与真表格：表格用“表头无数字、行首多为标签”打分推断列数，恢复 4 列 4 行的原表。
- 图注统一为“编号 + 标题 + 来源页”，表格页追加“数字取自原表”。
- 编辑九种操作，压缩与扩写都过数字复核，丢数字直接拒绝。
- 版本：每批编辑一版，记母版哈希、结构快照哈希、pptx 字节哈希；diff 逐页比文本/几何/图片/备注；回退可验证。
- 导出核对四查：页数、字体、图片对象数、文字边界；无渲染器不伪造通过。
- 自测 7 项全过，含加密材料、页数上限、回退一致性与重复运行确定性。
- 基线对照：图表引用完整率 0.0→1.0，版本层数 0→2。

## v0.9

- 补齐 page_diff 的 added/removed 语义，修掉 pages_changed 恒真条件。
- edit_page 在插图前先落盘，避免重载覆盖同批次改动。
- insert_chart 支持 record=False，纳入批次统一记账。

## v0.8

- 标题高度按量测口径重算（+26pt），溢出率从 1.0 降到 0。
- body_shape 不再回退到标题占位符，修掉“标题被写成要点”。
- 快照增加 table 结构，表格页不再被判 degraded。

## v0.7

- 首版骨架：索引、五 profile、九种编辑、快照与 diff、导出核对、result.json 契约。