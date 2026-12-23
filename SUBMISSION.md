# SUBMISSION（academic-deck-editor）

版本：v0.7.15

包体：49 个文本文件（包内未压缩总字节以包根 `compliance_check.py` 实测为准）。根目录 `gain_report.json` 为手工编辑基线 vs 技能编辑的本地脚本对照（`measured_gain=0.0`）。

## 好任务

学术汇报改稿的真实任务是“同一份论文，按场景讲不同页数、只改指定页、改完还能回溯和核对”，而不是每次重做一份 PPT。本包处理的任务明确、可验收：给定论文 PDF 与模板生成场景骨架，或导入已有 deck，按结构化指令逐页局部编辑，每次改动落到具体页与元素，输出可 diff、可回退、可核对导出的结果。

## 好作品

academic-deck-editor 把改稿拆成可检验的闭环：材料索引/场景骨架 → 逐页编辑（retitle/set_notes/compress/move_page/swap_pages/delete_page/translate/change_language/set_audience，支持字符串与对象 edits 及中英文自然语言）→ 版本快照与回退 → 逐页 diff 与形状级隔离 → 页级金标准 → 导出一致性核对 → 契约守卫。模板只读、版式不动，每条指令留改前/改后与目标页，失败有明确原因码（`TITLE_SHAPE_MISSING`、`BODY_PLACEHOLDER_EMPTY`、`FONT_NOT_INSTALLED`、`PAGE_NOT_FOUND`、`UNIT_MISSING` 等），不静默改稿、不伪造成功。导入已有 deck 时 `case["edits"]` 非空默认执行并记录 `edit_apply`/`edit_log`/`page_diff`，显式 `apply_edits=true` 兼容、显式 `false` 可关闭；`edits` 为空或缺失按零条编辑正常导入，不判异常。

## 好效果

12 页 `starting_deck` 主用例本地实测：`status=ok`、`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`page_count_source="pptx"`、`version=2`、`edits_requested=3`、`edits_applied=3`、`edits_rejected=0`、`export_ok=true`、`guard=true`、`preview_ok=true`；`page_diffs` 显示 `diff_v1_v2.json` 变化页 `[1,2,3]`、`pass=true`；`history_audit.chain_ok=true`（2 版快照/备份 digest 一致）；`edit_trace` 形状级隔离通过（页 1 只改备注、页 2 只改 `T_title`、页 3 只改 `T_body`）；`page_gold` 37 项全过；导出四查（页数/字体/图片/边界）全 true。显式 `apply_edits=true` 兼容通过；移除 `apply_edits` 字段后同一 12 页用例仍默认执行 edits（3/3、version=2、`edit_log` 3 行、`page_diff` 12→12、`status=ok`）；`edits=[]` 时只导入，`status=ok`、version=1、`STARTING_DECK_IMPORT_ONLY`。1 页 deck 空 edits 导入 `status=ok`；未写 `apply_edits` 的越界编辑默认执行被拒，只记 `EDIT_OPS_REJECTED`、`status` 仍 ok。自测 19/19、失败分支 8/8（含 5 类破损负例：母版 bytes 被改、非目标 shape 被改、历史 parent 错误、缺 Poppler、缺 LibreOffice）、独立复核 10/10。根 `gain_report.json` 记录手工编辑基线 vs 技能对照：版本快照 0→2、history 0→2、edit_log 0→3、形状级隔离 false→true、真实回退 false→true、页级金标准检查项 17→37 且通过率 1.0→1.0、导出四查 1.0→1.0。

## 一、这是什么

把一份论文材料翻译成对应场景的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出核对。核心主张：改稿不该重做，每一版都要能 diff、能回退、能核对。

## 二、怎么用

```text
python examples/make_demo.py --out examples/_fixtures
python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run/12p
```

`examples/case_exp.json` 显式声明 `apply_edits=true`（兼容写法），导入 12 页 starting_deck 后执行 retitle / set_notes / compress 三条 edits，并记录 `edit_apply` 与 `edit_log`；即使移除该字段，只要 `edits` 非空也默认执行；场景换 `--profile`（group_meeting / opening / midterm / defense / review）。

## 三、实际效果（本机 Windows，LibreOffice 真实渲染）

| 用例 | 场景 | 页数 | 版本 | 编辑 | 导出四查 | result |
| --- | --- | --- | --- | --- | --- | --- |
| starting_deck 12p + 3 edits（默认或显式兼容） | group_meeting | 12 / PDF 12 | 2 | 3 生效 / 0 拒绝 | 全过 | ok |
| starting_deck 1p（edits 为空导入） | group_meeting | 1 / PDF 1 | 1 | 0 生效 / 0 拒绝 | 全过 | ok（STARTING_DECK_IMPORT_ONLY） |
| starting_deck 1p + 越界 edit（未写 apply_edits） | group_meeting | 1 / PDF 1 | 1 | 0 生效 / 1 拒绝（no-op） | 全过 | ok（EDIT_OPS_REJECTED） |
| 页数门禁用例 | group_meeting | 计划 6 / 成稿 6 / PDF 7 | 2 | — | — | ok（PAGE_COUNT_MISMATCH） |

12p 主用例 result.json：`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`page_count_source="pptx"`、`version=2`、`edits_requested=3`、`edits_applied=3`、`edits_rejected=0`、`export_ok=true`、`guard=true`、`preview_ok=true`；`page_diffs[0]` 的 `pages_from=12`、`pages_to=12`、`pages_changed=[1,2,3]`、`pass=true`。版面对比：位移 0、非目标页位移 0、字号变化 0、行距变化 0、`pass=true`。`page_gold.pass_rate=1.0`、`edit_trace.ok=true`、`shape_isolation_ok=true`、`export.checks` 四项全 true、`export.pdf_sha256` 由当次导出的 `deck.pdf` 实际计算并写入 `result.json`（PDF 含生成时间元数据，不在文档中固定哈希）。

1p 用例 result.json：空 edits 导入为 `status=ok`、`page_count=1`、`planned_page_count=1`、`pdf_page_count=1`、`page_count_source="pptx"`、`version=1`、`edits_requested=0`、`edits_applied=0`、`edits_rejected=0`、`limits=["STARTING_DECK_IMPORT_ONLY"]`。未写 `apply_edits` 且 retitle 指向不存在的第 2 页时：`status=ok`、`page_count=1`、`planned_page_count=1`、`page_count_source="pptx"`、`version=1`、`edits_requested=1`、`edits_applied=0`、`edits_rejected=1`、`edit_apply.no_op=true`、`failures` 含 `EDIT_OPS_REJECTED`、`limits=["EDIT_OPS_REJECTED"]`；文件有效写出所以主状态保持 ok。

页数来源语义：顶层 `page_count` 取最终成稿实际页数（有 PPTX 时等于实际幻灯片数，仅 PDF 时取 PDF 页数，无有效输出为 0），`page_count_source ∈ {"pptx","pdf","none"}`；`planned_page_count` 单列计划页数，`pdf_page_count` 单列最终 PDF 实际页数（未导出或失败出口写整数 `0`；`pptx_path/pdf_path` 未生成写 `"not_generated"` 哨兵）。实际成稿与计划不同记交付阻断 `PAGE_COUNT_PLAN_VARIANCE`；最终成稿与 PDF 不一致只记 `PAGE_COUNT_MISMATCH` 到 `warnings`/`audit_failures` 与 limits，不自动降级。`contract_guard.py` 校验来源枚举、`page_count==len(pages)`、`pptx` 来源等于 PPTX 实际页数、`pdf` 来源等于 `pdf_page_count`、无输出时 `none/0`。

自测：`{"passed": 19, "failed": 0, "determinism": true}`；含 12p 未写 `apply_edits` 默认执行 3/3 与显式 `apply_edits=true` 兼容、4p 3 条编辑及文本框 fallback、空 edits 只导入、1p 越界编辑默认执行被拒不改主状态、页数核对（计划 6 页、成稿 6 页、PDF 7 页 → `status=ok` + `PAGE_COUNT_MISMATCH`，`page_count=6`、`planned_page_count=6`、`pdf_page_count=7`、`page_count_source="pptx"`；合成计划 8 页、成稿 7 页 → `PAGE_COUNT_PLAN_VARIANCE`）、真实回退（快照匹配/版本链）、形状级隔离、图表四件套（默认动作自动推断单位并 3/3 生效/显式无单位拒 `UNIT_MISSING`/显式单位插入成功且四项检查全真/编号唯一/引用/图注）、页级金标准正反例、手工编辑基线对照与重复运行一致性。失败分支 8 类：前 3 类为 `TITLE_SHAPE_MISSING`/`BODY_PLACEHOLDER_EMPTY`/`FONT_NOT_INSTALLED`，新增 `MASTER_BYTES_MODIFIED`（改 slideMaster 字节，`MASTER_MODIFIED` 拒绝且目标 deck SHA256 前后一致）、`NON_TARGET_SHAPE_CHANGED`（改非目标页形状，`UNEXPECTED_SHAPE_BYTES_CHANGE` 拒绝，非目标 shape 字节不变）、`HISTORY_PARENT_MISMATCH`（坏历史 parent，`HISTORY_PARENT_MISMATCH` 拒绝）、`POPPLER_MISSING`/`LIBREOFFICE_MISSING`（经 `DECK_TOOL_PATH` 与 `DECK_DISABLE_SYSTEM_FALLBACKS=1` 受控 stub/空目录触发，返回 `POPPLER_MISSING`/`LIBREOFFICE_MISSING` 并清空产物）。独立复核入口 `python selftest/independent_assertions.py --fixtures selftest/_fixtures --out selftest/_run/indep` 不 import 生成器，10/10 断言通过。`edit_page.rewrite` 保留原 run 的 `a:rPr` 字符样式，显式编辑主用例 retitle 后第 2 页标题的字重/字体/字号与第 1/3 页粗体标题一致，`edit_trace.ok=true`、`shape_isolation_ok=true`。状态回归覆盖：仅辅助 trace 审计失败时有效 deck 仍 `status=ok` + `warnings`/`audit_failures`；无真实渲染器/桩渲染仍 `status=ok` 且 `export_verified=false`、`export_unverified=true`、`pdf_path="not_generated"`、`pdf_page_count=0`；真实内容缺失、必需编辑全失败、真实溢出、缺页降 `partial`；损坏 deck 为 `failed`。五类破损输入（母版 bytes 被改、非目标 shape 被改、历史 parent 错误、缺 Poppler、缺 LibreOffice）均返回预期结构化失败码，拒绝前后目标 deck SHA256 一致且非目标 shape 字节不变。

## 四、使用增益（基线 vs 技能，同一把尺子）

基线是“手工编辑基线”：载入同一 `starting_deck` 后按页朴素改写标题/备注/正文并直接导出，不保形状隔离、不写版本快照与 edit_log、无真实回退、无页级金标准校验；技能侧走 `edit_page + deck_state + export_verify` 完整链路，两边同一 `export_verify` 四查。这是可复现的手工编辑本地脚本对照。`gain_report.json` 记 `mode="starting_deck_manual_edit_baseline"`、`method.arm="script_baseline"`、`measured_gain=0.0`。

| 指标（主用例实测） | 手工基线 | 技能 | 说明 |
| --- | --- | --- | --- |
| 版本快照层数 / history 版本历史 | 0 / 0 | 2 / 2 | 每版快照与 pptx 备份齐全、digest 一致 |
| edit_log 行数 | 0 | 3 | 每条指令含 instruction/page/element 与改前后 |
| 形状级隔离通过 | false | true | 仅目标页目标形状变化，其余页哈希不变 |
| 真实回退能力 | false | true | `--revert` 新建版本并复用目标快照哈希 |
| 页级金标准检查项 / 通过率 | 17 / 1.0 | 38 / 1.0 | 页数、未改页哈希、标题/要点/备注约束 |
| 导出四查通过率 | 1.0 | 1.0 | 两边都能导出且不出界，这项不构成增益，如实记录 |

原始前后输出与产物哈希保存于 `gain_report.json` 与 `manual_baseline_raw.json`。

## 四之四、v0.7.15 新增回归

- `examples/result_evidence.json` 在干净包内用包内相对命令重建：`evidence_index.version=v0.7.15`、`case_id=evidence_v0.7.15`、`package_internal=true`，`independent_assertions.assertions[].inputs` 全部为 `selftest/_fixtures/...` 或 `selftest/_run/...` 相对路径，文件内零系统用户目录前缀与其它外部绝对路径；`key_file_sha256` 全部与当前包内文件实际 SHA256 一致。
- `run_selftest.py` 的 `v0714_regressions_check` 新增第 7 项 `evidence_package_internal_consistent`，对例子包版本、包内相对声明、外部路径零命中、`inputs` 相对形式与关键文件 SHA256 逐项自检；顶层自测仍 19/19，失败分支 8/8，独立断言 10/10，三组既有案例与 round9 探针不回退。

## 四之三、v0.7.14 新增回归

- `starting_deck`-only（无 paper PDF、无 template、别名键）可直接进入编辑分支，`status=ok` 且不出现 `PDF_INPUT_NOT_FOUND`；必需编辑失败仍 `partial/EDIT_REQUIRED_FAILED`，可选低置信仍 `ok`。
- 自然语言 `change audience to undergraduate` 缺页号时确定性选首个正文页（`page=2`、`target_pages=[2]`、`page_selection` 记录），真实改写正文非数字文本并保留数字；显式 `set_audience` 后 `edit_trace.ok=true`、`shape_isolation_ok=true`、`expected_targets`/`actual_changed`/`unexpected` 为空，无 `EDIT_TRACE_FAILED`。
- 三条编辑隔离用例 `3/3` 生效，非目标页 XML 字节不变；既有翻译、中英文 NL 改标题、压缩、数字保护与形状隔离负例不回归。

## 四之二、v0.7.13 新增回归

- 输入路径别名（`material_path` + 嵌套 `input/` 相对路径）与默认 `/input` 探测演练；空输入目录写 `CASE_NOT_FOUND` 结构化失败无 traceback。
- PDF 后端链：禁用 `pymupdf` 时用 `pdftotext/pdfinfo/pdftoppm/pdfimages` 完成索引与建稿；仅文本后端无渲染器时图写 `asset_status="unavailable_no_renderer"`、不造假图，有效 deck 仍 `status=ok` 且 PDF 字段诚实。
- 复杂表 `image_crop`（`assets/table_<n>.png`、`asset_sha256/bbox/source_page/caption/crop_scope`、limits `TABLE_CROP_AS_IMAGE`）与有效稿 `status=ok`；辅助 `NUMBER_UNTRACEABLE` 仅告警。
- 任意中文标题（如“不同剂量组的炎症因子变化趋势”）经 `translations.json` 生成英文且数字保持；字符串 edits 与英文指令经 `nl_parse.py` 执行，低置信 `SKIPPED_LOW_CONFIDENCE` 带 `alternatives` 不影响其他编辑；`set_audience` 不丢数字；必需编辑失败 `partial`、可选编辑拒绝仍 `ok`。

## 五、创新增益

1. 场景是配额不是皮肤：槽位序列 + 页数上限 + 要点上限，换场景只换一个字符串。
2. 编辑受约束：压缩不丢数字、扩写不造数字、插图四件套（锚点/资产/编号唯一/单位/引用/图注）不齐不插，越界给拒绝码。
3. 版本是结构哈希：母版哈希防改坏、快照哈希判内容、字节哈希防外部改动；diff 比快照不比字节；历史每版可验证并支持真实回退。
4. 证据可审计：`history_audit`、`page_diffs`、`edit_trace` 形状级隔离、`page_gold` 页级金标准、`export.checks` 四查与字体/图片/越界明细均写入 `result.json`，；交付硬缺陷（真实内容缺失、必需编辑全失败、真实溢出、缺页、复杂表由 `image_crop`/`text_unavailable` 承载不阻断，损坏 deck）按 `partial`/`failed` 处理；辅助审计（`edit_trace`、`NUMBER_UNTRACEABLE`、母版/历史父链、layout/coverage/page_gold）写入 `warnings`/`audit_failures`，不自动把有效成稿降 `partial`。
5. 失败分支可执行：找不到标题形状拒绝改写；正文占位符为空时插 `T_body_fallback` 文本框，不只报 `BODY_SHAPE_MISSING`；字体缺失保留模板声明字体并记录 `available=false`/`fallback_reason`，度量改用已装字体，不硬改模板字体。

## 六、可靠与体验

- 失败有码：PDF_ENCRYPTED、PDF_NO_TEXT、INDEX_FAILED、MASTER_MODIFIED、NO_RENDERER、NUMBER_LOST、ASSET_MISSING、UNIT_MISSING、EDIT_OPS_REJECTED、PAGE_COUNT_MISMATCH、PAGE_COUNT_PLAN_VARIANCE 等，写进 result.json 的 failures/limits。
- 状态语义（v0.7.13）：`status_detail` 分列 `delivery_status`/`audit_status`/`verification_status`。有效 `deck.pptx` 可打开且无交付硬缺陷为 `ok`；真实内容缺失、必需编辑全部失败导致页面未达标、真实文本/表格溢出或结构破坏、`PAGE_COUNT_PLAN_VARIANCE`、`PAGE_UNBOUND`、契约要求原生表未满足（`NATIVE_TABLE_REQUIRED_UNMET`）、必需编辑失败（`EDIT_REQUIRED_FAILED`）、契约要求 PDF 且转换器可用但失败、损坏或无效 deck 为 `partial`/`failed`。`edit_trace.ok=false`、`NUMBER_UNTRACEABLE`、母版/历史父链/隔离审计异常、layout/coverage/page_gold 未过、单个可选编辑被拒（必需编辑失败记 `EDIT_REQUIRED_FAILED` 并阻断）、无真实渲染器/桩渲染/PDF 未验证只写 `warnings`/`audit_failures`/`verification_limited`，不改顶层状态；无渲染器时 `pdf_path="not_generated"`、`pdf_page_count=0`、`export_verified=false`。
- 契约守卫独立成脚本，退出码 1 即不合法，可接 CI。`guard` 位于一级契约必需字段之外：流水线先按契约字段写 `result.json` 并跑 `contract_guard.py`，通过后写回 `guard=true`，再对含 `guard` 的最终文件复跑 `contract_guard.py`，返回码 0（额外字段允许，兼容 `DEFAULT_CONTRACT` 与 `examples/case_exp.json` 的 `output_contract`）。

## 七、已知边界

见 LIMITS.md：扫描件/图片 PDF 直接 `PDF_NO_TEXT` 不做 OCR；双栏顺序仍为近似；合并单元格、跨页表、多层表头等复杂表改裁 `assets/table_<n>.png`（`table_mode=image_crop`、limits `TABLE_CROP_AS_IMAGE`）或 `table_mode=text_unavailable`，不阻断；上下标压平记 limits；样式 diff 覆盖字体/字号/颜色/边框/对齐指纹；fake_office_renderer 桩不冒充真实渲染。12p 验收走 starting_deck 导入路径，不是“材料→骨架 12 页”路径。

## 八、复现

```text
python selftest/make_fixtures.py --out selftest/_fixtures
python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest
python examples/make_demo.py --out examples/_fixtures
python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run/12p
python scripts/baseline_compare.py --case examples/case_exp.json --work examples/_run/12p
python scripts/run_pipeline.py --case examples/_fixtures/cases/case_starting_deck_1p.json --work examples/_run/1p
python selftest/failure_branches.py --work examples/_run/12p --out examples/_run/failure_branches
python selftest/independent_assertions.py --fixtures selftest/_fixtures --out selftest/_run/indep
python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run --exclude examples/_fixtures --exclude examples/_run
```

`selftest/_fixtures` 缺失时直接运行 `python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest` 也会自动调用 `make_fixtures.py` 生成夹具，不再报 `FileNotFoundError`；生成器不可用或失败时输出 `FIXTURES_*` JSON 错误并返回 1。干净解压单步复跑为 `{"passed": 19, "failed": 0, "determinism": true}`，`failure_branches.py` 为 8 类全 pass（`failure_branches.json` 为 8 元素列表）；`independent_assertions.py` 输出 `passed=10, failed=0` 与 `independent_assertions.json`。当前新版本证据索引与文件哈希记录在 `examples/result_evidence.json`（`case_id=evidence_v0.7.15`，含 `evidence_index` 的包内脚本 SHA256 与验证命令，全部路径为包内相对形式），

`examples/case_exp.json` 已显式内置 `output_contract`（`required_fields`、`status_enum`、`page_status_enum`、`page_required_keys`、`page_count_source_enum=["pptx","pdf","none"]`，与 `scripts/contract_guard.py` 及 `scripts/common.py` 的默认契约一致）。按文档两步生成夹具后运行主用例，`scripts/contract_guard.py --case examples/case_exp.json --result <work>/result.json` 返回 0（最终 `result.json` 含 `guard=true` 仍返回 0）；`gain_report.json` 为手工编辑基线 vs 技能实测对照。