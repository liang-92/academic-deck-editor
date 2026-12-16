## v1.6.0 / 提交包 v0.7.2（根增益报告、契约显式化与提交说明三块）

包体：47 个文本文件；包内未压缩总字节 353,516（以包根 `compliance_check.py` 实测为准）。

- 将示例目录下的增益汇总迁移为根目录 `gain_report.json`（文件数保持 47，未新增文件）：保留 n=3 真实基线 vs 技能指标，并新增 `efficiency` 分项，记录本机 `time.perf_counter` 实测墙钟耗时与命令级轮次——每个 case 2 条命令（`run_pipeline.py` + `baseline_compare.py`）、6 条命令全部 rc=0、0 重试；主路径平均 7.876 s、基线对照 4.677 s、单 case 合计平均 12.553 s，逐例为 13.03 / 12.755 / 11.874 s。
- `examples/case_exp.json` 显式补入 `output_contract`（`required_fields`、`status_enum`、`page_status_enum`、`page_required_keys`，与 `scripts/common.py` 默认契约和 `scripts/contract_guard.py` 校验口径一致），文档化主路径 `contract_guard.py` 返回 0。
- `SUBMISSION.md` 增加“好任务 / 好作品 / 好效果”三块明确标题与摘要，原有“一、这是什么”至“八、复现”全部保留；`examples/README.md` 同步说明 `output_contract` 与根 `gain_report.json`。
- 同步 `README.md`、`SUBMISSION.md`、`SKILL.md`、`references/rubric-map.md`、`examples/edit_log.md`、`examples/result_evidence.json`、`examples/selftest_output.txt` 的路径与版本标识为 v0.7.2；功能逻辑不改，12p/1p/失败分支/自测/干净解压行为保持 v0.7.1 冻结态。

## v1.5.0 / 提交包 v0.7.1（夹具、12 页编辑与 1 页 no-op）

包体：47 个文本文件；包内未压缩总字节 344,140（以包根 `compliance_check.py` 实测为准）。

- 新增 `examples/make_demo.py`：纯代码生成 12 页 / 1 页 starting_deck、模板与 case；包内不携带 PPTX/PDF。
- `make_fixtures.build_starting_deck` 支持 `pages`、`case_id`、`filename`、`edits`，新增 12p 与 1p case；12p 三条 edits 为 retitle 第 2 页、set_notes 第 1 页、compress 第 3 页。
- `run_pipeline.run_import` 对 1 页 deck 明确写 `INSUFFICIENT_PAGES` + `NO_OP`，`edits_applied=0`，`status=partial`，不静默编辑。
- `result.json` 增加顶层 `edits_requested/edits_applied/edits_rejected/export_ok/guard`，与 stdout 摘要一致；导入路径补 `page_diff`。
- 12p 实测 `status=ok`、12 页、PDF 12 页、`version=2`、3/3 生效、`export_ok=true`、`guard=true`、`preview_ok=true`；1p 实测 `partial`、0/1、`no_op=true`。
- 自测新增 12p 与 1p 检查，全量 13/0（原 11/0）。
- 新增真实 12p `examples/edit_log.md`、`examples/result_evidence.json` 与三例 gain 聚合。
- `selftest/run_selftest.py` 新增 `ensure_fixtures()`：关键夹具缺失时自动调用 `selftest/make_fixtures.py --out <fixtures>` 生成，生成失败输出 `FIXTURES_MISSING` / `FIXTURES_GENERATE_FAILED` / `FIXTURES_INCOMPLETE` 的明确 JSON 并返回 1，不再抛 `FileNotFoundError` traceback；报告增加 `fixtures.generated` 字段。干净解压后直接运行 `python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest` 两次均 13/13、`failure_branches` 3/3；`SKILL.md` 自查命令改为两步并注明自动生成。

## v1.4.0 / 提交包 v0.7.0（第一轮平台实测后补证）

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

## v1.3（第三轮复核）

- 新增 `nl_parse.py`：自由中文指令映射到 9 种 op，带 `confidence`、`reject_code`、`alternatives`；低于 0.7 记 `LOW_CONFIDENCE`，缺页号/页号越界/图表缺锚点分别记 `PAGE_REQUIRED`/`PAGE_OUT_OF_RANGE`/`PARAM_REQUIRED`，拒绝时不改版本。
- `edit_page.py` 加 `--instruction`：先解析再执行；`applied` 每条带 `instruction`、`page`、`element`，history 的 ops 同步落盘，供 `trace_check` 逐版核。
- `trace_check.py` 增加三字段硬校验：缺指令记 `NO_INSTRUCTION`，缺页记 `NO_PAGE`，缺元素记 `NO_ELEMENT`。
- 自测从 8 项扩到 9 项，新增 `nl_instruction_parse`（9 种 op 全覆盖 + 低置信度拒绝 + 端到端回溯），未删旧项；该测试 14/14 子检查通过。
- SKILL.md 补自然语言入口、拒绝码、三字段回溯，体积 4,974 B。

## v1.2（第二轮复核）

- `trace_check.py` 判据写死为"一个版本 + 一个具体页 + 一个具体元素"，5 版实跑 `checked=4, ok=true, failures=[]`；v2 三条指令改动页 [1,2,3]，v3 [3]，v4 [2]，v5 [1]。
- 隔离判据保持"目标页结构哈希与 slide 字节都变、其余页两者都不变"；v4→v5 `structure_changed_pages=[1]`，`non_target_structure_changed=[]`、`non_target_bytes_changed=[]`。
- SKILL.md 补 `--per-op`、`--isolation`、`trace_check` 的判据说明，体积 4,330 B。
- 自测 8 项，本轮新增 `isolation_and_trace`（含 edit_applied、isolation_p1/p2/p3、trace_ok 五个子检查），未合并旧项。

## v1.1（第一轮复核）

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