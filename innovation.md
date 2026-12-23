# 创新点（academic-deck-editor）

## 1. 一份材料、五套取舍：场景不是模板，是页数与证据配额

组会 8 页 4 要点、答辩 16 页 5 要点、评审重结论、开题重计划——场景被写成“槽位序列 + 页数上限 + 要点上限”三件套，而不是五套 PPT 皮肤。

页数取 `min(场景上限, 用例上限)`，证据页数量由槽位里的 `evidence:N` 决定。换场景只换一个字符串，材料索引与锚点完全复用，改稿成本从“重做一版”降到“换一次配额”。

可验证：同一份 case 换 profile，页数、证据页数、笔记内容都随之变化，且每页锚点仍然成立。

## 2. 编辑是受约束的改写，不是自由输入

压缩不允许丢数字，扩写不允许出现原文没有的数字，插图必须四件套齐全，改页序必须同步重排锚点。

这些约束写在 `edit_page.py` 的数字复核与 `insert_chart.py` 的四件套校验里，越界就拒绝并给出拒绝码，而不是“改完看着还行”。

结果是：改十次稿，图表引用和数字来源不会漂。基线（原文堆叠）没有编辑能力，这一层差异无法用“多写点字”补上。

## 3. 版本是结构哈希，不是文件名

每版同时记三个哈希：母版哈希（判断有没有改坏母版）、结构快照哈希（判断内容是否真的变了）、pptx 字节哈希（判断文件是否被外部工具动过）。

diff 比快照不比字节，所以“只是重新保存了一次”不会被误判成改动；回退是拷回备份再记一版，历史只增不减，回退本身也可回溯。

配合 `--revert` 的自测断言（快照哈希、页数、母版哈希三项必须与原版一致），把“可回溯”从说法变成可复现的检查。

## v0.7.15 更新

- 证据可移植：示例证据 `examples/result_evidence.json` 的独立断言输入与失败分支输出路径全部改为包内相对路径，删除旧工作区绝对路径；`evidence_index.package_internal=true` 与关键文件 SHA256 由包内自检逐项核对，干净解压即可复现。

## v0.7.14 更新

- 编辑入口与留痕更稳：起始 deck 分支不依赖论文输入；缺页受众编辑按确定性规则选页并留 target_pages/page_selection；trace 采用按 op 允许集合并输出 expected_targets/actual_changed/unexpected。

## v0.7.13 更新

- 输入与入口：论文/模板/起始 deck 多键名与嵌套相对路径解析；缺省递归找唯一 PDF/非源 `.pptx`，多解优先名含 paper/material/input，仍多解 `PDF_INPUT_AMBIGUOUS`；未给 `--case` 默认探测 `/input/case.json`、`/input/input/case.json`，`--work`/`--output` 默认 `/app/work`、`/app/output`，无 case 写 `CASE_NOT_FOUND`。
- PDF 后端链：`pymupdf/fitz → resources.yaml` 命令 `→ pdftotext/pdfinfo/pdftoppm/pdfimages → pypdf`（仅文本）；修复 `Rect` tuple 解包与 CLI `get_drawings()` 像素带检测；无渲染器仍产索引并写 `asset_status="unavailable_no_renderer"`，不造假图。
- 复杂表裁图：合并单元格/多层表头/跨页/纯图片表改 `table_mode="image_crop"`、`assets/table_<n>.png`、`asset_sha256/bbox/source_page/caption/crop_scope`、limits `TABLE_CROP_AS_IMAGE`，证据页插图配题注/编号/来源页；无渲染/图像 `table_mode="text_unavailable"`、limits `TABLE_TEXT_UNAVAILABLE` 不硬阻断；仅契约要求原生表未满足记 `NATIVE_TABLE_REQUIRED_UNMET`。
- 编辑语义：`change_language` 支持 `translations.json` 与 target 字段，保持数字/单位/术语/引用，丢数字记 `NUMBER_LOST`，lang 别名 `en/english/英文`、`zh/中文`、`bilingual`；字符串 edits 与英文 NL 经 `nl_parse.py`（修复 move_page 分组，新增 `set_audience`）；低置信 `SKIPPED_LOW_CONFIDENCE` + `alternatives`；必需编辑失败 `EDIT_REQUIRED_FAILED` 降 `partial`，可选拒绝只进 `warnings`/`edits_rejected`。
- 回归：现有 selftest 合并 `v0713_regressions_check` 10 项，不新增文件。

## v0.7.12 更新

- 状态语义拆分：`scripts/make_result.py` 与 `scripts/run_pipeline.py` 将交付状态与审计/验证状态分开，`result.json` 新增 `status_detail`（`delivery_status`/`audit_status`/`verification_status`）、`warnings`、`audit_failures`、`verification_limited`、`export_unverified`、`pdf_required`。仅真实内容缺失、必需编辑全失败导致页面未达标、真实文本/表格溢出、`PAGE_COUNT_PLAN_VARIANCE`（v0.7.13 起复杂表改 `image_crop`/`text_unavailable` 不阻断）、`PAGE_UNBOUND`、契约要求 PDF 且转换器可用但导出失败、无效或损坏 deck 才 `partial`/`failed`；辅助审计、可选编辑被拒、渲染器缺失/桩渲染/PDF 未验证只写告警与验证受限字段，不自动降级。
- 无渲染器与桩渲染：有效 `deck.pptx` 保持 `status=ok`，`pdf_path="not_generated"`、`pdf_page_count=0`、`export_verified=false`、`export_unverified=true`，`verification_limited` 与 limits 记 `NO_RENDERER`/`NO_REAL_RENDERER`/`RENDERER_STUB_UNVERIFIED`，不伪造 PDF。
- 回归与文档：`selftest/run_selftest.py` 新增无渲染器 `ok`、辅助 trace 审计告警 `ok`、真实内容缺失/`PAGE_UNBOUND` `partial`、必需编辑全失败 `partial`、真实溢出 `partial`、缺页 `partial` 六类断言；`failure_branches.py` 与 `independent_assertions.py` 保留五类破损输入（母版 bytes、非目标 shape、历史 parent、缺 Poppler、缺 LibreOffice）结构化失败码与目标 SHA256 不变断言，`result_status` 允许有效 deck + 验证受限的 `ok`。包内文档改为中性产品与本地验证说明，不写非产品侧来源数据、历史评价信息或未经验证的跨运行方式结论；`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="script_baseline"`、`measured_gain=0.0`。

## v0.7.11 更新

- 默认图表动作自动推断单位：`scripts/run_pipeline.py` 的 `demo_ops` 从尚未使用且有资产/锚点的图件中依次调用 `insert_chart.infer_unit(anchor, figure)`，仅对首个可推断单位的图件生成 `insert_chart`；无可用候选时不追加必拒动作。`case_exp_12p` 默认自动选 `fig:3`、单位 `%`，3/3 编辑生效、0 拒绝。
- 回归：`selftest/run_selftest.py` 的 `chart_four_checks_case` 拆分自动运行目录与显式插入目录，新增 `default_ops_all_applied` 断言；显式无单位仍拒 `UNIT_MISSING`，显式 `%` 仍通过四件套检查。自测 18/18、失败分支 8/8、独立复核 10/10。
- 证据与口径：`examples/result_evidence.json` 升级为 `evidence_v0.7.11` 并刷新关键文件 SHA256；`gain_report.json` 保持 `arm="script_baseline"`、`measured_gain=0.0`。

## v0.7.10 更新

- retitle 字重保持：`scripts/edit_page.py` 的 `rewrite()` 克隆首个非空 run 的 `a:rPr` 并在重建 run 时恢复，保留原粗体、字体、字号与颜色；显式 `size` 参数仍可覆盖字号。
- 回归：`run_selftest.py` 新增 `retitle_title_weight_preserved`，`independent_assertions.py` 新增 `retitle_title_style`，独立比对 slide1/2/3 标题 run 的 bold/size/name；显式编辑主用例页 2 标题字重与页 1/3 一致，`edit_trace.ok=true`、`shape_isolation_ok=true`。
- 证据与口径：`examples/result_evidence.json` 升级为 `evidence_v0.7.10` 并记录当前关键文件 SHA256；`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="script_baseline"`、`measured_gain=0.0`。

## v0.7.9 更新

- 补 5 类破损输入负例：母版 bytes 被改、非目标 shape 被改、历史 parent 错误、缺 Poppler、缺 LibreOffice；均返回结构化失败并拒绝落盘，前后目标 deck SHA256 一致、非目标 shape 字节不变。
- 独立复核入口位于包内 `selftest/independent_assertions.py`（不 import 生成器，10 项断言，含 8 类失败分支），当前版本证据与哈希见 `examples/result_evidence.json` 与运行目录 `independent_assertions.json`/`failure_branches.json`，不依赖包外旧证据。
- `gain_report.json` 保持 `arm="script_baseline"`、`measured_gain=0.0`，不把手工基线写成其它运行方式对照。
