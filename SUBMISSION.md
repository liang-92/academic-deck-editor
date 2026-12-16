# SUBMISSION（题 B：academic-deck-editor）

版本：v0.7.2

包体：47 个文本文件；包内未压缩总字节 353,516（以包根 `compliance_check.py` 实测为准）。根目录 `gain_report.json` 为真实基线汇总。

## 好任务

学术汇报改稿的真实任务是“同一份论文，按场景讲不同页数、只改指定页、改完还能回溯和核对”，而不是每次重做一份 PPT。本包处理的任务明确、可验收：给定论文 PDF 与模板生成场景骨架，或导入已有 deck，按结构化指令逐页局部编辑，每次改动落到具体页与元素，输出可 diff、可回退、可核对导出的结果。

## 好作品

academic-deck-editor 把改稿拆成可检验的闭环：材料索引/场景骨架 → 逐页编辑（retitle/set_notes/compress 等 9 种结构化指令）→ 版本快照与回退 → 导出一致性核对 → 契约守卫。模板只读、版式不动，每条指令留改前/改后与目标页，失败有明确原因码（`INSUFFICIENT_PAGES`、`TITLE_SHAPE_MISSING`、`BODY_PLACEHOLDER_EMPTY`、`FONT_NOT_INSTALLED` 等），不静默改稿、不伪造成功。

## 好效果

12 页 `starting_deck` 主用例实测：`status=ok`、`page_count=12`、`pdf_page_count=12`、`version=2`、`edits_requested=3`、`edits_applied=3`、`edits_rejected=0`、`export_ok=true`、`guard=true`、`preview_ok=true`；`page_diff` 变化页 1/2/3，版面对比位移 0、字号变化 0、行距变化 0；1 页 deck 明确 `partial` + `INSUFFICIENT_PAGES` + `no_op=true`；自测 13/13、失败分支 3/3。根 `gain_report.json` 记录 n=3 真实基线 vs 技能指标（图表引用完整率 0→1、版本层数 0→2、编辑影响面 0.425）及本机实测耗时/命令轮次。

## 一、这是什么

把一份论文材料翻译成对应场景的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出核对。核心主张：改稿不该重做，每一版都要能 diff、能回退、能核对。

## 二、怎么用

```text
python examples/make_demo.py --out examples/_fixtures
python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run/12p
```

`examples/case_exp.json` 导入 12 页 starting_deck，再执行 retitle / set_notes / compress 三条 edits。场景换 `--profile`（group_meeting / opening / midterm / defense / review）。

## 三、实际效果（本机 Windows，LibreOffice 真实渲染）

| 用例 | 场景 | 页数 | 版本 | 编辑 | 导出四查 | result |
| --- | --- | --- | --- | --- | --- | --- |
| starting_deck 12p + 3 edits | group_meeting | 12 / PDF 12 | 2 | 3 生效 / 0 拒绝 | 全过 | ok |
| starting_deck 1p + 1 edit | group_meeting | 1 / PDF 1 | 1 | 0 生效 / 1 拒绝（no-op） | 全过 | partial（INSUFFICIENT_PAGES） |
| 页数门禁用例 | group_meeting | 计划 6 / PDF 7 | 2 | — | — | partial（PAGE_COUNT_MISMATCH） |

12p 主用例 result.json：`page_count=12`、`planned_page_count=12`、`pdf_page_count=12`、`version=2`、`edits_requested=3`、`edits_applied=3`、`edits_rejected=0`、`export_ok=true`、`guard=true`、`preview_ok=true`；`page_diff` 的 `pages_from=12`、`pages_to=12`，变化页 1/2/3。版面对比：位移 0、非目标页位移 0、字号变化 0、行距变化 0、`pass=true`。

1p 用例 result.json：`status=partial`、`page_count=1`、`edits_applied=0`、`edits_rejected=1`、`no_op=true`、`failures` 含 `INSUFFICIENT_PAGES`、`limits=["INSUFFICIENT_PAGES","NO_OP"]`。

自测：`{"passed": 13, "failed": 0, "determinism": true}`；含一键导入执行 3 条 edits、12p 3/3、1p no-op、页数门禁（计划 6 页、PDF 7 页 → `partial` + `PAGE_COUNT_MISMATCH`）、回退断言与重复运行一致性。

## 四、使用增益（基线 vs 技能，同一把尺子）

基线是“一页一章把原文倒进 PPT”：不插图、不写图注、不写备注、不留版本。这是可复现的 naive 基线，不是同一 LLM 提示词开关；本机没有模型接口，不伪造同提示词输出。

| 指标（n=3 均值） | 基线 | 技能 | 说明 |
| --- | --- | --- | --- |
| 图表引用完整率 | 0.0 | 1.0 | 图注含编号、标题、来源页 |
| 版本可回溯层数 | 0 | 2 | 骨架 v1 + 编辑 v2，每版三个哈希 |
| 编辑影响面 | 不可测 | 0.425 | 三例编辑改动页占比 0.375 / 0.5 / 0.4 |
| 导出四查通过率 | 1.0 | 1.0 | 两边都能导出且不出界，这项不构成增益，如实记录 |

## 五、创新增益

1. 场景是配额不是皮肤：槽位序列 + 页数上限 + 要点上限，换场景只换一个字符串。
2. 编辑受约束：压缩不丢数字、扩写不造数字、插图四件套不齐不插，越界给拒绝码。
3. 版本是结构哈希：母版哈希防改坏、快照哈希判内容、字节哈希防外部改动；diff 比快照不比字节。
4. 失败分支可执行：找不到标题形状拒绝改写；正文占位符为空时插 `T_body_fallback` 文本框，不只报 `BODY_SHAPE_MISSING`；字体缺失切已安装 CJK 字体并记原因。

## 六、可靠与体验

- 失败有码：PDF_ENCRYPTED、PDF_NO_TEXT、INDEX_FAILED、MASTER_MODIFIED、NO_RENDERER、NUMBER_LOST、ASSET_MISSING、INSUFFICIENT_PAGES 等，写进 result.json 的 failures/limits。
- 无渲染器不伪造通过：export_verify 记未执行，status 降为 partial。
- 契约守卫独立成脚本，退出码 1 即不合法，可接 CI。

## 七、已知边界

见 LIMITS.md：扫描件、双栏顺序、合并单元格表格、上下标单位、样式级变更不入 diff；12p 验收走 starting_deck 导入路径，不是“材料→骨架 12 页”路径。

## 八、复现

```text
python selftest/make_fixtures.py --out selftest/_fixtures
python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest
python examples/make_demo.py --out examples/_fixtures
python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run/12p
python scripts/run_pipeline.py --case examples/_fixtures/cases/case_starting_deck_1p.json --work examples/_run/1p
python selftest/failure_branches.py --work examples/_run/12p --out examples/_run/failure_branches
python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run --exclude examples/_fixtures --exclude examples/_run
```

`selftest/_fixtures` 缺失时直接运行 `python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest` 也会自动调用 `make_fixtures.py` 生成夹具，不再报 `FileNotFoundError`；生成器不可用或失败时输出 `FIXTURES_*` JSON 错误并返回 1。干净解压单步复跑两次均为 `{"passed": 13, "failed": 0, "determinism": true}`，`failure_branches.py` 为 `{"cases": 3, "pass": true}`。

`examples/case_exp.json` 已显式内置 `output_contract`（`required_fields`、`status_enum`、`page_status_enum`、`page_required_keys`，与 `scripts/contract_guard.py` 及 `scripts/common.py` 的默认契约一致）。按文档两步生成夹具后运行主用例，`scripts/contract_guard.py --case examples/case_exp.json --result <work>/result.json` 返回 0；`gain_report.json` 为根目录 n=3 真实基线汇总与实测耗时/轮次，`efficiency.measurement` 记录计时方法。