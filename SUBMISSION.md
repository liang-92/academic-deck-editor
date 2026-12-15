# SUBMISSION（题 B：academic-deck-editor）

包体：46 个文本文件；包内未压缩总字节 323062（含本文件，与包外 05_四件套.json 一致）。

## 一、这是什么

把一份论文材料翻译成对应场景的学术 PPT 骨架，并支持逐页局部编辑、图表插入、版本回溯、导出核对。核心主张：改稿不该重做，每一版都要能 diff、能回退、能核对。

## 二、怎么用

```
python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run --profile group_meeting
```

场景换 `--profile`（group_meeting / opening / midterm / defense / review），材料与锚点全复用。

## 三、实际效果（本机 Windows，LibreOffice 主用例 + PowerPoint COM 4 页导入用例，均为真实运行）

| 用例 | 场景 | 页数 | 版本 | 编辑 | 导出四查 | result |
| --- | --- | --- | --- | --- | --- | --- |
| case_exp_12p | group_meeting | 6（上限 8） | 2 | 3 生效 / 0 拒绝 | 全过 | ok |
| starting_deck_edits_4p | 导入 + 编辑 | 4 | 2 | 3 生效 / 0 拒绝 | 全过 | ok |
| case_review_10p | review | 5（上限 10） | 2 | 2 / 0 | 未导出（skip-pdf） | partial（NO_RENDERER） |
| case_theory_14p | midterm | 6（上限 12） | 2 | 2 / 0 | 未导出 | partial |
| edge_page_limit_4 | defense | 4（上限 4） | 2 | 3 / 0 | 未导出 | partial |
| edge_encrypted_pdf | group_meeting | 0 | 0 | — | — | failed（PDF_ENCRYPTED） |

自测：`{"passed": 11, "failed": 0, "determinism": true}`，含一键导入执行 3 条 edits、页数门禁（计划 6 页、PDF 7 页 → `partial` + `PAGE_COUNT_MISMATCH`）、回退断言（快照哈希、页数、母版哈希三项与原版一致）与重复运行一致性。

## 四、使用增益（基线 vs 技能，同一把尺子）

基线是“一页一章把原文倒进 PPT”：不插图、不写图注、不写备注、不留版本。

| 指标 | 基线 | 技能 | 说明 |
| --- | --- | --- | --- |
| 图表引用完整率 | 0.0 | 1.0 | 图注含编号、标题、来源页；表格页额外标“数字取自原表” |
| 版本可回溯层数 | 0 | 2 | 骨架 v1 + 编辑 v2，每版三个哈希 |
| 编辑影响面 | 不可测 | 0.5 | 3 条编辑合计改动 3/6 页；基线无编辑能力 |
| 导出四查通过率 | 1.0 | 1.0 | 两边都能导出且不出界，这项不构成增益，如实记录 |

## 五、创新增益

1. 场景是配额不是皮肤：槽位序列 + 页数上限 + 要点上限，换场景只换一个字符串。
2. 编辑受约束：压缩不丢数字、扩写不造数字、插图四件套不齐不插，越界给拒绝码。
3. 版本是结构哈希：母版哈希防改坏、快照哈希判内容、字节哈希防外部改动；diff 比快照不比字节。

## 六、可靠与体验

- 失败有码：PDF_ENCRYPTED、PDF_NO_TEXT、INDEX_FAILED、MASTER_MODIFIED、NO_RENDERER、NUMBER_LOST、ASSET_MISSING 等，写进 result.json 的 failures/limits。
- 无渲染器不伪造通过：export_verify 记未执行，status 降为 partial。
- 契约守卫独立成脚本，退出码 1 即不合法，可接 CI。

## 七、已知边界

见 LIMITS.md：扫描件、双栏顺序、合并单元格表格、上下标单位、样式级变更不入 diff。

## 八、复现

```
python selftest/make_fixtures.py --out selftest/_fixtures
python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest
python scripts/run_pipeline.py --case selftest/_fixtures/cases/case_exp_12p.json --work selftest/_run/exp
python scripts/baseline_compare.py --case selftest/_fixtures/cases/case_exp_12p.json --work selftest/_run/exp --baseline selftest/_run/exp_baseline
python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run --exclude examples/_run
```