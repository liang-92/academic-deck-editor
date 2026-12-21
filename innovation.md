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

## v0.7.10 更新

- retitle 字重保持：`scripts/edit_page.py` 的 `rewrite()` 克隆首个非空 run 的 `a:rPr` 并在重建 run 时恢复，保留原粗体、字体、字号与颜色；显式 `size` 参数仍可覆盖字号。
- 回归：`run_selftest.py` 新增 `retitle_title_weight_preserved`，`independent_assertions.py` 新增 `retitle_title_style`，独立比对 slide1/2/3 标题 run 的 bold/size/name；平台 `6ad-p2-explicit-edits` 页 2 标题字重与页 1/3 一致，`edit_trace.ok=true`、`shape_isolation_ok=true`。
- 证据与口径：`examples/result_evidence.json` 升级为 `evidence_v0.7.10` 并记录当前关键文件 SHA256；`gain_report.json` 保持 `mode="starting_deck_manual_edit_baseline"`、`arm="non-agent"`、`real_agent_arm=false`、`measured_gain=0.0`。

## v0.7.9 更新

- 补 5 类破损输入负例：母版 bytes 被改、非目标 shape 被改、历史 parent 错误、缺 Poppler、缺 LibreOffice；均返回结构化失败并拒绝落盘，前后目标 deck SHA256 一致、非目标 shape 字节不变。
- 独立复核入口位于包内 `selftest/independent_assertions.py`（不 import 生成器，10 项断言，含 8 类失败分支），当前版本证据与哈希见 `examples/result_evidence.json` 与运行目录 `independent_assertions.json`/`failure_branches.json`，不依赖包外旧证据。
- `gain_report.json` 保持 `arm="non-agent"`、`real_agent_arm=false`、`measured_gain=0.0`，不把手工基线写成 Agent 臂。
