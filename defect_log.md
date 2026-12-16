# defect_log（题 B：academic-deck-editor）

每条都是实际跑出来、定位到代码、改完复测的。复测命令写在末尾。

| 编号 | 现象 | 根因 | 修法 | 复测 |
| --- | --- | --- | --- | --- |
| D2-01 | 第 2 页标题变成整段要点，28pt 巨大字压在正文上 | `body_shape()` 找不到具名正文形状时回退到“任意有文字的占位符”，第一个就是标题 | 先按名字找，再按 BODY/OBJECT/SUBTITLE 类型找，永不回退到标题占位符 | exp 用例第 2 页标题恢复为“1 引言” |
| D2-02 | 六页全部报 TEXT_OVERFLOW，ratio 1.083 | 标题框高度按 `行数×字号×1.30+12` 算，而量测端要扣 7.2pt×2 的内边距 | 标题高度改为 `+26`，与量测口径对齐 | 溢出率 0.0 |
| D2-03 | 表格页表头多出一列“纯 TiO”，数据整体错位 | 列数取“首个数字行的下标”，把行首标签算进了表头 | 改为在 2..8 列里枚举，用“表头无数字 + 行首多为标签 + 数据格多数字”打分，平手取更少列 | 表 1 恢复 4 列 4 行 |
| D2-04 | 表格页 figure_ok=false，被判 degraded | 图件校验只认 PICTURE，表格页没有图片 | 快照新增 table 结构（行列与单元格文字），表格页允许用真表格满足 | degraded 0 页 |
| D2-05 | 同一批编辑里先改的备注与压缩消失 | 批量中调用 insert_chart 会重新打开 pptx，把内存里未落盘的改动覆盖掉 | 调 insert 之前先 `prs.save()`，再重载 | v2 快照含备注、压缩与插图 |
| D2-06 | v3 与 v2 的 pptx 哈希完全相同，diff 为空 | insert_chart 自己记一版，批次末尾又记一版 | insert 增加 `record=False`，由 edit_page 在批次末尾统一记一版 | 版本数 2，diff v1→v2 改 3 页 |
| D2-07 | 导出核对报 31 个“字体被替换” | 拿整份 theme1.xml 的字体表当“预期字体”，含阿拉伯文、日文等从未使用的字体 | 只取幻灯片里显式引用的字体；没有显式引用时取主题 major/minor 的 latin 与 ea；比较前去掉子集前缀与 MT/Bold 后缀 | font_substitution 空 |
| D2-08 | 流水线末尾崩溃 FileNotFoundError | export_verify 在无渲染器分支直接 return，不写报告文件 | 该分支也写 export_verify.json；流水线读不到时给默认值 | 全流程 rc=0 |
| D2-09 | 方法页正文被插图压住，“制”“比表”被裁掉 | 插图时按 46% 宽起图，正文仍占满整行 | 插图前把正文形状收窄到 48% 宽并左对齐，起图位置改为正文右边界 +22pt | 文字与图不重叠，溢出 0 |
| D2-10 | 图注写成“图 11, 数据来源：论文第 1 页，见图第1页” | 编号与标题各自拼接时把图号带了两次，引用串又重复了页码 | 图注统一为“图 N 标题（源：第 X 页）”，标题去掉自带图号 | 图注单行可读 |
| D2-11 | 增益指标“图表引用完整率”技能侧也是 0 | 骨架图注只有原始 caption，没有来源页 | add_caption 统一生成“编号 + 标题 + 来源页”，表格页补“数字取自原表” | 0.0 → 1.0 |
| D2-12 | diff 里 added 页被重复计入，条件恒真 | `... if d["change"] != "added" or True` | 改为直接取 details 的页号 | pages_changed 与 details 一致 |
| D2-13 | retitle 一律报 TITLE_SHAPE_MISSING | 标题占位符类型写成魔数 13/3，而 python-pptx 里 TITLE=1、CENTER_TITLE=3、13 是别的类型 | 改用 PP_PLACEHOLDER.TITLE / CENTER_TITLE 常量 | 示例用例 3 条编辑全部生效，0 拒绝 |
| D2-14 | 加密材料失败时契约守卫报 artifacts 不存在 | 失败结果仍要求 artifacts 路径存在 | status=failed 时跳过缺失的 artifacts 校验 | 加密用例 status=failed 且 guard 通过 |
| D2-15 | 单页编辑改动了 3 页，"版本可回溯"失去语义 | 一次 retitle 的 diff 命中 3 页，非目标页也被重排 | 每页记 `page_sha256`；`page_diff` 加 slide XML 字节哈希与 `isolation()`；判据改为非目标页零改动 | `--isolation 3` → `{"structure_changed_pages":[3],"bytes_changed_pages":[3],"ok":true}` |
| D2-16 | 批量三条指令合成一版，无法逐条回溯 | history 只有一版，`ops` 未落盘 | `edit_page --per-op` 每条单独记版；`deck_state.record` 记 ops 与 target_pages | versions [2,3,4]，逐版 isolation 全 ok |
| D2-17 | "可回溯"只写在文档里，没有校验器 | 无法证明改动页与指令一致 | 新增 `trace_check.py`：改动页 == target_pages，元素与指令类型相符 | `{"versions":4,"checked":3,"ok":true}` |
| D2-18 | 基线图表引用完整率 0.0 被质疑口径偏己 | 原基线无图表页，分母为 0 | 加"有图无图注"基线变体，`judge_pptx()` 对三份产物共用 | 有图基线 2 个图表页，0/2 通过；技能 2/2 |
| D2-19 | 一键导入路径不执行 `case["edits"]`，result 写 `partial` + `STARTING_DECK_IMPORT_ONLY` | `run_import()` 只调 starting_deck/export/fit/make_result，从未读 edits | 导入后落 `edits.json` 并调 `edit_page.py`，写 `edit_apply`；无 edits 才加 import-only | 4 页导入 deck + 3 edits：applied=3、version=2、limits=[]、status=ok |
| D2-20 | `compress` 目标页无正文占位符只报 `BODY_SHAPE_MISSING`，第 3 条 op 不生效 | `body_shape()` 返回 None 后直接 rejected/continue | 在标题下方补 `T_body_fallback` 文本框继续执行，edit_log 记 `fallback=TEXTBOX_INSERTED`；无要点才 skipped | 3 条 op 全生效；失败分支 BODY_PLACEHOLDER_EMPTY 改为补文本框，3/3 pass |
| D2-21 | 渲染目录没有真实 PDF/PNG 预览，门禁命中 | 上轮走 fake stub，`renderer_is_stub=true` | 关闭 stub，LibreOffice 真机导出 PDF；从首帧渲染 preview.png，result 写 `preview_path/preview_ok` | `selected=libreoffice`、`renderer_is_stub=false`、`preview_ok=true` |
| D2-22 | `typography` 只有部分字段，四项字号留在 import_report | `make_result` 只读 deck_font_stats | 保留四项并写进 result；导入结果 `text_min=28.0`、`deck_min=9.0`、`floor=13`、0 页触地板 | one-click result typography 四项齐全 |

复测：

```
python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest
python scripts/run_pipeline.py --case selftest/_fixtures/cases/case_exp_12p.json --work selftest/_run/exp
python scripts/baseline_compare.py --case selftest/_fixtures/cases/case_exp_12p.json --work selftest/_run/exp --baseline selftest/_run/exp_baseline
```

最后一轮结果：自测 10/10 通过（含 starting_deck + 3 edits 一键路径）、确定性一致；主用例 status=ok、6 页、2 版、导出四查全过；基线对照：原文堆叠 0.0、有图无图注基线 0/2、技能 2/2，版本层数 0→2。

## 第二轮

| 编号 | 级别 | 现象 | 触发 | 修复 | 复测 |
| --- | --- | --- | --- | --- | --- |
| D2-19 | P1 | 隔离判据只比结构哈希，无法证明"字节也没动" | 一次改 3 页被判隔离通过 | `page_diff.py` 加 `slide_bytes()`，isolation 同时要求目标页两类哈希都变、非目标页两类都不变 | v4→v5 其余 5 页结构与字节全同，ok=true |
| D2-20 | P1 | 回溯只写在文档，没有校验器 | 评审要求可执行证据 | 新增 `trace_check.py`：真实改动页 == `target_pages`，元素类型与指令相符 | 5 版 checked=4，ok=true，failures=[] |
| D2-21 | P2 | 基线 0.0 看起来像判己宽 | 原文堆叠无图表 | 增 `figures_no_caption` 变体，同一 `judge_pptx()` 逐页判定 | 基线 0/2（缺来源页），技能 2/2 |
| D2-22 | P2 | 多条指令一版记录时，改动页与单条目标页混淆 | v2 三条指令 | `--per-op` 每条单独记一版，history 带 ops 与 target_pages | v2 [1,2,3]、v3 [3]、v4 [2]、v5 [1] |
| D2-23 | P2 | SKILL.md 没写隔离与回溯的判据，冷启动读者只能猜 | 冷启动审读 | 补 `--isolation N` 与 `trace_check.py` 的通过条件 | 4,330 B，四样材料可独立读懂 |

复测：`{"passed": 8, "failed": 0, "determinism": true}`。

## 第三轮（v0.7.1 主控复核）

| 编号 | 级别 | 现象 | 触发 | 修复 | 复测 |
| --- | --- | --- | --- | --- | --- |
| D2-24 | P1 | 干净解压直接运行 `python selftest/run_selftest.py --fixtures selftest/_fixtures` 报 `FileNotFoundError` | 包内不含 `selftest/_fixtures`，报告只写单条 `run_selftest.py` | `run_selftest.py` 新增 `ensure_fixtures()`：检测关键夹具，缺失时自动调用 `selftest/make_fixtures.py --out <fixtures>` 生成；生成器缺失/非零/不完整分别返回 `FIXTURES_MISSING`、`FIXTURES_GENERATE_FAILED`、`FIXTURES_INCOMPLETE` 的 JSON 并退出 1；报告增加 `fixtures.generated`；`SKILL.md` 与示例文档统一两步命令并注明自动生成 | 干净解压目录（无 `_fixtures`）直接单步命令：首次 `fixtures.generated=true`、输出 `{"passed": 13, "failed": 0, "determinism": true}`；第二次仍 13/13；`failure_branches.py` `{"cases": 3, "pass": true}`；删掉 `make_fixtures.py` 后输出 `FIXTURES_MISSING` JSON、rc=1、无 traceback |

## 第四轮（v0.7.2 复评修正）

| 编号 | 级别 | 现象 | 触发 | 修复 | 复测 |
| --- | --- | --- | --- | --- | --- |
| D2-25 | P2 | `SUBMISSION.md` 缺“好任务/好作品/好效果”三块标题 | 复评按三块检索 sections=False | 在 `SUBMISSION.md` 增设“好任务 / 好作品 / 好效果”三节，原有“一、这是什么”至“八、复现”全部保留 | 三词均出现且独立成节；主用例 12p 3/3、1p no-op、自测 13/13、失败分支 3/3 |
| D2-26 | P2 | 根目录缺规范名 `gain_report.json`，示例汇总在 `examples/` 下 | 包体积分规则要求根 `gain_report.json` | 迁移为根 `gain_report.json`（文件数保持 47），补 `efficiency`：2 条命令/case、0 重试，主路径均值 7.876 s、基线 4.677 s、合计 12.553 s（n=3 实测）；同步文档路径 | `gain_report.json` 可解析、`n=3`、`efficiency.per_case` 为 2026-12-16 本机墙钟实测 |
| D2-27 | P2 | `examples/case_exp.json` 未显式写 `output_contract` | 复评检查 JSON 缺契约字段 | 补 `output_contract`，与 `scripts/contract_guard.py` 和 `common.DEFAULT_CONTRACT` 一致 | 干净副本主路径 `python scripts/run_pipeline.py --case examples/case_exp.json --work <包外目录>` → `status=ok`、12 页、3/3/0、`export_ok=true`、`guard=true`；`contract_guard.py` rc=0 |