# RUBRIC 五维覆盖矩阵（B：PPT 编辑）

权重是题目固定的五维权重，不是自评分。每一行只写包内可复核的证据和当前实际输出。

| 维度 | 权重 | 本题落点 | 包内证据 | 复核命令 | 当前输出 | 边界 |
| --- | --- | --- | --- | --- | --- | --- |
| 实际效果 | 40 | 6 页 deck，三条编辑（备注、压缩、插图）逐条有留痕，版式未被重排 | `examples/edit_log.md`、`examples/result_evidence.json` | `python scripts/edit_log.py --work selftest/_run/final_main6` | 3/3 条 `changed`，指令齐全；位移 1 个（第 3 页目标页正文框，为插图让位）；非目标页位移 0 | 第 3 页几何变化是编辑目标页的重排，不判为版式被改坏；判定口径写在 `examples/edit_log.md` 的“版面对比”一行 |
| 使用增益 | 25 | 同材料、同页数上限下，加载 Skill 与 naive 基线的差异 | `examples/gain_compare.json` | 对照文件由 `baseline_compare.py` 产出，指标口径见文件内 `method` | 图表引用完整率 0→1；版本可回溯层数 0→2；编辑影响面 0.5（仅 Skill 侧可测）；导出四查 1→1 | 基线没有编辑能力，编辑影响面不能做“基线值”；文件里留 `null` 并注明原因 |
| 创新增益 | 15 | 编辑日志、版面对比、三类失败分支 | `scripts/edit_log.py`、`selftest/failure_branches.py`、`examples/edit_log.md` | `python selftest/failure_branches.py --work selftest/_run/final_main6` | `TITLE_SHAPE_MISSING` 拒绝、`BODY_PLACEHOLDER_EMPTY` 补文本框、`FONT_NOT_INSTALLED` 降级，3/3 `pass` | 字体分支用主题 minorFont 改成不存在字体触发；降级到已安装 CJK 字体并记录 `fallback_reason` |
| 可靠体验 | 10 | 编辑越界、数字丢失、空占位符时拒绝写入并保留原页；PDF 页数与计划页数不一致时不得写 ok | `scripts/edit_page.py`、`scripts/make_result.py`、`examples/selftest_output.txt` | `python scripts/edit_page.py --work selftest/_run/final_main6 --ops ops.json`；`python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest` | 主用例 3 条 applied、0 rejected；失败分支 3/3 拒绝并保留原页；计划 6 页、PDF 7 页时 `status=partial`、`PAGE_COUNT_MISMATCH` | 目标形状缺失与正文为空是两条独立拒绝码，不合并成一条“编辑失败” |
| 生态贡献 | 10 | 可复用的编辑 API、失败码与样例 | `SKILL.md`、`USAGE.md`、`references/edit-ops.md`、`examples/` | 冷启动读 `SKILL.md` 后按 USAGE 执行 | 根目录平铺，`GITHUB_URL.txt` 两行，示例为相对路径 | 公开仓库只做了结构级参考；本轮未复制任何外部代码或文字 |