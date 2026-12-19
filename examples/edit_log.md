# 编辑留痕（12 页 starting_deck 主用例真实运行摘录）

## 12 页 starting_deck + 3 条 edits（默认执行；case 显式 apply_edits=true 为兼容写法）

| 版本 | 指令 | 页 | 形状 | 元素 | 改前 | 改后 | 状态 |
| --- | --- | --- | --- | --- | --- | --- | --- |
| v2 | 把第 2 页标题改成“研究背景与问题（组会版）” | 2 | T_title | 标题 | {"font_sizes": [28.0], "geometry": [52.8, 27.0, 854.4, 54.0], "text": ["材料与方法"]} | {"font_sizes": [28.0], "geometry": [52.8, 27.0, 854.4, 54.0], "text": ["研究背景与问题（组会版）"]} | changed |
| v2 | 第 1 页备注写：先交代这是一次 12 页组会汇报 | 1 | Notes Slide | 备注 | 第 1 页讲稿：只讲一条主张。 | 过渡：先交代这是一次 12 页组会汇报<br>强调：本页只保留一条主张<br>补充证据：细节留在材料索引 | changed |
| v2 | 把第 3 页压缩到 48 字、最多 3 条 | 3 | T_body | 正文 | {"font_sizes": [28.0], "geometry": [52.8, 99.0, 854.4, 387.0], "text": ["XRD 显示锐钛矿相为主，未出现金红石杂相。", "BET 比表面积由 48.6 提高到 112.4 m2/g。", "这一页用于验证压缩时保留数字并把长句截短，同时不改变模板字号、行距与版式，也不新增未经材料索引支持的数字。"]} | {"font_sizes": [28.0], "geometry": [52.8, 99.0, 854.4, 387.0], "text": ["XRD 显示锐钛矿相为主，未出现金红石杂相。", "BET 比表面积由 48.6 提高到 112.4 m2/g。", "这一页用于验证压缩时保留数字并把长句截短，同时不改变模板字号、行距与版式"]} | changed |

版面对比（v1→v2）：位移 0，非目标页位移 0，字号变化 0，行距变化 0，pass=true。

汇总：edits_requested=3，edits_applied=3，edits_rejected=0，version=2，limits=[]。

## 1 页 starting_deck：空 edits 导入只读；未写 apply_edits 的越界编辑默认执行并拒绝但不降级

示例夹具 1p（`edits` 为空）不创建编辑版本：version=1，edits_requested=0，edits_applied=0，edits_rejected=0，limits=STARTING_DECK_IMPORT_ONLY，status=ok。

自测中不写 `apply_edits`、edits 为 retitle 第 2 页（越界）：默认进入编辑并拒绝，applied=0，rejected=1，reason=PAGE_NOT_FOUND，edit_apply.no_op=true，version=1，failures/limits 记 EDIT_OPS_REJECTED，status=ok。