# 场景槽位规范

一套场景 = 槽位序列 + 页数上限 + 每页要点上限。槽位决定这一页讲什么，不决定怎么排版。

| profile | 槽位序列 | 页数上限 | 要点上限 | 典型场合 |
| --- | --- | --- | --- | --- |
| group_meeting | problem, method, evidence×2, conclusion | 8 | 4 | 课题组周会，10 分钟 |
| opening | problem, method, plan, expected | 10 | 4 | 开题，讲要做什么、怎么做 |
| midterm | problem, method, evidence×2, plan, conclusion | 12 | 4 | 中期，讲做到哪一步 |
| defense | problem, method, evidence×3, conclusion, limitation | 16 | 5 | 答辩，证据要够、局限要认 |
| review | problem, method, evidence×2, conclusion | 12 | 5 | 评审/函评汇报，重结论 |

页数取 `min(profile 上限, case.deck.max_pages)`，两者谁小听谁。

槽位找章节的顺序按关键词优先级匹配，命中越靠前的关键词优先级越高，同一章节不重复使用。找不到对应章节就跳过该槽位，不硬凑页。

evidence 槽位按材料里图表出现的页序取，示意图（含“示意/流程/路线/架构/框架/方案/装置图/流程图”字样）不进证据页，留着做方法页插图。

每页必须有一个 claim 和至少一个锚点；锚点是 paper_index.json 里的章节 id 或图注表注 id。没有锚点的页不允许出现。

## 页面角色

| role | 讲什么 | 允许的版面 |
| --- | --- | --- |
| cover | 题目、场合 | 大标题 + 一行场合说明 |
| problem | 为什么做 | 文字为主 |
| method | 怎么做 | 文字 + 可选示意图 |
| evidence | 结果是什么 | 左文右图/右表，图注带编号与来源页 |
| plan | 接下来做什么 | 文字 |
| expected | 预期什么 | 文字 |
| conclusion | 结论 | 文字 |
| limitation | 局限与展望 | 文字 |