# 编辑指令规范

ops.json 是数组，按顺序执行；每条只动一页、只动目标形状。执行完一批记一个版本。

## 字段

```json
[
  {"op": "retitle", "page": 2, "text": "新的标题"},
  {"op": "compress", "page": 3, "max_chars": 34, "max_bullets": 3},
  {"op": "expand", "page": 3, "add_bullets": ["补充一句，数字必须在锚点原文里"]},
  {"op": "set_notes", "page": 1, "transition": "过渡句", "emphasis": "强调点", "backup": "被追问时的备答"},
  {"op": "move_page", "from": 5, "to": 2},
  {"op": "reorder", "order": [1, 3, 2, 4]},
  {"op": "delete_page", "page": 4},
  {"op": "insert_chart", "page": 4, "anchor": "fig:2", "unit": "%"},
  {"op": "change_language", "page": 2, "lang": "en"}
]
```

## 各操作的行为

- retitle：只改标题形状的文字，不改要点；新标题不校验数字（标题通常不含数据）。
- compress：先截到 max_chars，优先在逗号/分号/顿号处断开；截完做数字复核，丢数字就整条拒绝并报 NUMBER_LOST。
- expand：新增句子同样过数字复核，锚点原文里没有的数字一律拒绝（NUMBER_NOT_IN_SOURCE）；单页要点上限 5 条。
- set_notes：写三段式备注（过渡、强调、备答），同时检查备注是否在抄正文，抄了就记 notes_duplicate_body。
- move_page / reorder：只调页序，page_plan 的 index 同步重排。
- delete_page：删页后剩余页 index 重排，锚点跟着走。
- insert_chart：交给 insert_chart.py，四件套不齐不插。
- change_language：只切标题前缀，不翻正文，避免术语漂移。

## 拒绝码

| 码 | 含义 | 处理 |
| --- | --- | --- |
| PAGE_NOT_FOUND | 页号不在 plan 里 | 检查 index 是否被前面的删除/重排改过 |
| BODY_SHAPE_MISSING | 这页找不到正文形状 | `compress`/`expand` 自动补 `T_body_fallback` 文本框继续执行；无要点才 `skipped` 并写原因 |
| NUMBER_LOST | 压缩后丢了原文数字 | 放宽 max_chars 或改用手写要点 |
| NUMBER_NOT_IN_SOURCE | 新增句子带原文没有的数字 | 删掉该数字或换原文句子 |
| TOO_MANY_BULLETS | 超过 5 条 | 拆页 |
| ASSET_MISSING | 图件没裁出来 | 回 material_index 检查裁剪 |
| NUMBER_CONFLICT | 该图编号在本稿里已用过 | 换图或改编号 |
| CITATION_MISSING | 引用里没有来源页 | 补“见第 N 页” |

## 边界

编辑只改文字、几何、图片与备注，不动母版与版式；每次记录版本时校验母版哈希，变了就判 MASTER_MODIFIED。

正文形状在有图页会被收窄到 48% 宽，插图前先收窄再放图，避免文字压在图上。