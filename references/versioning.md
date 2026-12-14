# 版本与回退规范

## 三个哈希

| 哈希 | 算什么 | 用来判断 |
| --- | --- | --- |
| master_sha256 | 母版、版式、主题三部分二进制的拼接哈希 | 有没有人偷偷改母版 |
| sha256 | 页级结构快照（文本、几何、图片哈希、备注）的规范化哈希 | 两版内容到底一不一样 |
| pptx_sha256 | pptx 文件本身的字节哈希 | 文件是否被外部工具动过 |

master 哈希在建历史时记一次 baseline，之后每版都跟它比；不一致就说明这版改坏母版，result.json 里写 MASTER_MODIFIED。

## 历史结构

history.json 里 versions 是数组，每项含 version、label、page_count、sha256、master_sha256、pptx_sha256、snapshot、pptx_backup、master_unchanged。

快照落在 snapshots/state_vN.json，pptx 备份落在 snapshots/deck_vN.pptx。回退就是把 deck_vN.pptx 拷回 deck.pptx 再记一个新版本，所以历史只增不减，回退本身也可回溯。

## diff 语义

page_diff 比的是快照，不是文件字节。逐页列出：added、removed、modified；modified 里再细分 text、geometry、image、notes 四类字段变化。

只看 pages_changed 就能知道这次改动影响了几页，用来判断“局部编辑是否收敛”。一次编辑动到的页越少，说明越接近定点修改。

## 回退

`python scripts/page_diff.py --work work --revert 2` 把工作副本退回 v2，并记一个新版本（label 写“回退到 v2”）。

回退后 deck_snapshot.json 的 sha256 必须与原版本的 sha256 完全一致，page_count 一致，master 哈希一致；这三条是自测里固定检查的。

## 约定

一版只记一次：一批编辑（不论几条指令）只产生一个版本，避免同一内容记两版、diff 全空。

插图属于编辑的一种，但由 insert_chart 执行；在批量编辑里调用时传 record=False，由 edit_page 在批次末尾统一记账。