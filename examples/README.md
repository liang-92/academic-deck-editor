# examples

## case_exp.json

一份 12 页的实验类论文，按组会场景出 6 页，外加三条编辑指令：

1. 把第 2 页标题改成“1 研究背景与问题”
2. 第 1 页补三段式备注
3. 第 3 页压缩到 42 字、最多 3 条

跑法（在包根目录）：

```
python scripts/run_pipeline.py --case examples/case_exp.json --work examples/_run --profile group_meeting
```

## 真实输出（本机实跑）

```
{"status": "ok", "pages": 6, "version": 2, "edited": 3, "rejected": 0, "export_ok": true, "guard": true}
```

页序：cover、problem、method、evidence、evidence、conclusion。

版本：v1 骨架、v2 编辑 3 条；两版 master_unchanged 均为 true，快照哈希与 pptx 哈希都不同（说明内容确实变了）。

导出核对：`{"checked": true, "font_substitution": [], "image_mismatch_pages": [], "overflow_pages": []}`，PDF 内字体 MicrosoftYaHei / MicrosoftYaHei-Bold，与模板声明一致。

## 被拒绝的样子

数字复核是硬约束。把第 3 页的 `max_chars` 调到 28，截断会吃掉“30 min”“80 ℃”，这一条会以 NUMBER_LOST 被整条拒绝，页面保持原样——压缩可以变短，但不能变得没依据。

## 产物

`examples/_run/` 下有 deck.pptx、deck.pdf、result.json、page_plan.json、paper_index.json、history.json、snapshots/、diff_v1_v2.json、export_verify.json、fit_report.json、ops.json。

该目录已在 compliance_check 里排除，不进包体统计。

合规复跑（在包根目录）：

```
python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run --exclude examples/_run
```