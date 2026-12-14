---
name: academic-deck-editor
description: 对已有学术 PPT 逐页局部编辑、接外部 deck 改版式、版本回溯与导出一致性核对；用于组会/开题/中期/答辩/评审稿的反复改稿。
---

# academic-deck-editor

## 什么时候用

同一份论文要按不同受众改稿，或评审只要求改两页时用。判据：每次改动能落到具体页与元素，并能回退到任意一版。不适用：从零写论文、无文字层扫描件、纯视觉设计。

## 输入

`case.json` 必填 `case_id`、`material`（论文 PDF，兼容 `paper`/`material_pdf`）、`template`、`deck`（`audience` group_meeting/opening/midterm/defense/review、`max_pages`、`lang` zh|en）。

可选：`deck.time_minutes`（默认每分钟 1 页，只影响页数建议与 notes 上限）、`deck.target_pages`（最高优先）、`template_pages`（次之）、`starting_deck`（外部起始 pptx）、`paper_password`、`edits`（默认补备注、压缩第二页、方法页插图）。页数优先级 `target_pages > template_pages > time_suggested_pages > max_pages`。

## 步骤

1. 有 `starting_deck` 时先导入：`python scripts/starting_deck.py --case case.json --work work`

   读页序与文本，算逐页签名，诊断页边、标题宽度、字号、页脚、文本框；只改几何字号，不碰文字备注。写 `import_report.json`：签名 pass、`layout_changes`、逐页前后问题、`page_hashes`、母版前后。`--only-page N` 只改目标页，其余页 structure/XML 不变；`--finalize` 复核导出签名。

2. 无 `starting_deck` 时建索引与骨架：`python scripts/material_index.py --case case.json --work work`

   出 `paper_index.json` 与 `assets/`。再 `deck_skeleton.py --case case.json --work work --profile group_meeting`；页数按上述优先级，`deck.time` 写 `suggested_pages/notes_char_limit/time_budget_applied/priority`。

3. 逐条改：`python scripts/edit_page.py --work work --ops ops.json`

   9 种 op：retitle/compress/expand/set_notes/move_page/reorder/delete_page/insert_chart/change_language；丢数字拒绝；`set_notes` 受 `notes_char_limit` 约束。

   自然语言入口：`edit_page.py --work work --instruction "把第 2 页标题改成“机制：氧空位…”"`。`nl_parse.py` 映射到 9 种 op；<0.7 返回 `LOW_CONFIDENCE`，缺页号/越界/缺锚点返回 `PAGE_REQUIRED/PAGE_OUT_OF_RANGE/PARAM_REQUIRED`；低置信度不执行、不改版本。`--per-op` 每条指令单独记一版，ops 带 `instruction/page/element`。

4. 插图表：`python scripts/insert_chart.py --work work --page 3 --anchor fig:1 --unit "%"`

   图注四件套缺一不插，资产缺失报 4，不给替代曲线。

5. 差异与回溯：`page_diff.py --work work --from 1 --to 2`；`--revert 1` 回退；`--isolation N` 目标页结构/XML 变、其余页不变；`trace_check.py` 要求真实改动页等于该版 `target_pages`，每条 op 有 instruction/page/element，缺项记 `NO_INSTRUCTION/NO_PAGE/NO_ELEMENT`。

6. 导出核对：`python scripts/export_verify.py --work work`

   三级渲染链：平台 `office-renderer` → 本机 `soffice` → PowerPoint COM。`environment` 写 `renderer_chain/platform_office_renderer/local_soffice/powerpoint_com/selected/attempts`。核对页数、字体、图片/矢量图、文字出界；平台与 LibreOffice 用 `vector_tolerant` 图片校验。

7. 收口：`make_result.py --case case.json --work work`；再 `contract_guard.py --case case.json --result work/result.json`。

一步到位：`python scripts/run_pipeline.py --case case.json --work work`（导入或建稿、编辑、导出、收口、守卫）。

## 输出

`work/` 下 `deck.pptx`、`deck.pdf`、`result.json`、`page_plan.json`、`paper_index.json`、`history.json`、`snapshots/`、`diff_v*.json`、`export_verify.json`、`fit_report.json`、`import_report.json`。

`result.json`：`status/version/pages[]/versions[]/failures/limits/environment/import/time/typography`。导入模式加 `STARTING_DECK_IMPORT_ONLY`。

## 失败与降级

- PDF：无密码加密 `failed/PDF_ENCRYPTED`；有正确 `paper_password` 正常；无文字层 `failed/PDF_NO_TEXT`。
- 渲染全缺：`partial/NO_RENDERER`，pptx 交付，不伪造成功。
- 无中文字体：原文留 `notes`/`source_text`，幻灯片英文同论点，断言 `notes_cjk==source_cjk`。
- 模板缺占位符：自建文本框记 `deviations`；单条失败只进 `rejected`。

## 自查

`python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest`

9 项 `case_exp_12p`、`case_review_10p`、`case_theory_14p`、`edge_page_limit_4`、`revert_to_v1`、`edge_encrypted_pdf`、`determinism_rerun`、`isolation_and_trace`（5 子检查：`edit_applied`、`isolation_p1`、`isolation_p2`、`isolation_p3`、`trace_ok`）、`nl_instruction_parse`（9 op 全覆盖/低置信度拒绝/端到端回溯）。

`python scripts/compliance_check.py --root . --exclude selftest/_fixtures --exclude selftest/_run`：查文件数/单文件/总量/SKILL 体积/符号链接/非法字符。