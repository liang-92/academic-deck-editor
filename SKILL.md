---
name: academic-deck-editor
description: 对已有学术 PPT 逐页局部编辑、接外部 deck 改版式、版本回溯与导出一致性核对；用于组会/开题/中期/答辩/评审稿的反复改稿。
---

# academic-deck-editor

包体：v0.7.7，48 个文本文件（以包根 `compliance_check.py` 实测为准）；根目录 `gain_report.json` 为手工编辑基线 vs 技能编辑实测汇总。

## 什么时候用

同一份论文要按不同受众改稿，或评审只要求改两页时用。判据：每次改动能落到具体页与元素，并能回退到任意一版。不适用：从零写论文、无文字层扫描件、纯视觉设计。

## 输入

`case.json` 必填 `case_id`、`material`（论文 PDF，兼容 `paper`/`material_pdf`）、`template`、`deck`（`audience` group_meeting/opening/midterm/defense/review、`max_pages`、`lang` zh|en）。

可选：`deck.time_minutes`（默认每分钟 1 页，只影响页数建议与 notes 上限）、`deck.target_pages`（最高优先）、`template_pages`（次之）、`starting_deck`（外部起始 pptx）、`paper_password`、`edits`（默认补备注、压缩第二页、方法页插图）、`page_gold`（页级金标准）。页数优先级 `target_pages > template_pages > time_suggested_pages > max_pages`。

## 步骤

1. 有 `starting_deck` 时先导入：`python scripts/starting_deck.py --case case.json --work work`

   读页序与文本，算逐页签名，诊断页边、标题宽度、字号、页脚、文本框；只改几何字号，不碰文字备注。写 `import_report.json` 与 `history.json`（每版 `snapshot`/`pptx_backup`/`ops`/`target_pages`）。`--only-page N` 只改目标页，其余页 structure/XML 不变；`--finalize` 复核导出签名。一键导入时 `edits` 非空默认执行内容编辑并记录 `edit_apply`/`edit_log`/`page_diff`，显式 `apply_edits=true` 兼容、`false` 可关闭；`edits` 为空或缺失视为零条编辑，只改版式与页序并加 `STARTING_DECK_IMPORT_ONLY`，不判失败或降级；单条被拒、no-op 只写 `rejected`/`EDIT_OPS_REJECTED`，主状态仍 ok。

2. 无 `starting_deck` 时建索引与骨架：`python scripts/material_index.py --case case.json --work work`

   出 `paper_index.json` 与 `assets/`。再 `deck_skeleton.py --case case.json --work work --profile group_meeting`；页数按上述优先级，`deck.time` 写 `suggested_pages/notes_char_limit/time_budget_applied/priority`。

3. 逐条改：`python scripts/edit_page.py --work work --ops ops.json`

   9 种 op：retitle/compress/expand/set_notes/move_page/reorder/delete_page/insert_chart/change_language；丢数字拒绝；`set_notes` 受 `notes_char_limit` 约束。`compress`/`expand` 遇到目标页无正文占位符或占位符为空时，在标题下方补 `T_body_fallback` 文本框继续执行，并在 `edit_log` 记 `fallback=TEXTBOX_INSERTED`；没有可压缩要点才明确 `skipped` 并写原因。

   自然语言入口：`edit_page.py --work work --instruction "把第 2 页标题改成“机制：氧空位…”"`。`nl_parse.py` 映射到 9 种 op；<0.7 返回 `LOW_CONFIDENCE`，缺页号/越界/缺锚点返回 `PAGE_REQUIRED/PAGE_OUT_OF_RANGE/PARAM_REQUIRED`；低置信度不执行、不改版本。`--per-op` 每条指令单独记一版，ops 带 `instruction/page/element`。

4. 插图表：`python scripts/insert_chart.py --work work --page 3 --anchor fig:1 --unit "%"`

   图表编号/单位/引用/图注四件套缺一不插，写入 `chart_check.json` 与 `edit_log`；`unit_present` 只认显式单位、锚点标题或图注单位，无单位拒 `UNIT_MISSING`；资产缺失报 4，不给替代曲线。

5. 差异与回溯：`page_diff.py --work work --from 1 --to 2`；`--revert 1` 回退到任意历史快照并写入新版本；`--isolation N` 目标页结构/XML 变、其余页不变，逐页 diff 落 `diff_v*_v*.json`；`trace_check.py` 逐条核对 instruction/page/element 与目标页形状隔离（只允许该 op 对应的 Title/Content/Picture/caption/body 形状变化，额外变更记 `UNEXPECTED_SHAPE_CHANGE`）；`page_gold_check.py --case case.json --work work` 按 `page_gold` 校验页数、逐页标题/要点/备注约束及未改页哈希。

6. 导出核对：`python scripts/export_verify.py --work work`

   三级渲染链：平台 `office-renderer` → 本机 `soffice` → PowerPoint COM。`environment` 写 `renderer_chain/platform_office_renderer/local_soffice/powerpoint_com/selected/attempts`。核对页数、字体（导出字体清单与缺失回退）、图片对象一致、文字出界（记录越界坐标与 `bounds_violations`）；PDF 记 `pdf_sha256`。PDF 成功后渲染 `preview.png`，`renderer_is_stub=true` 只算桩，不能当平台真机证据。

7. 收口：`make_result.py --case case.json --work work`；再 `contract_guard.py --case case.json --result work/result.json`。

一步到位：`python scripts/run_pipeline.py --case case.json --work work`（导入或建稿、导出、trace/page_gold 核对、收口、守卫；导入路径 `case["edits"]` 非空默认执行，空/缺失只导入）。

## 输出

`work/` 下 `deck.pptx`、`deck.pdf`、`result.json`、`page_plan.json`、`paper_index.json`、`history.json`、`snapshots/`、`diff_v*.json`、`export_verify.json`、`fit_report.json`、`import_report.json`，以及可选 `trace_report.json`、`page_gold_report.json`、`chart_check.json`。

`result.json`：`status/version/page_count/planned_page_count/pdf_page_count/page_count_source/pages[]/versions[]/failures/limits/environment/import/time/typography/preview_path/edit_apply`，另有 `history_audit/page_diffs/edit_trace/chart_audit/page_gold/export`。顶层 `page_count` 为最终成稿实际页数（PPTX 实际页数；仅 PDF 时取 PDF 页数；无输出为 0），`page_count_source ∈ {"pptx","pdf","none"}`；`planned_page_count` 单列计划页数，`pdf_page_count` 单列 PDF 实际页数（无则 `null`）；计划与最终不同记 `PAGE_COUNT_PLAN_VARIANCE`，最终与 PDF 不一致记 `PAGE_COUNT_MISMATCH`，均不改主状态。只要有效 `deck.pptx` 已写出，`rejected`、no-op、页数偏差只作记录，不强制 `partial`；缺表/关键数字未覆盖、`layout.pass=false` 等硬审计失败写入 failures 并使状态为 `partial`（`layout_audit` 与 guard 同源）；只有无有效 pptx/PDF 或解析硬失败才 `failed`。`guard` 不在必需字段中，契约校验通过后写入 `result.json` 再复跑 `contract_guard.py`（rc=0）。仅空/缺失或显式 `apply_edits=false` 时加 `STARTING_DECK_IMPORT_ONLY`。

## 失败与降级

- PDF：无密码加密 `failed/PDF_ENCRYPTED`；有正确 `paper_password` 正常；无文字层 `failed/PDF_NO_TEXT`。
- 渲染全缺：pptx 照常交付，`limits=NO_RENDERER`，`pdf_path=null`，不伪造 PDF；主状态仍 ok。
- 无中文字体：原文留 `notes`/`source_text`，幻灯片英文同论点，断言 `notes_cjk==source_cjk`。
- 模板字体缺失：保留模板声明字体不硬改，记录 `available=false` 与 `fallback_reason`，度量改用已装字体；占位符为空补 `T_body_fallback` 文本框，固定/目标形状缺失单条进 `rejected`，均不误伤正常编辑。

## 自查

`python selftest/make_fixtures.py --out selftest/_fixtures`
`python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest`

夹具缺失时 `run_selftest.py` 自动生成；生成失败时输出明确 JSON 错误码并返回非零。

16 项：五类场景主用例、页数上限、加密材料、1p 空 edits 导入与越界编辑不降级、显式/默认 `apply_edits` 兼容、空 edits 只导入、回退（快照匹配/版本链）、页数偏差 guard、隔离与 trace 形状级隔离、NL 指令、图表四件套（无单位拒/显式单位成/编号唯一/引用/图注）、页金标准正反例、手工编辑基线 vs 技能对照、确定性重跑。

`python scripts/compliance_check.py --root .`：查文件数/单文件/总量/SKILL 体积/符号链接/非法字符（`_fixtures`、`_run` 运行物自动排除）。