---
name: academic-deck-editor
description: 对已有学术 PPT 逐页局部编辑、接外部 deck 改版式、版本回溯与导出一致性核对；用于组会/开题/中期/答辩/评审稿的反复改稿。
---

# academic-deck-editor

包体：v0.7.10，49 个文本文件（合规以 `compliance_check.py` 实测为准）。`gain_report.json` 标 non-agent，不冒充双 Agent 增益；独立复核 `selftest/independent_assertions.py`。

## 适用与输入

同一份论文按不同受众改稿，或只改两页时用。判据：每次改动落到具体页与元素，并能回退到任意一版。不适用从零写论文、无文字层扫描件、纯视觉设计。

`case.json` 必填 `case_id`、`material`（PDF，兼容 `paper`/`material_pdf`）、`template`、`deck`（`audience` group_meeting/opening/midterm/defense/review、`max_pages`、`lang` zh|en）。可选 `deck.time_minutes`、`deck.target_pages`、`template_pages`、`starting_deck`、`paper_password`、`edits`（默认补备注/压缩第二页/方法页插图）、`page_gold`。页数优先级 `target_pages > template_pages > time_suggested_pages > max_pages`。

## 步骤

1. 有 `starting_deck` 导入：`python scripts/starting_deck.py --case case.json --work work`。保留原文与页序，算逐页签名、诊断版式，只改几何字号；写 `import_report.json`/`history.json`。`--only-page N` 仅改目标页，其余页 structure/XML 不变；`--finalize` 复核签名。一键导入时 `edits` 非空默认执行内容编辑，`apply_edits=false` 可关闭，空或缺失视为零条编辑并记 `STARTING_DECK_IMPORT_ONLY`。单条被拒/no-op 只记 `rejected`/`EDIT_OPS_REJECTED`，不冒充 applied。
2. 无 `starting_deck` 建索引骨架：`python scripts/material_index.py --case case.json --work work` 出 `paper_index.json` 与 `assets/`；再 `deck_skeleton.py --case case.json --work work --profile group_meeting`。表格只还原简单网格；合并/缺格、多层表头、跨页续表写 `kind=table_unsupported` 与 `TABLE_UNSUPPORTED`，证据页跳过不造伪表。上下标抽取为纯文本时记 `index.scripts` 与 limits `SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT`。
3. 逐条改：`python scripts/edit_page.py --work work --ops ops.json`。支持 retitle/compress/expand/set_notes/move_page/reorder/delete_page/insert_chart/change_language；丢数字拒绝；`notes_char_limit` 约束备注；无正文占位符补 `T_body_fallback` 并记 `fallback=TEXTBOX_INSERTED`。改写保留完全一致段落的原 run 样式；含上下标 run 的段落被改写时记 limits `SUPERSCRIPT_SUBSCRIPT_FLATTENED`。
   自然语言入口：`edit_page.py --work work --instruction "把第 2 页标题改成“机制：氧空位…”"`；`nl_parse.py` 映射 9 种 op，低于 0.7 返回 `LOW_CONFIDENCE`，缺页/越界/缺参返回 `PAGE_REQUIRED/PAGE_OUT_OF_RANGE/PARAM_REQUIRED`；低置信度不执行不改版本。`--per-op` 每条指令单独记一版。
4. 插图表：`python scripts/insert_chart.py --work work --page 3 --anchor fig:1 --unit "%"`。编号/单位/引用/图注四件套缺一不插，写 `chart_check.json` 与 `edit_log`；无显式单位拒 `UNIT_MISSING`。
5. 差异回溯：`page_diff.py --work work --from 1 --to 2`；`--revert 1` 回退并写新版本；`--isolation N` 目标页结构/XML 变、其余页不变。快照含 `style`（字体、字号、粗斜体、颜色、边框、对齐、间距、上下标 baseline）与 `style_fingerprint`，`diff` 输出 `style` 明细；单页样式改动 diff 非空且非目标页哈希/`slideN.xml` 字节不变。`trace_check.py` 核对 instruction/page/element 与形状隔离，额外变更记 `UNEXPECTED_SHAPE_CHANGE`；`page_gold_check.py` 按 `page_gold` 校验页数、逐页约束及未改页哈希。
6. 导出核对：`python scripts/export_verify.py --work work`。渲染链 `office-renderer` → `soffice` → PowerPoint COM；`environment` 记完整尝试链。核对页数、字体、图片对象、文字出界，PDF 记 `pdf_sha256` 并渲染 `preview.png`。`renderer_is_stub=true` 只算桩：`ok=false`、`verification_level=stub_unverified`、`real_renderer=false`，不能当真实渲染证据。
7. 收口：`make_result.py --case case.json --work work`，再 `contract_guard.py --case case.json --result work/result.json` 返回 0 才交付。一步到位 `python scripts/run_pipeline.py --case case.json --work work`。

## 状态、输出与失败

- 主状态：有效 `deck.pptx` 且无阻断项=`ok`；出现 `layout.pass=false`、生成覆盖失败、`TABLE_UNSUPPORTED`、`edit_trace.ok=false`、`NUMBER_UNTRACEABLE`、真实渲染未验证/stub 渲染器等任一阻断项=`partial`；无有效稿或解析硬失败=`failed`。被拒编辑/页数偏差只记录不强制 partial。
- 13 项必填字段（`case_id/status/pptx_path/pdf_path/page_count/planned_page_count/pdf_page_count/page_count_source/pages/artifacts/failures/uncertainties/limits`）不得为 null。失败出口写 `pptx_path/pdf_path="not_generated"`、`page_count=planned_page_count=pdf_page_count=0`、`page_count_source="none"`、`pages=[]`、`limits` 含 `PIPELINE_ABORTED` 与 `no_deck_generated:<CODE>`；无真实渲染器/stub 时 `pdf_path="not_generated"`、`pdf_page_count=0`、limits 记 `NO_RENDERER`/`NO_REAL_RENDERER`/`RENDERER_STUB_UNVERIFIED`。
- `artifacts` 只列真实存在的文件，不存在的键删除并在 limits 记 `ARTIFACT_MISSING:<name>`；不得生成空 deck 过关。
- PDF：无密码加密 `failed/PDF_ENCRYPTED`；有正确 `paper_password` 正常；文本层空/不足 20 字 `failed/PDF_NO_TEXT`（不 OCR，不造封面）。
- 无中文字体：原文留 `notes`/`source_text`，幻灯片英文同论点并断言 `notes_cjk==source_cjk`；模板字体缺失记录 `available=false`/`fallback_reason`，度量用已装字体。
- 输出：`work/` 下 `deck.pptx`、`deck.pdf`、`result.json`、`page_plan.json`、`paper_index.json`、`history.json`、`snapshots/`、`diff_v*.json`、`export_verify.json`、`fit_report.json`、`import_report.json`，可选 `trace_report.json`、`page_gold_report.json`、`chart_check.json`。`result.json` 含 `status/version/page_count/planned_page_count/pdf_page_count/page_count_source/pages/versions/failures/limits/environment/import/time/typography/edit_apply/edit_trace/page_diffs/history_audit`；顶层 `page_count`=最终成稿页数（优先 PPTX，仅 PDF 取 PDF，无输出 0），`planned_page_count` 单列计划，`pdf_page_count` 单列 PDF 页数（未生成 0）。

## 自查

`python selftest/run_selftest.py --fixtures selftest/_fixtures --out selftest/_run/selftest`（夹具缺失自动生成；失败返回非零）。覆盖 5 类场景主用例、页数上限、加密/无文字 PDF 哨兵、1p/12p 导入与越界拒绝、回退与哈希链、页数偏差 guard、隔离与 trace、NL 9 指令、图表四件套、页金标准、手工基线对照、确定性、扩展边界（PDF_NO_TEXT、stub 降级、样式 diff 指纹、上下标、TABLE_UNSUPPORTED）与 8 类失败分支（含 MASTER_MODIFIED、非目标 shape 改动、HISTORY_PARENT_MISMATCH、POPPLER_MISSING、LIBREOFFICE_MISSING）；独立复核 `python selftest/independent_assertions.py --fixtures selftest/_fixtures --out selftest/_run/indep`（10 项）。`python scripts/compliance_check.py --root .` 查文件数/单文件/总量/SKILL 体积/符号链接/凭证/二进制（`_fixtures`、`_run` 自动排除）。