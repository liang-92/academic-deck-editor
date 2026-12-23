---
name: academic-deck-editor
description: 对已有学术 PPT 逐页局部编辑、接外部 deck 改版式、版本回溯与导出一致性核对，适用于组会/答辩改稿。
---

# academic-deck-editor

包体：v0.7.15，49 个文件（合规见 `compliance_check.py`）。

## 适用与输入

同一论文按受众改稿或只改两页；每次改动落到具体页与元素并可回退。

`case.json` 必填 `case_id`、`deck`（`audience`/`max_pages`/`lang` zh|en|bilingual）；论文键兼容 `material/paper/material_pdf/paper_path/paper_pdf/pdf/source_pdf/input_pdf`，模板键 `template/template_path/template_pptx/deck_template`，起始 deck `starting_deck/starting_pptx/source_deck`；相对路径按 case 目录与 `input/` 解析，缺省递归找唯一 PDF/非源模板，多解优先名含 paper/material/input，仍多解记 `PDF_INPUT_AMBIGUOUS`。可选键见 USAGE；页数优先级 `target_pages > template_pages > time_suggested_pages > max_pages`。默认探测 `/input/case.json`、`/input/input/case.json`，`--work=/app/work`，`--output` 默认 `/app/output`；无 case 写 `CASE_NOT_FOUND` 退出 2。

## 步骤

1. 有 `starting_deck`（含别名，优先于论文，不需 paper PDF）：`scripts/starting_deck.py --case case.json --work work`，保留原文/页序/签名，只改几何字号，写 `import_report.json`/`history.json`；`--only-page N` 仅改目标页，其余页 XML 不变；`--finalize` 复核签名。`edits` 非空默认执行（`apply_edits=false` 可关），空记 `STARTING_DECK_IMPORT_ONLY`，被拒/no-op 只记 `rejected`/`EDIT_OPS_REJECTED`。
2. 无 `starting_deck`：`scripts/material_index.py --case case.json --work work` 出 `paper_index.json`/`assets/`，再 `deck_skeleton.py --work work --profile group_meeting`。PDF 后端链：`pymupdf/fitz → resources.yaml` 的 `pdf-text-tool`/`pdf-render-tool` `→ pdftotext -layout/pdfinfo/pdftoppm/pdfimages → pypdf`（仅文本）；全不可用/无文本层/加密才 failed。仅缺渲染器仍产索引：图 `kind="unavailable"`、`asset_status="unavailable_no_renderer"`、留题注页码、limits `FIGURES_UNAVAILABLE_NO_RENDERER`。简单网格还原原生表；复杂表：有渲染或嵌入图像时裁表区/整页/整栏为 `assets/table_<n>.png`，记 `kind="table"`、`table_mode="image_crop"`、`asset/asset_sha256/bbox/source_page/caption/crop_scope`、limits `TABLE_CROP_AS_IMAGE`，证据页配题注/来源页；无渲染写 `table_mode="text_unavailable"`、limits `TABLE_TEXT_UNAVAILABLE`（不阻断）；原生表契约未满足记 `NATIVE_TABLE_REQUIRED_UNMET`。上下标压平记 `SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT`。
3. 逐条改：`scripts/edit_page.py --work work --ops ops.json`，支持 retitle/compress/expand/set_notes/move_page/swap_pages/reorder/delete_page/insert_chart/change_language/set_audience；丢数字拒绝；`notes_char_limit` 约束备注；无正文占位符补 `T_body_fallback`；保留 run 样式，上下标改写记 `SUPERSCRIPT_SUBSCRIPT_FLATTENED`。`change_language`：执行方先忠实翻译写入 work 的 `translations.json`或 ops 的 `translations`/`translation_map`/`target_title`/`target_bullets`/`target_notes`，保留数字/单位/术语/引用；脚本只应用校验，内置 `EN_TITLE_MAP` 仅兜底；原数字丢失记 `NUMBER_LOST` 拒该条；lang 别名 `en/english/英文`、`zh/中文`、`bilingual`，zh 恢复源文，bilingual 在备注/副标题写目标语言；CJK 残余仅目标 en 且未提供翻译时提示，不硬拒。
4. 自然语言：`case.json` 的 `edits`/`ops`/`instructions` 可为字符串或对象数组；字符串或含 `instruction`/`command`/`text` 无 `op` 的对象先走 `nl_parse.py`，中英文支持 retitle/compress/expand/set_notes/move_page/swap_pages/delete_page/translate/set_audience 及同义句式；`move_page` 支持中英文分组；低置信记 `SKIPPED_LOW_CONFIDENCE` + `alternatives`，不崩不影响其他编辑；`set_audience` 改写目标页非数字正文/备注（无给定 bullets 时加受众导向前缀），页缺省时确定性选首个正文页并记 `page_selection`/`target_pages`；保留数字/单位/引用/科学限定语，未给内容记 `audience_tag` 与建议。`--instruction` 同入口；缺页/越界/缺参记 `PAGE_REQUIRED/PAGE_OUT_OF_RANGE/PARAM_REQUIRED`，不执行不改版本。
5. 图表：`scripts/insert_chart.py --work work --page 3 --anchor fig:1 --unit "%"`，编号/单位/引用/图注四件套缺一不插，写 `chart_check.json` 与 `edit_log`；无显式单位拒 `UNIT_MISSING`。
6. 差异回溯：`page_diff.py --work work --from 1 --to 2`；`--revert 1` 回退写新版本；`--isolation N` 目标页变其余页不变；快照含 `style`；`trace_check.py` 按 op 允许集合核形状隔离（`UNEXPECTED_SHAPE_CHANGE`）；`page_gold_check.py` 校页数/逐页约束/未改页哈希。
7. 导出核对：`scripts/export_verify.py --work work`，渲染链 `office-renderer → soffice → PowerPoint COM`，核页数/字体/图片/文字出界，PDF 记 `pdf_sha256` 并渲染 `preview.png`；`renderer_is_stub=true` 只算桩（`stub_unverified`、`real_renderer=false`）。
8. 收口：`make_result.py --case case.json --work work`，`contract_guard.py --case case.json --result work/result.json` 返回 0 才交付；一键 `scripts/run_pipeline.py --case case.json --work work`。

## 状态、输出与失败

- 有效 `deck.pptx` 可打开且无交付硬缺陷=`ok`；真实内容缺失、必需编辑失败致页面未达标、真实溢出/结构破坏、页数不符计划、无效或损坏 deck=`partial`/`failed`。`status_detail` 分列 `delivery_status`/`audit_status`/`verification_status`。
- 交付硬缺陷：有效 deck 缺失/不可开、必需图表真实缺失、真实溢出（`TEXT_OVERFLOW`/`TEXT_OVERFLOW_REAL`/`TABLE_OVERFLOW`）、`PAGE_COUNT_PLAN_VARIANCE`、`PAGE_UNBOUND`、契约要求原生表未满足（`NATIVE_TABLE_REQUIRED_UNMET`）、必需编辑失败（`required=true` 或 `required_edits`/`page_gold` 声明失败记 `EDIT_REQUIRED_FAILED`）、契约要求 PDF 且转换器可用但导出失败；缺有效 deck=`failed`。可选编辑被拒/低置信只进 `warnings`/`edits_rejected` 并逐条列 applied/rejected；渲染器缺失/桩渲染、PDF 未验证、`edit_trace.ok=false`、`NUMBER_UNTRACEABLE`、母版/历史/隔离/layout/coverage/page_gold 审计失败只写 `warnings`/`audit_failures`/`verification_limited`，不降 `partial`；复杂表由 `image_crop`/`text_unavailable` 承载不阻断。
- 无渲染器或 stub 时有效 deck 仍 `status=ok`、`pdf_path="not_generated"`、`pdf_page_count=0`、`export_verified=false`、`export_unverified=true`，limits 记 `NO_RENDERER`/`NO_REAL_RENDERER`/`RENDERER_STUB_UNVERIFIED`，不伪造 PDF。
- 13 项必填字段不得为 null；失败出口写 `pptx_path/pdf_path="not_generated"`、页数字段 `0`、`page_count_source="none"`、`pages=[]`、`limits` 含 `PIPELINE_ABORTED` 与 `no_deck_generated:<CODE>`；`artifacts` 只列真实文件，缺项记 `ARTIFACT_MISSING:<name>`。
- PDF：无密码加密 `failed/PDF_ENCRYPTED`；有正确 `paper_password` 正常；文本层空或不足 20 字 `failed/PDF_NO_TEXT`（不 OCR，不造封面）。无中文字体时原文留 `notes`/`source_text`，幻灯片英文同论点并断言 `notes_cjk==source_cjk`。
- 输出：`work/` 下 `deck.pptx`、`deck.pdf`、`result.json`、`paper_index.json`、`history.json`、`snapshots/`、`export_verify.json`、`fit_report.json`、`import_report.json` 及可选审计报告；`result.json` 含 `status/status_detail/warnings/audit_failures/verification_limited/version/page_count/planned_page_count/pdf_page_count/pages/failures/limits/edit_apply/edit_trace/history_audit`。

## 自查

`python selftest/run_selftest.py`、`selftest/independent_assertions.py` 与 `python scripts/compliance_check.py --root .`（文件数/单文件/总量/体积/软链/凭证/二进制）全过。覆盖场景与 v0.7.13/14/15 回归（别名/默认入口/CLI/复杂表/翻译/受众/必需编辑/starting_deck-only/trace/证据包内一致）与 8 类失败分支。