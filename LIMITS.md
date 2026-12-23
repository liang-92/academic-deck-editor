# LIMITS

## 材料侧

- 扫描件、图片版 PDF 没有文字层，直接失败（PDF_NO_TEXT），不做 OCR；13 项必填字段非 null，`pptx_path/pdf_path="not_generated"`、`pdf_page_count=0`、`page_count_source="none"`、`pages=[]`，且不生成 PPTX/PDF 产物。
- 加密 PDF 失败（PDF_ENCRYPTED）。
- 双栏排版的阅读顺序仍为近似排序，章节切分可能跨栏；result.json 的 limits 会写 TWO_COLUMN_LAYOUT_ORDER_APPROXIMATE；跨栏合并表/跨页表不作猜测。
- 章节识别依赖标题式样与编号；完全没有标题层级的手稿会退化成一章。

## 内容侧

- 不生成新论点：每页要点都是原文句子或原文压缩，页面数字必须能在锚点原文里逐字找到。
- 表格优先以真表格重建；合并单元格/缺格、多层表头、跨页续表、纯图片表等网格不可靠时不再写 `TABLE_UNSUPPORTED` 或降 `partial`：有渲染或嵌入图像时把表区（多栏/跨栏时可整栏/整页）裁为 `assets/table_<n>.png`，记 `kind="table"`、`table_mode="image_crop"`、`asset/asset_sha256/bbox/source_page/caption/crop_scope`、limits `TABLE_CROP_AS_IMAGE`，骨架证据页插图并配题注/编号/来源页；无渲染/图像不可用写 `table_mode="text_unavailable"`、limits `TABLE_TEXT_UNAVAILABLE`，保留题注锚点与来源页，不硬阻断；仅契约明确要求原生表且未满足时记 `NATIVE_TABLE_REQUIRED_UNMET`，真实必需图表缺失才阻断。
- PDF 后端链为 `pymupdf/fitz → environment/resources.yaml` 声明的 `pdf-text-tool`/`pdf-render-tool` `→ pdftotext -layout/pdfinfo/pdftoppm/pdfimages → pypdf`（仅文本）；全部文本后端不可用、无文字层或加密无正确密码才 failed。文本可用但无渲染/裁剪工具时仍产 `paper_index.json`，图写 `asset_status="unavailable_no_renderer"`、limits `FIGURES_UNAVAILABLE_NO_RENDERER`，不造假图，有效 deck 仍 `status=ok`。
- 输入键兼容 `material/paper/material_pdf/paper_path/paper_pdf/pdf/source_pdf/input_pdf`、`template/template_path/template_pptx/deck_template`、`starting_deck/starting_pptx/source_deck`；相对路径按 case 目录及 `input/` 解析，缺省递归找唯一 PDF/非源模板，多解优先名含 paper/material/input，仍多解 `PDF_INPUT_AMBIGUOUS`。未给 `--case` 探测 `/input/case.json` 或 `/input/input/case.json`，`--work` 默认 `/app/work`，`--output` 默认 `/app/output`；显式参数优先。
- 换语言与自然语言编辑：`change_language` 需由执行方先忠实翻译写入 work 下 `translations.json` 或 ops 内 `target_title/target_bullets/target_notes/translations/translation_map`，脚本只应用校验；原数字 token 丢失记 `NUMBER_LOST` 拒绝该条，CJK 残余仅提示；`nl_parse.py` 低置信记 `SKIPPED_LOW_CONFIDENCE` + `alternatives`，不崩不影响其他编辑；`set_audience` 只改备注或按给定 bullets 重写非数字文本，保留数字/单位/引用/科学限定语，未给内容记 `audience_tag` 与建议。
- 上下标：`material_index.py` 观测 `<sup>/<sub>` run 并在 `paper_index.json` 记 `scripts` 列表与 `SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT:<n>` 限制（提取层压平为线性文本）；编辑改写含上下标 run 的段落且文本变化时写 `SUPERSCRIPT_SUBSCRIPT_FLATTENED`，文本不变则保留原 run；如需严格上下标排版需人工复核。
- 图件是页面区域裁剪，不是原图；矢量细线在低分辨率下可能发虚。

## 排版侧

- 只保证不溢出、不重叠、图注齐全；配色、版式美感交给模板。
- 正文字号在 16–22pt 区间自动选择；要点过长会先降字号，降到底仍超长则判溢出。
- 中文断行依赖字体度量（TextMeasurer），与 PowerPoint 实际换行可能差一两行，所以导出后仍要看一眼。

## 版本侧

- 快照同时记结构与样式指纹（字体名、字号、粗斜体、颜色、对齐、段距、行距、上下标基线、边框颜色/宽度、填充色），单页纯样式改动可在 diff 的 `style` 字段看到指纹与 delta，非目标页结构/XML 字节不变；渲染器缺失或仅检测到 fake_office_renderer 桩时 `renderer_is_stub=true`、`verification_level=stub_unverified`，不冒充真实渲染证明；有效 `deck.pptx` 仍为 `status=ok`，`export_verified=false`、`export_unverified=true`、`verification_limited` 与 limits 如实记录。
- 母版哈希只覆盖 slideMaster/slideLayout/theme；在 PowerPoint 里手动改一处母版，会判 MASTER_MODIFIED。
- 回退是拷备份，不会撤销历史，版本号只增不减。
- "非目标页零改动"依赖 PowerPoint 保存时的稳定性：同一份 pptx 另存后，未改动的 slide XML 字节应保持一致；实测未出现字节漂移，但跨 PowerPoint 版本另存时仍可能变，届时 isolation 会如实报失败而不是放行。
- 备注（notesSlide）不在 slideN.xml 里，`--isolation` 对 `set_notes` 只能验结构哈希与备注文本，字节改动页为空属预期。

## 环境侧

- 无 PowerPoint 也无 LibreOffice 时无法导出 PDF，`pdf_path="not_generated"`、`pdf_page_count=0`、`export_verified=false`、`export_unverified=true`，有效 `deck.pptx` 仍为 `status=ok`（`verification_limited` 记 `NO_RENDERER`），不伪造通过；只有契约明确要求 PDF 且转换器可用但导出失败/损坏才按 `PDF_EXPORT_FAILED` 阻断。
- `edit_trace`/数字追溯/母版/历史父链/隔离/layout/coverage/page_gold 等辅助审计失败只进 `warnings`/`audit_failures`/`limits`，不自动降 `partial`；必需编辑失败（`required=true` 或 `required_edits`/`page_gold` 声明）记 `EDIT_REQUIRED_FAILED` 阻断，可选编辑拒绝只进 `warnings`/`edits_rejected` 并逐条列 applied/rejected。
- 字体缺失时 PDF 会替换字体，导出核对会把替换后的字体名列出来，不会静默通过。
- 辅助审计（`edit_trace.ok=false`、`NUMBER_UNTRACEABLE`、母版/历史父链/隔离审计异常、layout/coverage/page_gold 未过、可选编辑被拒）写入 `warnings`/`audit_failures` 与 `limits`，不自动把有效成稿降 `partial`；真实内容缺失、必需编辑全失败致页面未达标、真实文本/表格溢出、页数不符计划、`PAGE_UNBOUND`、损坏或无效 deck 才阻断/失败。