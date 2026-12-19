# LIMITS

## 材料侧

- 扫描件、图片版 PDF 没有文字层，直接失败（PDF_NO_TEXT），不做 OCR；13 项必填字段非 null，`pptx_path/pdf_path="not_generated"`、`pdf_page_count=0`、`page_count_source="none"`、`pages=[]`，且不生成 PPTX/PDF 产物。
- 加密 PDF 失败（PDF_ENCRYPTED）。
- 双栏排版的阅读顺序仍为近似排序，章节切分可能跨栏；result.json 的 limits 会写 TWO_COLUMN_LAYOUT_ORDER_APPROXIMATE；跨栏合并表/跨页表不作猜测。
- 章节识别依赖标题式样与编号；完全没有标题层级的手稿会退化成一章。

## 内容侧

- 不生成新论点：每页要点都是原文句子或原文压缩，页面数字必须能在锚点原文里逐字找到。
- 表格以真表格重建；合并单元格/缺格、空单元格、多层表头、跨页续表与网格提取异常不再退化重建，统一标 `kind=table_unsupported` 并写 `TABLE_UNSUPPORTED`，有效稿降 `partial`，不生成伪表。
- 上下标：`material_index.py` 观测 `<sup>/<sub>` run 并在 `paper_index.json` 记 `scripts` 列表与 `SUPERSCRIPT_SUBSCRIPT_FLATTENED_TO_TEXT:<n>` 限制（提取层压平为线性文本）；编辑改写含上下标 run 的段落且文本变化时写 `SUPERSCRIPT_SUBSCRIPT_FLATTENED`，文本不变则保留原 run；如需严格上下标排版需人工复核。
- 图件是页面区域裁剪，不是原图；矢量细线在低分辨率下可能发虚。

## 排版侧

- 只保证不溢出、不重叠、图注齐全；配色、版式美感交给模板。
- 正文字号在 16–22pt 区间自动选择；要点过长会先降字号，降到底仍超长则判溢出。
- 中文断行依赖字体度量（TextMeasurer），与 PowerPoint 实际换行可能差一两行，所以导出后仍要看一眼。

## 版本侧

- 快照同时记结构与样式指纹（字体名、字号、粗斜体、颜色、对齐、段距、行距、上下标基线、边框颜色/宽度、填充色），单页纯样式改动可在 diff 的 `style` 字段看到指纹与 delta，非目标页结构/XML 字节不变；渲染器缺失或仅检测到 fake_office_renderer 桩时 `renderer_is_stub=true`、`verification_level=stub_unverified`，有效稿降 `partial`，不冒充真实渲染证明。
- 母版哈希只覆盖 slideMaster/slideLayout/theme；在 PowerPoint 里手动改一处母版，会判 MASTER_MODIFIED。
- 回退是拷备份，不会撤销历史，版本号只增不减。
- "非目标页零改动"依赖 PowerPoint 保存时的稳定性：同一份 pptx 另存后，未改动的 slide XML 字节应保持一致；实测未出现字节漂移，但跨 PowerPoint 版本另存时仍可能变，届时 isolation 会如实报失败而不是放行。
- 备注（notesSlide）不在 slideN.xml 里，`--isolation` 对 `set_notes` 只能验结构哈希与备注文本，字节改动页为空属预期。

## 环境侧

- 无 PowerPoint 也无 LibreOffice 时无法导出 PDF，导出核对记为未执行，不伪造通过。
- 字体缺失时 PDF 会替换字体，导出核对会把替换后的字体名列出来，不会静默通过。