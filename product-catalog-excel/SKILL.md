---
name: product-catalog-excel
description: Use when users provide product images, PDFs, PPTs, Excel quote sheets, Word files, folders, archives, or raw product catalog text and need them converted into the company's standard 商品图册模板.xlsx and 商品图册分类模板.xlsx for backend one-click import.
---

# Product Catalog Excel

## Overview

将客户提供的商品资料识别、清洗并转换成公司后台可一键导入的标准商品图册 Excel。默认最终产物是两份文件：商品主表和商品分类表。

## Workflow

1. 判断用户意图。只要用户提供商品图片、PDF/PPT 画册、报价单、表格、Word、压缩包、文件夹或商品资料，并要求“整理商品图册/导入后台/转 Excel/做模板”，就使用本技能。
2. 读取 `references/schema.md`，确认固定字段、Sheet 规则和 JSON 中间格式。
3. 按来源读取 `references/prompts.md` 中对应场景提示词：图片、PDF/Word、PPT、Excel/报价单、纯文字、多文件批量或客户特殊规则。
4. 处理 PDF 时先判断是否有文本层和可直接导出的内嵌图片。优先运行根目录 `run_catalog_tool.ps1 inspect-pdf-quick -Pdf ... -OutDir ...` 做快速预检；该入口默认 `-MaxPages 5 -Scale 1.5 -ExtractImages`，只用于判断版式、文本层和内嵌图。只有最终裁图或需要高清页面时，才运行 `inspect-pdf-final`（默认 `-Scale 3 -ExtractImages`）或直接调用 `scripts/inspect_pdf.py --scale 3 --extract-images --inspection-mode final`。如果客户是把商品图直接复制粘贴进 PDF，优先导出这些原始内嵌图片并按空间位置匹配商品，不要退化成整页截图裁剪。若 PDF 排版是报价表/表格清单，且有明确商品行、图片列、名称/规格/价格等列，图片列中的图按表格行列归属为 `source_type: "pdf_table_cell_image"`，并保留 `source_row`、`source_col` 或 `source_cell` 证据；这类图片即使图片内部带商品文字、尺寸标注、轻微水印或客户原图标签，也按表格商品图处理，不因内部文字/水印自动剔除，但必须在复核表确认归属和可读性。处理 Excel 报价单、复核稿或已生成图册时，优先运行 `run_catalog_tool.ps1 excel-to-json -Excel ... -OutDir ... -Out ...` 或 `scripts/inspect_excel.py` 自动识别所有 Sheet、表头和图片显示位置，生成带 `source_sheet/source_row/source_col/source_cell` 证据的 `products.json`；普通浮动图读取工作表 drawing 锚点，WPS/Excel 单元格内图片、`DISPIMG` 或 `xl/cellimages.xml` 图片先解析原图和公式 ID，再规范化为 `source_type: "excel_cell_image"` 的图片记录，相当于提取前转成可归属的浮动图片记录。Excel 来源以源表商品行为最高归属证据，不因同名、同型号、同图片或同外观跨行合并商品，也不把下一行图片并入上一行。只有只需要原始图片清单、不需要行归属时，才单独运行 `scripts/extract_excel_images.py`。Excel 来源图片必须保留原始图片文件，不检查图片内部文字、二维码、标签或水印，不裁剪、不重存、不压缩、不降低清晰度；只排除表头/Logo 区、明确二维码/Logo/背景等非商品图片列和过小装饰图。不要把 Excel 截图、单元格区域截图或工作表版面截图当产品图。若大部分页面没有文本层且没有可用内嵌图，再渲染页面图片，并优先复用公共 Windows OCR 脚本 `scripts/windows_ocr.ps1` 或批量脚本 `scripts/windows_ocr_batch.ps1` 辅助识别，不要在客户工作目录临时重复配置 OCR。
5. 使用“商品实体优先”的状态机处理资料：先建立商品信息区（标题、型号、规格表、报价行、包装信息），只有商品实体成立后，才允许为它匹配主图和附图。若用户只提供一批无水印、清晰、独立的产品图片，单张干净产品图可作为一个商品实体草稿，但必须用文件名、文件夹名、图片文字或视觉内容补齐名称/分类/型号；禁止按页数、固定网格切块或不可识别大图数量创建商品。
6. 为每个商品选择图片时，普通 PDF/PPT/Word/图片包先找离商品信息区最近、面积最大、非装饰性的产品主体图作为主图；再收集同一商品区域内的细节图、功能示意图、包装图、结构图、颜色/款式图作为附图。PDF 表格报价型和 Excel 来源按源表商品行和图片显示位置归属原始图片，不因图片内部文字、尺寸标注、二维码或标签再裁剪。一个商品的一组图片必须写入同一条商品记录的 `images`，并在 Excel 同一行从 G/H/I... 展开。
7. 从资料中整理标准商品记录：`name`、`category_path`、`model`、`price`、`description`、`remark`、`images`。`description` 最终必须是中文；英文或其他外文资料要先把字段名和值翻译成中文，只保留 ABS、PP、cm、kg、pcs、CE 等材料缩写、国际单位和认证缩写。PDF/PPT/Word/图片包来源的 `images` 只允许包含已归属到该商品的图片组，不能放整页截图、固定网格切块、Logo、二维码、页码、背景装饰或非产品图标；Excel 来源的原始嵌入图只按源表行列归属，不检查图片内部内容。
8. 将可用于后台商品检查的产品图保存为本地 PNG/JPG 文件，并在 JSON 的 `images` 中填写真实路径。图片提取要灵活：Excel 来源直接复刻原始嵌入图或图片路径文件；PDF/PPT/Word 能直接导出干净原图时优先用原图，只有原图缺失、过小、无法确定归属或需要去除边角料时，才从渲染页裁剪。裁剪目标必须是“完整商品图片/完整产品图块”，不是页面版面区域；禁止用包含参数文字、设计背景、整页左半区、整张宣传大图的大范围裁剪代替商品图。展示页、场景图、营销图默认不写入 `images`，但如果其中存在清晰、独立、完整的产品图块，需要把这些图块单独拆出来，作为已确认商品的副图候选。
9. 对页面大图、组图、详情页中的多张产品图，先拆成候选图片块，再判断归属：同一商品的主图、角度图、颜色/材质图、结构图、包装图、功能示意图都应放入同一条商品记录的 `images`；不能只截一张包含所有内容的大图，也不能漏掉大图中明显属于该商品的有效产品图。
10. 先保存一个 UTF-8 JSON 中间文件，再运行 `scripts/make_image_review_sheet.py` 生成图片复核联系表；逐张检查图片是否错配、漏副图、带边角料或不美观，不合格必须重裁或从 `images` 移除。若同一批资料已经生成并人工复核过联系表，后续只更新 JSON 字段、图片路径或处理校验警告时，不要重复进入查看复核图流程。
11. 图片复核通过后，或已存在有效复核结果且 `validate_product_images.py` 返回 0 个错误、只剩可接受警告时，直接运行 `scripts/generate_catalog_excel.py` 写入模板。运行前优先调用 `load_workspace_dependencies` 获取 Codex 自带 Python，不要求用户电脑预装 Python。
12. 默认把生成的 Excel 保存到当前用户桌面；如果用户指定保存位置，必须按用户指定目录输出。
13. 交付生成的 `*_商品图册.xlsx` 和 `*_商品图册分类模板.xlsx`，并列出缺失或需要用户确认的信息。

## Extra Rule Conflict Gate

客户给出额外规则时，先把额外规则分流，不要在执行过程中反复权衡：

1. 不可覆盖硬规则：模板结构、Sheet 名称、列顺序、图片必须嵌入、同一商品多图同一行、非 Excel 来源图片纯净度、Excel 来源原图不裁剪不压缩、不得压缩降采样、不得虚构信息。这类规则即使客户额外要求冲突，也必须保留标准规则，并在交付说明中标出冲突。
2. 可覆盖默认策略：分类默认值、价格是否保留或计算、备注生成方式、商品命名格式、描述字段映射、图片数量上限、输出目录、是否保留某类有效副图。这类规则按客户本次要求执行。
3. 需要确认的规则：要求改变模板列、写入 Sheet2/Sheet3、用链接代替图片、保留水印图/页面截图、把多个商品硬合并、按页数建商品、随机生成关键商品信息。不要自行执行；先写入交付说明或向用户确认。
4. 执行顺序：先应用不可覆盖硬规则，再应用客户可覆盖规则，最后处理需要确认项。额外规则只适用于本次任务，不要写回默认流程，除非用户明确要求更新技能规则。

## Hard Rules

- 禁止破坏模板结构、表头、列顺序和工作表名称。
- 商品主表只写 `Sheet1`；`Sheet2`、`Sheet3` 必须保留但不作为商品图片表使用。
- `Sheet1` 固定列顺序为：A 商品名称、B 分类名称、C 商品型号、D 商品价格、E 商品描述、F 备注、G 商品图片。
- `Sheet1` 的商品名称、分类名称、商品型号、商品描述、备注必须完整可见；启用自动换行，并按内容调整列宽和行高，避免固定单元格尺寸截断文字。
- `Sheet1` 的 E 列商品描述必须是中文。不得把 `Material: Steel`、`Features: Waterproof` 或其他外文描述原样写入最终 Excel；材料缩写、型号缩写、国际单位和认证缩写可以保留。
- 商品图片必须嵌入 `Sheet1`，从 G 列开始；同一商品多张图必须放在同一行，从 G/H/I... 向右排列。
- `Sheet1` 图片列和行高按内容调整，避免固定单元格尺寸遮挡图片或长商品名。
- 图片必须嵌入 Excel，不用路径或链接代替；不要裁切、拉伸变形或丢图。
- 生成图册时不得压缩、降采样、重采样或缩成低清缩略图；脚本只调整 Excel 列宽/行高和图片锚点，图片文件本身必须保持原始清晰度；图片在单元格里应等比缩放、居中预览，不得拉伸变形，也不得用超大行高列宽硬撑版面。
- 对来源 `.xlsx` 中已有的嵌入图片，必须使用 `xl/media` 原图、`xl/cellimages.xml` 指向的单元格内原图或等效原始文件；不得用工作表截图、单元格截图、复制粘贴后的低清图或另存压缩图替代。
- Excel 单元格内图片、WPS `DISPIMG` 图片或图片单元格不得因为没有出现在 `sheet._images` 就判定缺图；必须先用 `inspect_excel.py` 解析 cell image 元数据和公式单元格，导出原图并转成带 `source_cell` 证据的 `excel_cell_image` 记录。
- Excel 来源图片不得因为图片内部出现文字、二维码、标签、尺寸线、水印或组合展示而裁剪、删除或重存；只要它是源表商品行/图片列中的原始嵌入图，就按源表行列归属并原样嵌入最终模板。表头 Logo、联系方式区、明确二维码/Logo/背景等非商品图片列、过小装饰图仍需忽略。
- Excel 来源中每个有商品名称或型号的源表行默认是一条独立商品记录；该行有几张有效产品图，最终模板该行就从 G/H/I... 放几张。只有源表明确写“同上图/同图/same image”且该行无自有图片时才继承上一行图片；不要按图片相似、型号相似或原图字节重复做跨行合并/去重。
- 裁剪非 Excel 来源商品图片时只保留产品主体和必要少量留白；不要把相邻产品残边、页眉页脚、标签条、说明文字、色块、边框、水印或背景边角料带进图片。
- PDF/扫描页自动裁剪最多两次：第一轮必须基于已识别图块边界一次裁准；只有第一轮审计不合格时才允许第二轮重裁。第二轮仍不合格就跳过该候选或写入交付说明，不要反复裁剪同一图块。
- 普通 PDF/PPT/Word/图片包来源带有页面水印、营销水印或遮挡商品主体的水印时不得提取、不得写入 `images`、不得嵌入 Excel；必须删除或换用无水印原图/重裁图。PDF 表格报价型例外：一看就是商品行图片列的原始商品图，且已记录 `source_type: "pdf_table_cell_image"` 和表格行列证据时，图片内部的商品文字、尺寸标注、轻微水印或客户原图标签允许保留，但不得把整页表格截图或含表格线的大范围裁剪当商品图。
- 首次处理 PDF/PPT/Word/图片包资料生成 Excel 前必须先看图片复核联系表；普通页面裁图中任何带右侧蓝色页边标记、参数文字、按钮、翻页箭头、水印、相邻产品残边、边框线或背景边角料的图片都不得入库，必须重裁或删除。PDF 表格报价型和 Excel 来源联系表只复核商品行、图片列归属、顺序、数量和可读性，不因图片内部商品文字、二维码、标签、水印或尺寸线要求裁剪。若复核联系表已人工确认，本次改动仅为 JSON 字段、图片文件名/路径、或合理校验警告处理，则不要再次查看复核图，校验 0 错误后直接生成模板文件。
- 先确定商品实体，再选择图片。必须先有商品信息区（标题、型号、商品卡片、规格表、报价行、包装信息）作为证据，再为该商品匹配图片。禁止把页面、固定网格切块、单独大图、展示图、场景图、营销大图、背景图、封面图、目录图或“翻转卡片/了解更多”页面识别成新商品。
- 商品主图必须是与商品信息区空间关系最近、面积最大、非装饰性的完整产品主体图；不得裁断产品，不得带入相邻商品残边、说明文字、标签条、色块、水印或背景边角料。
- `images` 先放主图，再放同一商品的副图。副图包括细节图、功能示意图、包装图、结构图、角度图、颜色/款式/材质图。详情页内带型号/颜色/材质/款式标签的小产品图必须作为同一商品副图保留；带水印、纯氛围、纯营销、整页海报截图默认省略。
- 商品价格默认留空，除非用户明确要求保留或计算价格。
- 分类模板只保留 A-B 两列一级分类、二级分类，不保留三级分类列、模板右侧参考示例或红色说明区。
- 不确定的信息宁可留空或写入交付说明，不要虚构。

## Product Image Purity Gate

`images` 里的每一张图必须是纯产品图。这里的“产品图”只表示可直接给后台/客户查看的商品主体、角度、细节、功能、包装、结构或款式图片。

来源例外：由 `inspect_excel.py` 或 `excel-to-json` 生成并带 `source_type: "excel_embedded"`/`"excel_cell_image"`/`"excel_path_cell"` 的图片，只按源表商品行和图片列归属，保留原始图片字节，不检查图片内部文字、二维码、水印、尺寸线或组合展示，不裁剪不重存。PDF 报价表/表格清单中图片列里的商品图，如果带 `source_type: "pdf_table_cell_image"` 且有 `source_row`、`source_col` 或 `source_cell` 表格证据，也按表格图片列处理，允许商品图内部已有文字、尺寸标注、轻微水印或标签，但仍必须在复核表确认归属和可读性。这个例外不适用于普通 PDF/PPT/Word 详情页、海报页、场景页、手工裁剪图或缺少表格行列证据的图片。

绝对禁止进入 `images` 的内容：

- 普通页面裁图里的任何可见文字、标题、参数、规格表、标签条、按钮、页眉页脚、页码、联系方式。
- 普通页面裁图里的任何水印、Logo、二维码、品牌装饰、图标、营销海报、场景氛围页、背景版面。
- 任何页面截图、Excel 单元格截图、PPT 幻灯片截图、PDF 半页/整页裁剪、组合版面图。
- 任何相邻产品残边、边框线、蓝色页边、阴影边角、空白块、纯白块、碎片、边角料、杂图。

执行顺序：Excel 来源和 PDF 表格报价型先按表格行列复刻/裁出图片列原图并确认归属；普通 PDF/PPT/Word/图片包先提取或裁出候选图，再用肉眼/复核表判断它是不是纯产品图。普通来源不是纯产品图就删除，不要为了图片数量保留。宁可少放图，也不要把页面文字、水印、边角料或杂图写进 `images`。

## Image Block Extraction Gate

图片提取必须先过“图块拆分关”，再进入 Excel 生成。这里的目标不是截页面，而是恢复客户资料里真实存在的商品图片：

1. 先把页面拆成可解释的候选块：商品主体图、角度图、颜色/材质小图、包装图、结构图、功能示意图、场景展示图、文字参数块、装饰块、页眉页脚块。
2. 只有商品主体图、角度图、颜色/材质小图、包装图、结构图、功能示意图可以进入 `images`；文字参数块、整页背景、页眉页脚、Logo、二维码、按钮、蓝色参数条、导航元素不能进入。
3. 禁止把“整页截图、左半页大范围裁剪、带文字参数的宣传版面、多个图块拼在一起的大图”当作一张商品图。大图内部有多个有效产品图块时，必须拆成多张独立图片，再放入同一商品的 `images`。
4. 主图必须是一张完整、干净、主体清晰的产品图；产品不能缺边、不能被文字覆盖、不能带相邻图片残边。若页面里主图本身是带自然背景的完整商品展示图，可以保留背景，但边界必须贴合该展示图块。
5. 同一商品的副图不能漏：详情页、展示页或相邻页中明显属于该商品的角度图、细节图、功能图、包装图、结构图、颜色/材质/款式图，应作为该商品后续图片写入 G/H/I/J...。
6. 如果一张页面大图同时包含主图和若干小图，正确结果是“一条商品记录 + 多张图片”，不是“一条商品记录 + 一张页面大图”。
7. 复核联系表必须按这个标准检查：看到文字区、整页版式、蓝色标签条、参数说明、大面积空白、相邻图残边、或多个产品图块被硬合成一张图，视为不合格，必须重裁。

## PDF Display Page Image Extraction

当 PDF 是扫描件、图片型画册，或页面本身就是一张完整设计图时，先识别该客户 PDF 的版式，再高效复刻对应商品真实存在的商品图片结构：

1. 先用 `run_catalog_tool.ps1 inspect-pdf-quick` 或 `scripts/inspect_pdf.py --scale 1.5 --max-pages 5 --extract-images --inspection-mode quick` 快速检查 PDF；低清渲染只用于总览、版式判断和判断是否存在可用内嵌图，不用于最终裁剪。最终裁图或高清取图前再用 `run_catalog_tool.ps1 inspect-pdf-final` 或 `scripts/inspect_pdf.py --scale 3 --extract-images --inspection-mode final`。若 `embedded_images` 中已有清晰商品图，先导出并复核原图。
2. 先做版式指纹：判断该 PDF 是详情页主图型、连续展示图块型、表格报价型、多商品分栏型、整页海报型，还是混合型；不要把上一个客户的裁剪数量或坐标套到新客户 PDF。
3. 先从标题、型号、参数表确定商品实体；展示页、大图页和场景页不得单独创建商品，只能作为已确认商品的图片来源。
4. 根据版式选择图片策略：内嵌图型优先导出 PDF 图片对象；详情页主图型裁主体图；连续展示图块型按每个可见图块边界裁整块成品图；多商品分栏型按商品区域裁；表格报价型优先按表格行和图片列提取图片，结构化图片记录写 `source_type: "pdf_table_cell_image"`，并保留 `source_row`、`source_col` 或 `source_cell` 证据；若该图在 PDF 中是独立内嵌图片则直接导出原图。所有策略都必须先拆分图块，再决定入库图片；不得把整页、半页、参数区+图片区合成的一张版面图作为商品图。
5. 图片数量跟随该商品在源 PDF 中真实有效的图片结构。客户未特别要求时，通常选 1-3 张最有检查价值的图；源页只有 1-2 张就保留 1-2 张，确有 4 张以上有效角度/场景/细节图时可继续向右追加到 G/H/I/J...。若一张大图里同时含主图和多个小产品图，必须拆成多张候选图后筛选，不能合成一张大裁剪图。
6. 普通页面裁剪或导出边界只保留商品图块本身和必要少量留白；必须去掉二维码、参数文字、页眉页脚、按钮、翻页箭头、页面导航、空白块、水印和相邻图块残边。PDF 表格报价型图片列例外：图片单元格内部本来就带商品文字、尺寸标注、轻微水印或标签时可以保留，但裁剪边界必须贴合图片列单元格内的商品图，不得带入外层表格线、相邻行列或整页版面。直接导出的原图如果已经可用，不要再用页面截图重裁导致画质下降或带入表格线。
7. 自动裁剪必须限制在 2 次以内：第一次按图块/主体边界裁剪；若出现过小、极端长宽比、空白或主体区域异常等审计失败，只允许扩大或收紧边界重裁第二次。第二次仍失败就丢弃，不继续试第三次。
8. 对连续横向/纵向图块，先按页面视觉分隔线或空白沟槽切大范围，再逐张收紧到真实内容边界；宁可少放一张，也不要把纯白或近纯白裁剪图写入 `images`。
9. JSON 写好后必须复核：每个商品 `images` 数量、复核联系表里的可见图片数量、最终 Excel 的嵌入图片数量和 G/H/I... 行列位置要一致；如果复核图中出现页面版面截图、半页大范围截图或多个产品图块被硬合成一张图，只允许回到源页做一次针对性重裁；仍不合格就删除该图，不要反复裁剪。

## Generation Command

整理好 `products.json` 后运行：

```bash
python scripts/validate_product_images.py --input products.json
python scripts/make_image_review_sheet.py --input products.json
python scripts/generate_catalog_excel.py --input products.json --source-name 原文件名
```

首次处理该批资料时，先打开 `*_图片复核联系表.jpg` 检查图片质量；确认干净后再生成 Excel。若已完成这次人工复核，后续只改 `products.json`、图片路径或处理合理 warning 时，运行 `validate_product_images.py` 确认 0 个错误后直接执行 `generate_catalog_excel.py`，不要再次生成或查看复核联系表。`generate_catalog_excel.py` 不压缩、不降采样图片，嵌入时保留原始图片文件字节；Excel 内显示为等比缩放的居中预览，并统一使用可随单元格移动/缩放的 `twoCellAnchor editAs="twoCell"` 浮动图片锚点，不把图片写成单元格内图片或路径。不传 `--out-dir` 时默认保存到当前用户桌面。用户说“放到某个文件夹/保存到某路径”时，追加 `--out-dir 用户指定目录`。首次生成或图片有新增、替换、删除、重排时必须保留默认保存后布局复检；只有同一批资料已完成复核和 `validate`，并且只是稳定批量重跑时，才可追加 `--skip-layout-check` 跳过保存后的 XML 图片布局复检。该开关不改变 workbook 写入、图片嵌入、行高列宽或锚点生成逻辑。

根目录推荐命令：

```powershell
.\run_catalog_tool.ps1 inspect-pdf-quick -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-quick"
.\run_catalog_tool.ps1 inspect-pdf-final -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-final"
.\run_catalog_tool.ps1 excel-to-json -Excel "D:\work\quote.xlsx" -OutDir "D:\work\quote-inspect" -Out "D:\work\products.json" -Prefix "quote"
.\run_catalog_tool.ps1 extract-excel-images -Excel "D:\work\quote.xlsx" -OutDir "D:\work\excel-images" -Prefix "quote"
.\run_catalog_tool.ps1 validate -InputJson "D:\work\products.json"
.\run_catalog_tool.ps1 review -InputJson "D:\work\products.json"
.\run_catalog_tool.ps1 generate -InputJson "D:\work\products.json" -SourceName "客户资料" -OutDir "D:\work\out"
```

`validate` 会写入 `<products.json>.image_audit_cache.json`，`review` 默认复用该缓存，减少重复审图；缓存只在图片路径、文件大小和修改时间一致时复用，图片被替换后会自动重新审计。`generate` 输出包含读取 JSON、嵌图、布局、保存 workbook 和保存后图片布局复检等耗时统计，用于定位慢在哪个阶段。生成脚本会对常见英文参数字段和值做轻量中文化兜底；如果输出 warning 提示“商品描述可能仍含未翻译外文”，交付前必须回到 JSON 把描述人工改成中文。

如果复核联系表已人工确认，且本次只改商品名、分类、型号、价格、描述或备注等文字字段，只运行 `validate` 和 `generate`，不要重复执行 `inspect-pdf-*`、`inspect-excel` 或 `review`。只有图片新增、替换、删除或重排时才重新生成复核联系表。

在 Codex 桌面环境中，先调用 `load_workspace_dependencies`，用返回的 `Python executable` 替代上面的 `python`。这样同事电脑没有安装 Python 也能运行。只有没有 Codex bundled Python 时，才尝试系统 `python` 或 `py`。

## Environment Fallback

- 不要默认安装 Python 或依赖；先使用 Codex bundled Python。
- 如果运行脚本提示缺 `openpyxl` 或 `Pillow`，只安装最小依赖：`python -m pip install openpyxl pillow`。
- 优先安装到当前 Codex/工作区环境，不要改系统全局环境，除非用户明确要求。
- 安装依赖通常只会发生第一次；后续复用同一环境不会重复安装。若网络慢，安装可能比生成 Excel 更耗时。

JSON 示例见 `references/schema.md`。脚本默认使用 `assets/商品图册模板.xlsx` 和 `assets/商品图册分类模板.xlsx`。

## OCR Command

图片型 PDF 或扫描页需要 OCR 时，直接复用公共脚本：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/windows_ocr.ps1 -ImagePath work/客户名/pages/page_01.png
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/windows_ocr_batch.ps1 -ImagesDir work/客户名/pages -OutputPath work/客户名/ocr_pages.txt
```

默认语言为 `zh-Hans-CN`。如需改语言，追加 `-Language 语言代码`。批量脚本默认匹配 `page_*.png`，默认输出到图片目录下的 `ocr_pages.txt`；客户工作目录内不要再复制或临时生成 OCR 脚本。

## Resources

- `assets/商品图册模板.xlsx`：后台商品图册导入模板。
- `assets/商品图册分类模板.xlsx`：后台商品分类导入模板。
- `references/schema.md`：固定模板字段、填写规则和 JSON 中间格式。
- `references/prompts.md`：不同来源资料的可复用提示词。
- `scripts/inspect_pdf.py`：检查 PDF 是否有文本层，可用 `--extract-images` 导出 PDF 内嵌图片，并渲染页面图片供视觉/OCR 识别；自动视觉裁剪最多 2 次，失败即跳过候选。
- `scripts/inspect_excel.py`：检查 Excel 报价单，自动识别所有 Sheet 的表头、商品行和图片显示行，导出普通浮动图和 WPS/Excel 单元格内图片原图并生成 `products.json`；按源表行一一对应商品和图片，保留同一行重复图，不做跨行相似合并，并为 Excel 原图写入跳过内容审计的来源标记。
- `scripts/description_zh.py`：商品描述中文化工具，供 Excel 解析和最终生成器复用；只做本地常见参数字段/值替换和未翻译外文检测，不调用外部翻译服务。
- `scripts/extract_excel_images.py`：从 Excel 的 `xl/media` 复刻原始嵌入图片，避免截图表格、裁带文字版面或导出低清缩略图。
- `scripts/validate_product_images.py`：生成 Excel 前拦截普通 PDF/PPT/Word/图片包来源的页面截图、固定网格、文字、水印、边角料、杂图和不合格图片角色，并写入图片审计缓存；Excel 原始嵌入图和带表格行列证据的 PDF 报价表图片列只校验路径、格式、图片角色和归属证据，不做内容纯净度审计，但对文字/水印标记输出复核 warning。
- `scripts/windows_ocr.ps1`：公共 Windows OCR 单图识别脚本。
- `scripts/windows_ocr_batch.ps1`：公共 Windows OCR 批量识别脚本，输出 UTF-8 文本。
- `scripts/make_image_review_sheet.py`：从 JSON 生成图片复核联系表，生成 Excel 前检查错图、漏图和脏边；会显示 `source_type`、表格行列和单元格来源证据，默认复用图片审计缓存。
- `scripts/generate_catalog_excel.py`：从标准 JSON 生成两份 Excel；嵌入图片时保留原始文件字节，不做压缩、降采样或缩略图化；Excel 内等比缩放居中预览并使用 `twoCellAnchor editAs="twoCell"` 浮动锚点，输出分阶段耗时。
- `scripts/self_test.py`：验证脚本能生成符合模板结构的样例文件。
