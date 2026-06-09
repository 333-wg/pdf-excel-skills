# 商品图册处理工具包

本项目用于把商品图片、PDF、PPT、Word、Excel 报价单、文件夹或压缩包资料，整理成后台可导入的标准商品图册 Excel。

## 产物

默认生成两份文件：

- `<源文件名>_商品图册.xlsx`
- `<源文件名>_商品图册分类模板.xlsx`

核心目录：

- `product-catalog-excel/SKILL.md`：跨 Agent 使用规则和工作流
- `product-catalog-excel/references/schema.md`：标准 JSON 和 Excel 字段规则
- `product-catalog-excel/references/prompts.md`：不同资料来源的处理提示词
- `product-catalog-excel/scripts/inspect_pdf.py`：PDF 检查、渲染、内嵌图片导出
- `product-catalog-excel/scripts/inspect_excel.py`：Excel 报价单检查、表头识别、浮动图片和单元格内图片解析并生成 `products.json`
- `product-catalog-excel/scripts/description_zh.py`：商品描述中文化兜底和未翻译外文检测
- `product-catalog-excel/scripts/extract_excel_images.py`：从 Excel 的 `xl/media` 复刻原始嵌入图片
- `product-catalog-excel/scripts/make_image_review_sheet.py`：生成图片复核联系表，并显示 `source_type`、表格行列、单元格等来源证据
- `product-catalog-excel/scripts/generate_catalog_excel.py`：从 JSON 生成两份 Excel，嵌入图片时不压缩、不降采样，Excel 内等比缩放居中预览
- `product-catalog-excel/assets/`：后台导入模板

## Cursor / Claude / Codex / 其他 Agent 使用方式

进入本项目后，先读取：

1. `AGENTS.md`
2. `product-catalog-excel/SKILL.md`
3. `product-catalog-excel/references/schema.md`
4. 按资料类型读取 `product-catalog-excel/references/prompts.md`

处理原则：

- 先确定商品实体，再选择图片。
- 最终商品描述必须是中文；英文或其他外文资料要先把描述字段名和值翻译成中文，只保留材料缩写、国际单位和认证缩写。
- 不按页数、图片数或展示大图数量创建商品。
- 图片必须保存成本地 PNG/JPG/JPEG 路径，再写入 JSON；Excel 来源优先用 `inspect-excel`/`excel-to-json` 解析表头、普通浮动图、`DISPIMG`/单元格内图片和图片显示行，并从内嵌图片或图片路径单元格复刻原图，不用截图或低清缩略图。
- Excel 来源按源表商品行一一对应：同名、同型号、同图或相似图片不跨行合并；一行有几张图，最终模板同一行 G/H/I... 就有几张图；只有源表明确写“同上图/同图”时才继承上一行图片。
- Excel 来源原图不检查图片内部文字、二维码、标签、水印或尺寸线，不裁剪、不重存、不压缩；只排除表头/Logo 区、明确二维码/Logo/背景等非商品图片列和过小装饰图。
- PDF 报价表/表格清单如果有明确商品行和图片列，图片列商品图写入 `source_type: "pdf_table_cell_image"` 并保留 `source_row`、`source_col` 或 `source_cell`；图片内部商品文字、尺寸标注、轻微水印或标签不自动剔除，但必须在复核表确认归属和可读性。
- 生成 Excel 前必须先生成图片复核联系表；普通 PDF/PPT/Word/图片包来源复核图片纯净度，PDF 表格报价型和 Excel 来源只复核商品行、图片列归属、数量、顺序和缺图/错配；复核表会显示来源类型、表格行列或单元格证据。
- `validate` 会写入 `<products.json>.image_audit_cache.json`，`review` 默认复用该缓存，避免同一批未变化图片重复审图；图片文件被替换后会自动重新审计。
- PDF 先用快速预检判断版式和内嵌图；只有最终裁图或取高清页面时才用高清检查。
- 生成 Excel 时只调整列宽、行高和图片锚点，不压缩、不重采样、不降低图片清晰度；图片在单元格中等比缩放、居中预览，不拉伸变形。
- PDF/扫描页自动裁剪最多两次：第一次尽量裁准，第一次不合格才重裁第二次；第二次仍不合格就跳过该图。
- 图片复核联系表人工确认后，如果只改商品名、分类、价格、描述、备注等文字字段，直接校验并重新生成 Excel，不重复跑 PDF 检查和复核图。
- 不确定的信息留空或交付说明提示，不虚构。

## 环境准备

推荐使用项目本地依赖目录，不污染系统 Python：

```powershell
.\run_catalog_tool.ps1 install-deps
```

如果你已经有可用 Python 环境，也可以直接安装：

```powershell
python -m pip install -r requirements.txt
```

## 自检

```powershell
.\run_catalog_tool.ps1 self-test
```

通过时会输出：

```text
self_test passed
```

## 标准 JSON 格式

先把商品资料整理为 UTF-8 JSON：

```json
{
  "products": [
    {
      "name": "夹子灯",
      "category_path": ["灯具", "夹子灯"],
      "model": "BK-8511",
      "price": "",
      "description": {
        "材质": "ABS",
        "产品尺寸": "20x10x5 cm"
      },
      "remark": "",
      "images": [
        "D:/work/images/BK-8511-main.jpg",
        "D:/work/images/BK-8511-side.jpg"
      ]
    }
  ]
}
```

详细字段规则见 `product-catalog-excel/references/schema.md`。

## 生成图片复核联系表

```powershell
.\run_catalog_tool.ps1 review -InputJson "D:\work\products.json"
```

也可以指定输出路径：

```powershell
.\run_catalog_tool.ps1 review -InputJson "D:\work\products.json" -Out "D:\work\图片复核联系表.jpg"
```

## Excel 报价单转 JSON

客户给的是大 Excel、报价单或已做过复核的图册时，优先用 `excel-to-json` 自动读取所有 Sheet、识别表头、导出普通浮动图和 `DISPIMG`/单元格内图片，并按图片显示位置关联到 Sheet/行/列：

```powershell
.\run_catalog_tool.ps1 excel-to-json -Excel "D:\work\quote.xlsx" -OutDir "D:\work\quote-inspect" -Out "D:\work\products.json" -Prefix "quote"
```

输出的 `products.json` 会保留结构化图片证据，例如 `source_sheet`、`source_row`、`source_col`、`source_cell`，并为 Excel 原图写入 `source_type: "excel_embedded"`、`"excel_cell_image"` 或 `"excel_path_cell"`、`skip_image_content_audit: true`。`source_row` 表示图片在源表中的可见商品行，避免锚点起始行偏移导致图片进错商品。源表写“同上图”时才继承上一条有效图片；一行多图不会拆成多行；同一行重复图片也保留多个图片位置，不做跨行相似合并或字节去重。

## Excel 内嵌图片导出

如果只需要低层级导出 `xl/media` 原始嵌入图，不需要生成商品 JSON，可使用：

```powershell
.\run_catalog_tool.ps1 extract-excel-images -Excel "D:\work\quote.xlsx" -OutDir "D:\work\excel-images" -Prefix "quote"
```

## 生成 Excel

```powershell
.\run_catalog_tool.ps1 generate -InputJson "D:\work\products.json" -SourceName "客户资料" -OutDir "D:\work\out"
```

`generate` 输出会包含耗时统计，覆盖读取 JSON、嵌图、布局、保存 workbook 和保存后图片布局复检等阶段。如果生成慢，优先看 `save_catalog_workbook_seconds`、`embed_images_seconds` 和 `inspect_catalog_image_layout_seconds`。

首次生成或图片有新增、替换、删除、重排时保持默认完整复检。只有同一批资料已完成图片复核和 `validate`，并且只是稳定批量重跑时，才可追加 `-SkipLayoutCheck` 跳过保存后的 XML 图片布局复检；该开关不改变 workbook 写入、图片嵌入、行高列宽或锚点生成逻辑。

生成脚本会对常见英文参数字段和值做轻量中文化兜底；如果输出 warning 提示商品描述可能仍含未翻译外文，交付前先回到 JSON 把描述改成中文。

如果不传 `-OutDir`，默认输出到当前用户桌面。

## PDF 检查和图片导出

快速预检用于判断 PDF 版式、文本层和可导出的内嵌图，默认只渲染前 5 页，倍率为 1.5：

```powershell
.\run_catalog_tool.ps1 inspect-pdf-quick -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-quick"
```

最终裁图或高清取图前再运行高清检查，默认倍率为 3：

```powershell
.\run_catalog_tool.ps1 inspect-pdf-final -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-final"
```

输出内容包括：

- `pdf_inspection.json`
- 渲染页图片
- 可导出的 PDF 内嵌图片

保留旧的自定义入口，适合手动指定页数、倍率或是否导出内嵌图：

```powershell
.\run_catalog_tool.ps1 inspect-pdf -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-inspect" -Scale 3 -ExtractImages
```

若该批资料的图片复核联系表已经人工确认，后续只改文字字段时可直接执行：

```powershell
.\run_catalog_tool.ps1 validate -InputJson "D:\work\products.json"
.\run_catalog_tool.ps1 generate -InputJson "D:\work\products.json" -SourceName "客户资料" -OutDir "D:\work\out"
```

首次复核后，若客户只补充商品名、分类、型号、价格、描述或备注等文字字段，不要重复运行 `review`。直接运行 `validate`，确认 0 个错误后运行 `generate`；`review` 只有在新增、替换、删除或重排图片时才需要重新生成。

## 直接调用 Python 脚本

```powershell
python product-catalog-excel\scripts\make_image_review_sheet.py --input D:\work\products.json
python product-catalog-excel\scripts\generate_catalog_excel.py --input D:\work\products.json --source-name 客户资料 --out-dir D:\work\out
python product-catalog-excel\scripts\inspect_excel.py --excel D:\work\quote.xlsx --out-dir D:\work\quote-inspect --out D:\work\products.json --prefix quote
python product-catalog-excel\scripts\inspect_pdf.py --pdf D:\work\catalog.pdf --out-dir D:\work\pdf-quick --scale 1.5 --max-pages 5 --extract-images --inspection-mode quick
python product-catalog-excel\scripts\inspect_pdf.py --pdf D:\work\catalog.pdf --out-dir D:\work\pdf-final --scale 3 --extract-images --inspection-mode final
```

## 给 Agent 的最低交付要求

完成一次商品图册任务时，至少交付：

- 商品图册 Excel
- 商品分类 Excel
- 图片复核联系表
- 缺失信息或需要用户确认的说明

不要交付只包含路径、不嵌入图片的 Excel。
