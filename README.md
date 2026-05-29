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
- `product-catalog-excel/scripts/make_image_review_sheet.py`：生成图片复核联系表
- `product-catalog-excel/scripts/generate_catalog_excel.py`：从 JSON 生成两份 Excel
- `product-catalog-excel/assets/`：后台导入模板

## Cursor / Claude / Codex / 其他 Agent 使用方式

进入本项目后，先读取：

1. `AGENTS.md`
2. `product-catalog-excel/SKILL.md`
3. `product-catalog-excel/references/schema.md`
4. 按资料类型读取 `product-catalog-excel/references/prompts.md`

处理原则：

- 先确定商品实体，再选择图片。
- 不按页数、图片数或展示大图数量创建商品。
- 图片必须保存成本地 PNG/JPG/JPEG 路径，再写入 JSON。
- 生成 Excel 前必须先生成并查看图片复核联系表。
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

## 生成 Excel

```powershell
.\run_catalog_tool.ps1 generate -InputJson "D:\work\products.json" -SourceName "客户资料" -OutDir "D:\work\out"
```

如果不传 `-OutDir`，默认输出到当前用户桌面。

## PDF 检查和图片导出

```powershell
.\run_catalog_tool.ps1 inspect-pdf -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-inspect" -Scale 3 -ExtractImages
```

输出内容包括：

- `pdf_inspection.json`
- 渲染页图片
- 可导出的 PDF 内嵌图片

## 直接调用 Python 脚本

```powershell
python product-catalog-excel\scripts\make_image_review_sheet.py --input D:\work\products.json
python product-catalog-excel\scripts\generate_catalog_excel.py --input D:\work\products.json --source-name 客户资料 --out-dir D:\work\out
python product-catalog-excel\scripts\inspect_pdf.py --pdf D:\work\catalog.pdf --out-dir D:\work\pdf-inspect --scale 3 --extract-images
```

## 给 Agent 的最低交付要求

完成一次商品图册任务时，至少交付：

- 商品图册 Excel
- 商品分类 Excel
- 图片复核联系表
- 缺失信息或需要用户确认的说明

不要交付只包含路径、不嵌入图片的 Excel。