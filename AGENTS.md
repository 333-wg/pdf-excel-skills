# Agent 使用说明

本项目是一个通用商品图册处理工具包，目标是在 Cursor、Claude、Codex、普通命令行和其他编程 Agent 中都能使用同一套规则、脚本和模板。

## 项目边界

- 不要把本项目绑定到某一个 Agent 平台。
- 不要默认写入 Codex、Claude 或 Cursor 私有目录，除非用户明确要求安装到对应工具。
- `product-catalog-excel/` 是核心技能包目录，应该保持可复制、可迁移。
- 根目录文档和入口脚本用于跨工具使用。

## 必读文件

处理商品图册任务前，按顺序读取：

1. `product-catalog-excel/SKILL.md`
2. `product-catalog-excel/references/schema.md`
3. `product-catalog-excel/references/prompts.md`

如果用户提供 PDF、PPT、Word、Excel、图片包或文件夹，按资料类型选择对应提示词。

## 标准工作流

1. 判断资料类型和用户目标。
2. 从标题、型号、商品卡片、规格表或报价行确定商品实体。
3. 再为商品选择主图和副图。
4. 把商品数据整理成 UTF-8 JSON，字段遵循 `references/schema.md`。
5. 图片必须保存为本地 PNG/JPG/JPEG 文件，并在 JSON 里写真实路径。
6. 先生成图片复核联系表；联系表大图生成后不等待人工确认，也不继续拆图，直接进入最终 Excel 生成。


## 硬规则

- 商品主表只写 `Sheet1`，但必须保留 `Sheet2`、`Sheet3`。
- 商品图片必须嵌入 Excel，从 G 列开始，同一商品多张图放同一行 G/H/I...。
- 不要用图片路径或链接代替嵌入图片。
- 商品描述必须是中文；英文或其他外文资料要先翻译成中文，只保留材料缩写、国际单位和认证缩写。
- 不要按页数、图片数量或展示大图数量创建商品。
- 展示页、场景图、营销图、封面、目录、背景图默认不作为商品实体。
- 图片不得带相邻产品残边、页眉页脚、参数文字、按钮、边框、水印或背景边角料。
- PDF 报价表/表格清单中一眼可确认是商品行图片列的原始商品图例外：必须写 `source_type: "pdf_table_cell_image"`，并保留 `source_row`、`source_col` 或 `source_cell` 表格证据；图片内部商品文字、尺寸标注、轻微水印或标签可进入复核，但不得把整页表格截图、外层表格线或相邻行列裁进商品图。
- 价格默认留空，除非用户明确要求保留或计算。
- 不确定的信息留空或写入交付说明，不要虚构。

## 通用命令入口

优先使用根目录脚本：

```powershell
.\run_catalog_tool.ps1 self-test
.\run_catalog_tool.ps1 install-deps
.\run_catalog_tool.ps1 inspect-pdf-quick -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-quick"
.\run_catalog_tool.ps1 inspect-pdf-final -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-final"
.\run_catalog_tool.ps1 inspect-pdf -Pdf "D:\work\catalog.pdf" -OutDir "D:\work\pdf-inspect" -Scale 3 -ExtractImages
.\run_catalog_tool.ps1 excel-to-json -Excel "D:\work\quote.xlsx" -OutDir "D:\work\quote-inspect" -Out "D:\work\products.json" -Prefix "quote"
.\run_catalog_tool.ps1 extract-excel-images -Excel "D:\work\quote.xlsx" -OutDir "D:\work\excel-images" -Prefix "quote"
.\run_catalog_tool.ps1 review -InputJson "D:\work\products.json"
.\run_catalog_tool.ps1 validate -InputJson "D:\work\products.json"
.\run_catalog_tool.ps1 generate -InputJson "D:\work\products.json" -SourceName "客户资料" -OutDir "D:\work\out"
```

也可以直接调用 `product-catalog-excel/scripts/` 下的 Python 脚本。

## 修改约束

- 修改核心生成逻辑前，先运行 `self-test` 记录基线。
- 保持模板字段、Sheet 名称和列顺序不变。
- 新增依赖必须写入 `requirements.txt`。
- 不要把临时客户文件、生成的 Excel、裁剪图或大体积资料提交到项目里，除非用户明确要求。
