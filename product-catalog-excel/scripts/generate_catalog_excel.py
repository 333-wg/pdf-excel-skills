from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import sys
import unicodedata
from pathlib import Path
from typing import Any


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()

try:
    import openpyxl
    from openpyxl.drawing.image import Image as ExcelImage
except ModuleNotFoundError as exc:
    missing = exc.name or "openpyxl"
    print(
        "ERROR: missing Python dependency: "
        f"{missing}\n"
        "Use Codex bundled Python first. If this dependency is still missing, "
        "install the minimal dependencies into the active environment:\n"
        "  python -m pip install openpyxl pillow\n",
        file=sys.stderr,
    )
    raise SystemExit(2)


CATALOG_HEADERS = ["商品名称", "分类名称", "商品型号", "商品价格", "商品描述", "备注", "商品图片"]
CATEGORY_HEADERS = ["一级分类", "二级分类", "三级分类"]
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"}
SHEET1_WIDTH_LIMITS = {
    1: (24, 36),
    2: (18, 30),
    3: (16, 24),
    4: (12, 16),
    5: (36, 58),
    6: (20, 38),
}
SHEET1_IMAGE_START_COLUMN = 7
SHEET1_IMAGE_COLUMN_WIDTH = 24
SHEET1_IMAGE_MAX_WIDTH = 176
SHEET1_IMAGE_MAX_HEIGHT = 150


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [" ".join(line.split()) for line in text.split("\n")]
    return "\n".join(line for line in lines if line).strip()


def safe_filename(value: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", clean_text(value))
    cleaned = cleaned.strip(" ._")
    return cleaned or "商品资料"


def normalize_category(product: dict[str, Any]) -> list[str]:
    raw = product.get("category_path")
    if not raw:
        raw = product.get("category", "")
    if isinstance(raw, str):
        parts = re.split(r"[/／>＞\\|,，]+", raw)
    elif isinstance(raw, (list, tuple)):
        parts = list(raw)
    else:
        parts = []
    return [clean_text(part) for part in parts if clean_text(part)][:3]


def category_to_text(category_path: list[str]) -> str:
    return "/".join(category_path)


def normalize_description(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, dict):
        lines = []
        for key, item in value.items():
            key_text = clean_text(key)
            item_text = clean_text(item)
            if key_text and item_text:
                lines.append(f"{key_text}：{item_text}")
            elif item_text:
                lines.append(item_text)
        return "\n".join(dict.fromkeys(lines))
    if isinstance(value, (list, tuple)):
        lines = [clean_text(item) for item in value if clean_text(item)]
        return "\n".join(dict.fromkeys(lines))
    return clean_text(value)


def normalize_image_record(item: Any, base_dir: Path) -> tuple[Path | None, dict[str, Any]]:
    if isinstance(item, dict):
        raw_path = item.get("path") or item.get("image_path") or item.get("file") or item.get("src")
        metadata = {key: value for key, value in item.items() if key not in {"path", "image_path", "file", "src"}}
    else:
        raw_path = item
        metadata = {}
    text = clean_text(raw_path)
    if not text:
        return None, metadata
    path = Path(text)
    if not path.is_absolute():
        path = base_dir / path
    path = path.resolve()
    return path, metadata


def normalize_images(value: Any, base_dir: Path) -> tuple[list[Path], list[dict[str, Any]]]:
    if value is None:
        return [], []
    values = value if isinstance(value, list) else [value]
    paths: list[Path] = []
    sources: list[dict[str, Any]] = []
    seen: set[Path] = set()
    for item in values:
        path, metadata = normalize_image_record(item, base_dir)
        if path is None:
            continue
        if path.suffix.lower() not in IMAGE_EXTENSIONS:
            continue
        if path in seen:
            continue
        seen.add(path)
        paths.append(path)
        sources.append(metadata)
    return paths, sources


def load_products(input_path: Path) -> tuple[list[dict[str, Any]], list[str]]:
    data = json.loads(input_path.read_text(encoding="utf-8-sig"))
    if isinstance(data, list):
        raw_products = data
    elif isinstance(data, dict):
        raw_products = data.get("products", [])
    else:
        raise ValueError("input JSON must be a list or an object with a products array")

    warnings: list[str] = []
    products: list[dict[str, Any]] = []
    for index, raw in enumerate(raw_products, start=1):
        if not isinstance(raw, dict):
            warnings.append(f"第 {index} 条不是对象，已跳过")
            continue
        name = clean_text(raw.get("name") or raw.get("商品名称"))
        if not name:
            raise ValueError(f"第 {index} 个商品缺少 name/商品名称")
        category_path = normalize_category(raw)
        images, image_sources = normalize_images(raw.get("images") or raw.get("商品图片"), input_path.parent)
        for image_path in images:
            if not image_path.exists():
                warnings.append(f"{name} 图片不存在，已跳过：{image_path}")
        products.append(
            {
                "name": name,
                "category_path": category_path,
                "model": clean_text(raw.get("model") or raw.get("商品型号")),
                "price": raw.get("price") if raw.get("price") is not None else raw.get("商品价格", ""),
                "description": normalize_description(raw.get("description") or raw.get("商品描述")),
                "remark": clean_text(raw.get("remark") or raw.get("备注")),
                "images": [path for path in images if path.exists()],
                "image_sources": [source for path, source in zip(images, image_sources) if path.exists()],
            }
        )
    if not products:
        raise ValueError("input JSON contains no usable products")
    return products, warnings


def validate_headers(sheet, expected: list[str], label: str) -> None:
    actual = [sheet.cell(1, col).value for col in range(1, len(expected) + 1)]
    if actual != expected:
        raise ValueError(f"{label} header mismatch: expected {expected}, got {actual}")


def clear_cells(sheet, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    if max_row < min_row:
        return
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            sheet.cell(row, col).value = None


def remove_columns_after(sheet, keep_cols: int) -> None:
    for merged_range in list(sheet.merged_cells.ranges):
        if merged_range.min_col > keep_cols:
            sheet.unmerge_cells(str(merged_range))
    if sheet.max_column > keep_cols:
        sheet.delete_cols(keep_cols + 1, sheet.max_column - keep_cols)


def fit_image(image: ExcelImage, max_width: int = 132, max_height: int = 112) -> None:
    width = float(image.width or max_width)
    height = float(image.height or max_height)
    ratio = min(max_width / width, max_height / height, 1.0)
    image.width = int(width * ratio)
    image.height = int(height * ratio)


def display_width(value: Any) -> int:
    text = clean_text(value)
    width = 0
    for char in text:
        width += 2 if unicodedata.east_asian_width(char) in {"F", "W"} else 1
    return width


def wrapped_line_count(value: Any, column_width: float) -> int:
    text = clean_text(value)
    if not text:
        return 1
    usable_width = max(int(column_width) - 2, 1)
    count = 0
    for line in text.split("\n"):
        count += max(1, math.ceil(display_width(line) / usable_width))
    return count


def apply_sheet1_layout(sheet, products: list[dict[str, Any]], max_image_count: int) -> None:
    row_count = len(products) + 1
    for col_index, (min_width, max_width) in SHEET1_WIDTH_LIMITS.items():
        max_seen = 0
        for row_index in range(1, row_count + 1):
            max_seen = max(max_seen, display_width(sheet.cell(row_index, col_index).value))
        sheet.column_dimensions[openpyxl.utils.get_column_letter(col_index)].width = min(
            max_width,
            max(min_width, max_seen + 2),
        )

    wrap_alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
    for row_index in range(1, row_count + 1):
        max_lines = 1
        for col_index in range(1, 7):
            cell = sheet.cell(row_index, col_index)
            cell.alignment = wrap_alignment
            col_letter = openpyxl.utils.get_column_letter(col_index)
            col_width = sheet.column_dimensions[col_letter].width or 12
            max_lines = max(max_lines, wrapped_line_count(cell.value, col_width))
        image_height = SHEET1_IMAGE_MAX_HEIGHT if row_index > 1 and products[row_index - 2]["images"] else 0
        sheet.row_dimensions[row_index].height = max(24, max_lines * 18 + 8, image_height + 16)

    for col_index in range(SHEET1_IMAGE_START_COLUMN, SHEET1_IMAGE_START_COLUMN + max_image_count):
        col_letter = openpyxl.utils.get_column_letter(col_index)
        sheet.column_dimensions[col_letter].width = SHEET1_IMAGE_COLUMN_WIDTH
    sheet.row_dimensions[1].height = max(sheet.row_dimensions[1].height or 0, 26)


def write_catalog(
    template_path: Path,
    output_path: Path,
    products: list[dict[str, Any]],
) -> None:
    shutil.copyfile(template_path, output_path)
    workbook = openpyxl.load_workbook(output_path)
    sheet1 = workbook["Sheet1"]
    validate_headers(sheet1, CATALOG_HEADERS, "商品图册 Sheet1")

    sheet1._images = []
    clear_to_row = max(sheet1.max_row, len(products) + 1, 200)
    max_image_count = max((len(product["images"]) for product in products), default=0)
    clear_cells(
        sheet1,
        2,
        clear_to_row,
        1,
        max(sheet1.max_column, SHEET1_IMAGE_START_COLUMN + max_image_count + 20),
    )

    for row_index, product in enumerate(products, start=2):
        sheet1.cell(row_index, 1).value = product["name"]
        sheet1.cell(row_index, 2).value = category_to_text(product["category_path"])
        sheet1.cell(row_index, 3).value = product["model"]
        sheet1.cell(row_index, 4).value = product["price"] if product["price"] is not None else ""
        sheet1.cell(row_index, 5).value = product["description"]
        sheet1.cell(row_index, 6).value = product["remark"]

        for image_offset, image_path in enumerate(product["images"], start=SHEET1_IMAGE_START_COLUMN):
            image = ExcelImage(str(image_path))
            fit_image(image, SHEET1_IMAGE_MAX_WIDTH, SHEET1_IMAGE_MAX_HEIGHT)
            col_letter = openpyxl.utils.get_column_letter(image_offset)
            image.anchor = f"{col_letter}{row_index}"
            sheet1.add_image(image)

    apply_sheet1_layout(sheet1, products, max_image_count)
    workbook.save(output_path)


def write_categories(
    template_path: Path,
    output_path: Path,
    products: list[dict[str, Any]],
) -> None:
    shutil.copyfile(template_path, output_path)
    workbook = openpyxl.load_workbook(output_path)
    sheet = workbook["Sheet1"]
    validate_headers(sheet, CATEGORY_HEADERS, "商品图册分类 Sheet1")
    remove_columns_after(sheet, 3)
    clear_cells(sheet, 2, max(sheet.max_row, len(products) + 1, 200), 1, 3)

    categories: list[tuple[str, ...]] = []
    seen: set[tuple[str, ...]] = set()
    for product in products:
        category_path = tuple(product["category_path"])
        if not category_path or category_path in seen:
            continue
        seen.add(category_path)
        categories.append(category_path)

    for row_index, category_path in enumerate(categories, start=2):
        for col_index in range(1, 4):
            sheet.cell(row_index, col_index).value = (
                category_path[col_index - 1] if len(category_path) >= col_index else None
            )

    workbook.save(output_path)


def default_desktop() -> Path:
    candidates = []
    for env_name in ("USERPROFILE", "HOME"):
        raw = clean_text(os.environ.get(env_name))
        if raw:
            candidates.append(Path(raw) / "Desktop")
            candidates.append(Path(raw) / "桌面")
    for candidate in candidates:
        if candidate.exists():
            return candidate
    home = Path.home()
    desktop = home / "Desktop"
    desktop.mkdir(parents=True, exist_ok=True)
    return desktop


def build_parser() -> argparse.ArgumentParser:
    script_dir = Path(__file__).resolve().parent
    skill_dir = script_dir.parent
    parser = argparse.ArgumentParser(
        description="Generate standard 商品图册 Excel files from normalized product JSON."
    )
    parser.add_argument("--input", required=True, help="UTF-8 JSON file with a products array")
    parser.add_argument(
        "--out-dir",
        help="Output directory. Defaults to the current user's Desktop when omitted.",
    )
    parser.add_argument("--source-name", help="Base name used in output file names")
    parser.add_argument(
        "--catalog-template",
        default=str(skill_dir / "assets" / "商品图册模板.xlsx"),
        help="Path to 商品图册模板.xlsx",
    )
    parser.add_argument(
        "--category-template",
        default=str(skill_dir / "assets" / "商品图册分类模板.xlsx"),
        help="Path to 商品图册分类模板.xlsx",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    input_path = Path(args.input).resolve()
    out_dir = Path(args.out_dir).resolve() if args.out_dir else default_desktop().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    source_name = safe_filename(args.source_name or input_path.stem)

    catalog_template = Path(args.catalog_template).resolve()
    category_template = Path(args.category_template).resolve()
    if not catalog_template.exists():
        raise FileNotFoundError(f"catalog template not found: {catalog_template}")
    if not category_template.exists():
        raise FileNotFoundError(f"category template not found: {category_template}")

    products, warnings = load_products(input_path)
    catalog_output = out_dir / f"{source_name}_商品图册.xlsx"
    category_output = out_dir / f"{source_name}_商品图册分类模板.xlsx"
    write_catalog(catalog_template, catalog_output, products)
    write_categories(category_template, category_output, products)

    result = {
        "catalog": str(catalog_output),
        "categories": str(category_output),
        "product_count": len(products),
        "warning_count": len(warnings),
        "warnings": warnings,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
