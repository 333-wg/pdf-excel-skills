from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import sys
import time
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from description_zh import normalize_description_to_chinese, untranslated_description_lines


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()

try:
    import openpyxl
    from openpyxl.drawing.image import Image as ExcelImage
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from openpyxl.utils.units import pixels_to_EMU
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
CATEGORY_HEADERS = ["一级分类", "二级分类"]
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
SHEET1_WIDTH_LIMITS = {
    1: (24, 36),
    2: (18, 30),
    3: (16, 24),
    4: (12, 16),
    5: (36, 58),
    6: (20, 38),
}
SHEET1_IMAGE_START_COLUMN = 7
SHEET1_IMAGE_COLUMN_MIN_WIDTH = 24
SHEET1_IMAGE_COLUMN_PADDING_PIXELS = 12
SHEET1_IMAGE_MAX_WIDTH_PIXELS = 220
SHEET1_IMAGE_MAX_HEIGHT_PIXELS = 160
EXCEL_COLUMN_WIDTH_PIXEL_RATIO = 7
EXCEL_ROW_HEIGHT_POINT_RATIO = 0.75
EXCEL_POINT_EMU_RATIO = 12700


def now() -> float:
    return time.perf_counter()


def elapsed(start: float) -> float:
    return round(time.perf_counter() - start, 4)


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
    source_sheet = product.get("source_sheet")
    source_sheet_clean = clean_text(source_sheet)
    if source_sheet_clean and len(parts) == 1 and clean_text(parts[0]) == source_sheet_clean:
        return [str(source_sheet)][:2]
    return [clean_text(part) for part in parts if clean_text(part)][:2]


def category_to_text(category_path: list[str]) -> str:
    return "/".join(category_path)


def normalize_description(value: Any) -> str:
    return normalize_description_to_chinese(value)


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
    for item in values:
        path, metadata = normalize_image_record(item, base_dir)
        if path is None:
            continue
        if path.suffix.lower() not in IMAGE_EXTENSIONS:
            continue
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
        description = normalize_description(raw.get("description") or raw.get("商品描述"))
        for line in untranslated_description_lines(description):
            warnings.append(f"{name} 商品描述可能仍含未翻译外文，请人工确认：{line}")
        products.append(
            {
                "name": name,
                "category_path": category_path,
                "model": clean_text(raw.get("model") or raw.get("商品型号")),
                "price": raw.get("price") if raw.get("price") is not None else raw.get("商品价格", ""),
                "description": description,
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


def image_column_width(pixel_width: int) -> float:
    if pixel_width <= 0:
        return SHEET1_IMAGE_COLUMN_MIN_WIDTH
    return max(
        SHEET1_IMAGE_COLUMN_MIN_WIDTH,
        (pixel_width + SHEET1_IMAGE_COLUMN_PADDING_PIXELS) / EXCEL_COLUMN_WIDTH_PIXEL_RATIO,
    )


def image_row_height(pixel_height: int) -> float:
    if pixel_height <= 0:
        return 0
    return pixel_height * EXCEL_ROW_HEIGHT_POINT_RATIO + 16


def row_height_to_emu(height_points: float | None) -> int:
    return max(1, int(round(float(height_points or 15) * EXCEL_POINT_EMU_RATIO)))


def column_width_to_emu(width: float | None) -> int:
    pixels = int(round(float(width or SHEET1_IMAGE_COLUMN_MIN_WIDTH) * EXCEL_COLUMN_WIDTH_PIXEL_RATIO))
    return max(1, pixels_to_EMU(pixels))


def fit_image_size(pixel_width: int, pixel_height: int) -> tuple[int, int]:
    if pixel_width <= 0 or pixel_height <= 0:
        return 0, 0
    scale = min(
        SHEET1_IMAGE_MAX_WIDTH_PIXELS / pixel_width,
        SHEET1_IMAGE_MAX_HEIGHT_PIXELS / pixel_height,
        1.0,
    )
    return max(1, int(round(pixel_width * scale))), max(1, int(round(pixel_height * scale)))


def centered_image_anchor(sheet, row_index: int, col_index: int, image_width: int, image_height: int) -> TwoCellAnchor:
    col_letter = openpyxl.utils.get_column_letter(col_index)
    row_height_emu = row_height_to_emu(sheet.row_dimensions[row_index].height)
    col_width_emu = column_width_to_emu(sheet.column_dimensions[col_letter].width)
    image_width_emu = min(pixels_to_EMU(max(1, image_width)), col_width_emu)
    image_height_emu = min(pixels_to_EMU(max(1, image_height)), row_height_emu)
    col_offset = max(0, int(round((col_width_emu - image_width_emu) / 2)))
    row_offset = max(0, int(round((row_height_emu - image_height_emu) / 2)))
    return TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=col_index - 1, row=row_index - 1, colOff=col_offset, rowOff=row_offset),
        to=AnchorMarker(
            col=col_index - 1,
            row=row_index - 1,
            colOff=col_offset + image_width_emu,
            rowOff=row_offset + image_height_emu,
        ),
    )


def inspect_catalog_image_layout(workbook_path: Path) -> dict[str, Any]:
    with zipfile.ZipFile(workbook_path) as workbook_zip:
        drawing_names = [
            name
            for name in workbook_zip.namelist()
            if name.startswith("xl/drawings/drawing") and name.endswith(".xml")
        ]
        media_count = len([name for name in workbook_zip.namelist() if name.startswith("xl/media/")])
        image_count = 0
        one_cell_anchor_count = 0
        two_cell_anchor_count = 0
        edit_as_two_cell_count = 0
        same_cell_anchor_count = 0
        max_display_width = 0
        max_display_height = 0
        oversized_display_count = 0

        for drawing_name in drawing_names:
            drawing_xml = workbook_zip.read(drawing_name).decode("utf-8")
            edit_as_two_cell_count += drawing_xml.count('editAs="twoCell"')
            root = ET.fromstring(drawing_xml)
            for anchor in root.iter():
                if anchor.tag.endswith("oneCellAnchor"):
                    one_cell_anchor_count += 1
                    image_count += 1
                    continue
                if not anchor.tag.endswith("twoCellAnchor"):
                    continue
                two_cell_anchor_count += 1
                image_count += 1
                from_marker = next((child for child in anchor if child.tag.endswith("from")), None)
                to_marker = next((child for child in anchor if child.tag.endswith("to")), None)
                if from_marker is None or to_marker is None:
                    continue

                def marker_int(marker: Any, name: str) -> int:
                    child = next((item for item in marker if item.tag.endswith(name)), None)
                    return int(child.text or 0) if child is not None else 0

                from_col = marker_int(from_marker, "col")
                from_row = marker_int(from_marker, "row")
                to_col = marker_int(to_marker, "col")
                to_row = marker_int(to_marker, "row")
                from_col_off = marker_int(from_marker, "colOff")
                from_row_off = marker_int(from_marker, "rowOff")
                to_col_off = marker_int(to_marker, "colOff")
                to_row_off = marker_int(to_marker, "rowOff")
                if from_col == to_col and from_row == to_row:
                    same_cell_anchor_count += 1
                display_width = max(0, round((to_col_off - from_col_off) / 9525))
                display_height = max(0, round((to_row_off - from_row_off) / 9525))
                max_display_width = max(max_display_width, display_width)
                max_display_height = max(max_display_height, display_height)
                if display_width > SHEET1_IMAGE_MAX_WIDTH_PIXELS or display_height > SHEET1_IMAGE_MAX_HEIGHT_PIXELS:
                    oversized_display_count += 1

    return {
        "image_count": image_count,
        "media_count": media_count,
        "one_cell_anchor_count": one_cell_anchor_count,
        "two_cell_anchor_count": two_cell_anchor_count,
        "edit_as_two_cell_count": edit_as_two_cell_count,
        "same_cell_anchor_count": same_cell_anchor_count,
        "max_display_width_pixels": max_display_width,
        "max_display_height_pixels": max_display_height,
        "oversized_display_count": oversized_display_count,
        "preview_max_width_pixels": SHEET1_IMAGE_MAX_WIDTH_PIXELS,
        "preview_max_height_pixels": SHEET1_IMAGE_MAX_HEIGHT_PIXELS,
    }


def apply_sheet1_layout(
    sheet,
    products: list[dict[str, Any]],
    image_sizes: list[list[tuple[int, int]]],
) -> None:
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
        row_image_height = 0
        if row_index > 1:
            row_image_height = max((height for _, height in image_sizes[row_index - 2]), default=0)
        sheet.row_dimensions[row_index].height = max(24, max_lines * 18 + 8, image_row_height(row_image_height))

    max_image_count = max((len(sizes) for sizes in image_sizes), default=0)
    for col_index in range(SHEET1_IMAGE_START_COLUMN, SHEET1_IMAGE_START_COLUMN + max_image_count):
        col_letter = openpyxl.utils.get_column_letter(col_index)
        image_offset = col_index - SHEET1_IMAGE_START_COLUMN
        max_image_width = max(
            (
                sizes[image_offset][0]
                for sizes in image_sizes
                if len(sizes) > image_offset
            ),
            default=0,
        )
        sheet.column_dimensions[col_letter].width = image_column_width(max_image_width)
    sheet.row_dimensions[1].height = max(sheet.row_dimensions[1].height or 0, 26)


def write_catalog(
    template_path: Path,
    output_path: Path,
    products: list[dict[str, Any]],
) -> dict[str, float]:
    timings: dict[str, float] = {}
    step = now()
    shutil.copyfile(template_path, output_path)
    workbook = openpyxl.load_workbook(output_path)
    sheet1 = workbook["Sheet1"]
    validate_headers(sheet1, CATALOG_HEADERS, "商品图册 Sheet1")
    timings["load_catalog_template_seconds"] = elapsed(step)

    step = now()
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
    timings["write_catalog_cells_seconds"] = elapsed(step)

    image_sizes: list[list[tuple[int, int]]] = [[] for _ in products]
    image_objects: list[list[ExcelImage]] = [[] for _ in products]
    for row_index, product in enumerate(products, start=2):
        for image_path in product["images"]:
            image = ExcelImage(str(image_path))
            image_sizes[row_index - 2].append(fit_image_size(int(image.width or 0), int(image.height or 0)))
            image_objects[row_index - 2].append(image)

    step = now()
    apply_sheet1_layout(sheet1, products, image_sizes)
    timings["layout_catalog_seconds"] = elapsed(step)

    step = now()
    for row_index, product in enumerate(products, start=2):
        for image_index, image in enumerate(image_objects[row_index - 2]):
            image_offset = SHEET1_IMAGE_START_COLUMN + image_index
            display_width, display_height = image_sizes[row_index - 2][image_index]
            image.width = display_width
            image.height = display_height
            image.anchor = centered_image_anchor(sheet1, row_index, image_offset, display_width, display_height)
            sheet1.add_image(image)
    timings["embed_images_seconds"] = elapsed(step)
    step = now()
    workbook.save(output_path)
    timings["save_catalog_workbook_seconds"] = elapsed(step)
    return timings


def write_categories(
    template_path: Path,
    output_path: Path,
    products: list[dict[str, Any]],
) -> dict[str, float]:
    timings: dict[str, float] = {}
    step = now()
    shutil.copyfile(template_path, output_path)
    workbook = openpyxl.load_workbook(output_path)
    sheet = workbook["Sheet1"]
    validate_headers(sheet, CATEGORY_HEADERS, "商品图册分类 Sheet1")
    remove_columns_after(sheet, len(CATEGORY_HEADERS))
    clear_cells(sheet, 2, max(sheet.max_row, len(products) + 1, 200), 1, len(CATEGORY_HEADERS))

    categories: list[tuple[str, ...]] = []
    seen: set[tuple[str, ...]] = set()
    for product in products:
        category_path = tuple(product["category_path"])
        if not category_path or category_path in seen:
            continue
        seen.add(category_path)
        categories.append(category_path)

    for row_index, category_path in enumerate(categories, start=2):
        for col_index in range(1, len(CATEGORY_HEADERS) + 1):
            sheet.cell(row_index, col_index).value = (
                category_path[col_index - 1] if len(category_path) >= col_index else None
            )
    timings["write_categories_seconds"] = elapsed(step)

    step = now()
    workbook.save(output_path)
    timings["save_categories_workbook_seconds"] = elapsed(step)
    return timings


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
        "--skip-layout-check",
        action="store_true",
        help="Skip the post-save XML image layout inspection for trusted batch reruns.",
    )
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
    total_start = now()
    timings: dict[str, float] = {}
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

    step = now()
    products, warnings = load_products(input_path)
    timings["read_json_seconds"] = elapsed(step)
    catalog_output = out_dir / f"{source_name}_商品图册.xlsx"
    category_output = out_dir / f"{source_name}_商品图册分类模板.xlsx"
    timings.update(write_catalog(catalog_template, catalog_output, products))
    if args.skip_layout_check:
        catalog_image_check = {"skipped": True}
    else:
        step = now()
        catalog_image_check = inspect_catalog_image_layout(catalog_output)
        timings["inspect_catalog_image_layout_seconds"] = elapsed(step)
    timings.update(write_categories(category_template, category_output, products))
    timings["total_seconds"] = elapsed(total_start)

    result = {
        "catalog": str(catalog_output),
        "categories": str(category_output),
        "product_count": len(products),
        "catalog_image_check": catalog_image_check,
        "warning_count": len(warnings),
        "warnings": warnings,
        "timings": timings,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
