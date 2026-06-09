from __future__ import annotations

import argparse
import json
import math
import sys
import time
from pathlib import Path
from typing import Any


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()

try:
    from PIL import Image, ImageDraw, ImageFont, ImageOps
except ModuleNotFoundError as exc:
    missing = exc.name or "Pillow"
    print(
        "ERROR: missing Python dependency: "
        f"{missing}\n"
        "Use Codex bundled Python first. If this dependency is still missing, "
        "install the minimal dependencies into the active environment:\n"
        "  python -m pip install pillow\n",
        file=sys.stderr,
    )
    raise SystemExit(2)

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from image_audit import audit_cache_entry_is_fresh, audit_image


IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
EXCEL_ORIGINAL_SOURCE_TYPES = {"excel_embedded", "excel_cell_image", "excel_path_cell"}
PDF_TABLE_CELL_SOURCE_TYPES = {
    "pdf_table_cell_image",
    "pdf_quote_table_image",
    "pdf_table_image",
    "quote_table_image",
    "table_cell_image",
}
PDF_TABLE_LAYOUT_WORDS = {
    "pdf_table",
    "pdf_quote_table",
    "quote_table",
    "table_quote",
    "table_cell",
    "报价表",
    "表格报价",
}


def now() -> float:
    return time.perf_counter()


def elapsed(start: float) -> float:
    return round(time.perf_counter() - start, 4)


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    return " ".join(text.split()).strip()


def load_font(size: int) -> ImageFont.ImageFont:
    candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/arial.ttf",
    ]
    for candidate in candidates:
        try:
            if Path(candidate).exists():
                return ImageFont.truetype(candidate, size)
        except OSError:
            continue
    return ImageFont.load_default()


def text_width(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont) -> int:
    if not text:
        return 0
    left, _, right, _ = draw.textbbox((0, 0), text, font=font)
    return right - left


def wrap_text(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont, max_width: int) -> list[str]:
    text = clean_text(text)
    if not text:
        return [""]
    lines: list[str] = []
    current = ""
    for char in text:
        candidate = current + char
        if current and text_width(draw, candidate, font) > max_width:
            lines.append(current)
            current = char
        else:
            current = candidate
    if current:
        lines.append(current)
    return lines or [""]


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


def skips_image_content_audit(metadata: dict[str, Any]) -> bool:
    if metadata.get("skip_image_content_audit") is True:
        return True
    source_type = clean_text(metadata.get("source_type")).lower()
    return source_type in EXCEL_ORIGINAL_SOURCE_TYPES or is_pdf_table_cell_image(metadata)


def has_table_cell_evidence(metadata: dict[str, Any]) -> bool:
    if clean_text(metadata.get("source_cell") or metadata.get("table_cell")):
        return True
    row = clean_text(metadata.get("source_row") or metadata.get("table_row") or metadata.get("row"))
    col = clean_text(
        metadata.get("source_col")
        or metadata.get("source_column")
        or metadata.get("table_col")
        or metadata.get("table_column")
        or metadata.get("column_name")
    )
    return bool(row and col)


def is_pdf_table_cell_image(metadata: dict[str, Any]) -> bool:
    if not isinstance(metadata, dict) or not has_table_cell_evidence(metadata):
        return False
    source_type = clean_text(metadata.get("source_type")).lower()
    if source_type in PDF_TABLE_CELL_SOURCE_TYPES:
        return True
    layout = clean_text(metadata.get("source_layout") or metadata.get("layout") or metadata.get("source_context")).lower()
    return source_type.startswith("pdf") and any(word.lower() in layout for word in PDF_TABLE_LAYOUT_WORDS)


def review_source_label(source: dict[str, Any]) -> str:
    if not source:
        return ""
    source_type = clean_text(source.get("source_type")).lower()
    parts: list[str] = []
    if is_pdf_table_cell_image(source):
        parts.append("PDF表格图")
    elif source_type in EXCEL_ORIGINAL_SOURCE_TYPES:
        parts.append("Excel原图")
    elif source_type:
        parts.append(source_type)

    sheet = clean_text(source.get("source_sheet") or source.get("sheet"))
    if sheet:
        parts.append(f"sheet {sheet}")
    page = clean_text(source.get("source_page"))
    if page:
        parts.append(f"p{page}")

    cell = clean_text(source.get("source_cell") or source.get("table_cell"))
    if cell:
        parts.append(f"cell {cell}")
    row = clean_text(source.get("source_row") or source.get("table_row") or source.get("row"))
    col = clean_text(
        source.get("source_col")
        or source.get("source_column")
        or source.get("table_col")
        or source.get("table_column")
        or source.get("column_name")
    )
    if row:
        parts.append(f"row {row}")
    if col:
        parts.append(f"col {col}")

    crop = source.get("crop") or source.get("crop_box")
    if isinstance(crop, list) and len(crop) == 4:
        parts.append("crop " + ",".join(str(item) for item in crop))
    role = clean_text(source.get("asset_type") or source.get("role"))
    if role:
        parts.append(role)
    note = clean_text(source.get("note"))
    if note:
        parts.append(note)
    if is_pdf_table_cell_image(source):
        parts.append("允许内部文字/轻微水印")
    return "src " + " ".join(parts) if parts else ""


def normalize_images(value: Any, base_dir: Path) -> tuple[list[Path], list[dict[str, Any]]]:
    if value is None:
        return [], []
    raw_items = value if isinstance(value, list) else [value]
    paths: list[Path] = []
    sources: list[dict[str, Any]] = []
    for item in raw_items:
        path, metadata = normalize_image_record(item, base_dir)
        if path is None:
            continue
        if path.suffix.lower() not in IMAGE_EXTENSIONS:
            continue
        paths.append(path)
        sources.append(metadata)
    return paths, sources


def default_audit_cache_path(input_path: Path) -> Path:
    return input_path.with_suffix(input_path.suffix + ".image_audit_cache.json")


def load_audit_cache(input_path: Path, explicit_path: Path | None = None) -> dict[str, dict[str, Any]]:
    cache_path = explicit_path or default_audit_cache_path(input_path)
    if not cache_path.exists():
        return {}
    data = json.loads(cache_path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        return {}
    raw_images = data.get("images", data)
    if not isinstance(raw_images, dict):
        return {}
    cache: dict[str, dict[str, Any]] = {}
    for key, value in raw_images.items():
        if isinstance(value, dict):
            cache[str(Path(key).resolve())] = value
    return cache


def load_products(input_path: Path, audit_cache: dict[str, dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    audit_cache = audit_cache or {}
    data = json.loads(input_path.read_text(encoding="utf-8-sig"))
    raw_products = data.get("products", []) if isinstance(data, dict) else data
    if not isinstance(raw_products, list):
        raise ValueError("input JSON must be a list or an object with a products array")

    products: list[dict[str, Any]] = []
    for index, raw in enumerate(raw_products, start=1):
        if not isinstance(raw, dict):
            continue
        name = clean_text(raw.get("name") or raw.get("商品名称") or f"商品 {index}")
        images, image_sources = normalize_images(raw.get("images") or raw.get("商品图片"), input_path.parent)
        explicit_sources = raw.get("image_sources", [])
        if isinstance(explicit_sources, list) and explicit_sources:
            image_sources = explicit_sources
        image_audit = raw.get("image_audit", [])
        if not image_audit and images:
            image_audit = []
            for image_path in images:
                cached = audit_cache.get(str(image_path.resolve()), {})
                if cached and audit_cache_entry_is_fresh(image_path, cached):
                    image_audit.append(cached)
                else:
                    image_audit.append({})
        products.append(
            {
                "name": name,
                "images": images,
                "image_sources": image_sources,
                "image_audit": image_audit,
            }
        )
    if not products:
        raise ValueError("input JSON contains no products")
    return products


def open_thumbnail(path: Path, thumb_size: tuple[int, int]) -> Image.Image:
    try:
        with Image.open(path) as source:
            source = ImageOps.exif_transpose(source).convert("RGB")
            source.thumbnail(thumb_size, Image.Resampling.LANCZOS)
            canvas = Image.new("RGB", thumb_size, "white")
            left = (thumb_size[0] - source.width) // 2
            top = (thumb_size[1] - source.height) // 2
            canvas.paste(source, (left, top))
            return canvas
    except Exception:
        canvas = Image.new("RGB", thumb_size, (245, 245, 245))
        draw = ImageDraw.Draw(canvas)
        draw.rectangle((0, 0, thumb_size[0] - 1, thumb_size[1] - 1), outline=(180, 60, 60), width=2)
        return canvas


def build_review_sheet(
    products: list[dict[str, Any]],
    output_path: Path,
    columns: int,
    thumb_width: int,
    thumb_height: int,
) -> list[Path]:
    title_font = load_font(18)
    label_font = load_font(12)
    padding = 18
    gap = 18
    header_height = 54
    card_width = thumb_width + 2 * padding

    def record_at(product: dict[str, Any], key: str, index: int) -> dict[str, Any]:
        records = product.get(key, [])
        if isinstance(records, list) and 0 <= index - 1 < len(records) and isinstance(records[index - 1], dict):
            return records[index - 1]
        return {}

    def audit_record(image_path: Path | None, product: dict[str, Any], index: int) -> dict[str, Any]:
        existing = record_at(product, "image_audit", index)
        if existing and (image_path is None or audit_cache_entry_is_fresh(image_path, existing)):
            return existing
        source = record_at(product, "image_sources", index)
        if skips_image_content_audit(source):
            return {}
        if image_path is None:
            return {}
        try:
            return audit_image(image_path)
        except Exception:
            return {"flags": ["unreadable_image"]}

    def flag_label(audit: dict[str, Any]) -> str:
        flags = audit.get("flags", [])
        if not flags:
            return ""
        if not isinstance(flags, list):
            flags = [flags]
        return "flags " + "/".join(clean_text(flag) for flag in flags if clean_text(flag))

    cards: list[dict[str, Any]] = []
    for product in products:
        images = product["images"]
        if images:
            for image_index, image_path in enumerate(images, start=1):
                source = record_at(product, "image_sources", image_index)
                audit = audit_record(image_path, product, image_index)
                cards.append(
                    {
                        "name": product["name"],
                        "image_path": image_path,
                        "image_index": image_index,
                        "total_images": len(images),
                        "source": source,
                        "audit": audit,
                    }
                )
        else:
            cards.append(
                {
                    "name": product["name"],
                    "image_path": None,
                    "image_index": 0,
                    "total_images": 0,
                    "source": {},
                    "audit": {},
                }
            )

    def card_label_lines(card: dict[str, Any], draw_obj: ImageDraw.ImageDraw) -> list[tuple[str, tuple[int, int, int], int]]:
        image_path = card["image_path"]
        prefix = f"{card['image_index']}/{card['total_images']} " if image_path is not None else ""
        lines: list[tuple[str, tuple[int, int, int], int]] = []
        for line in wrap_text(draw_obj, prefix + card["name"], label_font, thumb_width):
            lines.append((line, (25, 25, 25), 18))
        if image_path is not None:
            for line in wrap_text(draw_obj, image_path.name, label_font, thumb_width):
                lines.append((line, (95, 95, 95), 16))
        for line in wrap_text(draw_obj, review_source_label(card["source"]), label_font, thumb_width):
            if line:
                lines.append((line, (75, 75, 75), 16))
        flags = flag_label(card["audit"])
        for line in wrap_text(draw_obj, flags, label_font, thumb_width):
            if line:
                lines.append((line, (175, 60, 60), 16))
        return lines

    def card_label_height(card: dict[str, Any]) -> int:
        probe = Image.new("RGB", (1, 1), "white")
        probe_draw = ImageDraw.Draw(probe)
        return max(56, sum(line_height for _, _, line_height in card_label_lines(card, probe_draw)) + 8)

    label_heights = [card_label_height(card) for card in cards]
    card_height = thumb_height + max(label_heights, default=56) + 2 * padding

    def height_for_rows(row_count: int) -> int:
        return header_height + row_count * card_height + (row_count + 1) * gap

    max_canvas_height = 65000
    max_rows_per_page = max(1, (max_canvas_height - header_height - gap) // (card_height + gap))
    while max_rows_per_page > 1 and height_for_rows(max_rows_per_page) > max_canvas_height:
        max_rows_per_page -= 1

    cards_per_page = max(1, max_rows_per_page * columns)
    page_count = max(1, math.ceil(len(cards) / cards_per_page))

    def output_for_page(page_index: int) -> Path:
        if page_count == 1:
            return output_path
        return output_path.with_name(f"{output_path.stem}_第{page_index:03d}页{output_path.suffix}")

    def render_page(page_cards: list[dict[str, Any]], page_output: Path, page_index: int) -> None:
        rows = max(1, math.ceil(len(page_cards) / columns))
        width = columns * card_width + (columns + 1) * gap
        height = height_for_rows(rows)
        sheet = Image.new("RGB", (width, height), "white")
        draw = ImageDraw.Draw(sheet)
        title = "商品图片复核联系表" if page_count == 1 else f"商品图片复核联系表 {page_index}/{page_count}"
        draw.text((gap, 18), title, fill=(20, 20, 20), font=title_font)
        draw.text(
            (gap + 230, 22),
            "检查：错图、漏副图、右侧蓝条/文字、相邻产品残边、水印、边框、背景边角料",
            fill=(95, 95, 95),
            font=label_font,
        )

        for card_index, card in enumerate(page_cards):
            image_path = card["image_path"]
            row = card_index // columns
            col = card_index % columns
            x = gap + col * (card_width + gap)
            y = header_height + gap + row * (card_height + gap)
            draw.rectangle((x, y, x + card_width, y + card_height), outline=(218, 218, 218), width=1)

            image_box_x = x + padding
            image_box_y = y + padding
            if image_path is None:
                draw.rectangle(
                    (image_box_x, image_box_y, image_box_x + thumb_width, image_box_y + thumb_height),
                    fill=(246, 246, 246),
                    outline=(210, 210, 210),
                )
                draw.text((image_box_x + 18, image_box_y + 18), "无图片", fill=(120, 120, 120), font=label_font)
            else:
                thumb = open_thumbnail(image_path, (thumb_width, thumb_height))
                sheet.paste(thumb, (image_box_x, image_box_y))
                draw.rectangle(
                    (image_box_x, image_box_y, image_box_x + thumb_width, image_box_y + thumb_height),
                    outline=(225, 225, 225),
                )

            label_y = image_box_y + thumb_height + 8
            for line, fill, line_height in card_label_lines(card, draw):
                draw.text((image_box_x, label_y), line, fill=fill, font=label_font)
                label_y += line_height

        page_output.parent.mkdir(parents=True, exist_ok=True)
        if page_output.suffix.lower() in {".jpg", ".jpeg"}:
            sheet.save(page_output, quality=92, optimize=True)
        else:
            sheet.save(page_output)

    outputs: list[Path] = []
    for page_index in range(1, page_count + 1):
        start = (page_index - 1) * cards_per_page
        page_cards = cards[start : start + cards_per_page]
        page_output = output_for_page(page_index)
        render_page(page_cards, page_output, page_index)
        outputs.append(page_output)
    return outputs


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Create a contact sheet for reviewing product images before Excel generation."
    )
    parser.add_argument("--input", required=True, help="UTF-8 JSON file with a products array")
    parser.add_argument("--out", help="Output image path. Defaults to <input>_图片复核联系表.jpg")
    parser.add_argument("--columns", type=int, default=4, help="Number of columns in the sheet")
    parser.add_argument("--thumb-width", type=int, default=220, help="Thumbnail box width")
    parser.add_argument("--thumb-height", type=int, default=170, help="Thumbnail box height")
    parser.add_argument(
        "--audit-cache",
        help="Optional audit cache JSON. Defaults to <input>.image_audit_cache.json when present.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    total_start = now()
    timings: dict[str, float] = {}
    parser = build_parser()
    args = parser.parse_args(argv)
    input_path = Path(args.input).resolve()
    output_path = (
        Path(args.out).resolve()
        if args.out
        else input_path.with_name(f"{input_path.stem}_图片复核联系表.jpg").resolve()
    )
    step = now()
    audit_cache = load_audit_cache(input_path, Path(args.audit_cache).resolve() if args.audit_cache else None)
    products = load_products(input_path, audit_cache)
    timings["read_json_seconds"] = elapsed(step)
    timings["audit_cache_entries"] = len(audit_cache)
    step = now()
    review_sheets = build_review_sheet(
        products,
        output_path,
        max(1, args.columns),
        max(80, args.thumb_width),
        max(80, args.thumb_height),
    )
    timings["build_review_sheet_seconds"] = elapsed(step)
    timings["total_seconds"] = elapsed(total_start)
    print(
        json.dumps(
            {
                "review_sheet": str(review_sheets[0]),
                "review_sheets": [str(path) for path in review_sheets],
                "review_sheet_count": len(review_sheets),
                "product_count": len(products),
                "timings": timings,
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
