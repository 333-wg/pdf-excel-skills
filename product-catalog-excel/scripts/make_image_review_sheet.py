from __future__ import annotations

import argparse
import json
import math
import sys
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

from image_audit import audit_image


IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}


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


def normalize_images(value: Any, base_dir: Path) -> tuple[list[Path], list[dict[str, Any]]]:
    if value is None:
        return [], []
    raw_items = value if isinstance(value, list) else [value]
    paths: list[Path] = []
    sources: list[dict[str, Any]] = []
    seen: set[Path] = set()
    for item in raw_items:
        path, metadata = normalize_image_record(item, base_dir)
        if path is None:
            continue
        if path.suffix.lower() not in IMAGE_EXTENSIONS or path in seen:
            continue
        seen.add(path)
        paths.append(path)
        sources.append(metadata)
    return paths, sources


def load_products(input_path: Path) -> list[dict[str, Any]]:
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
        products.append(
            {
                "name": name,
                "images": images,
                "image_sources": image_sources,
                "image_audit": raw.get("image_audit", []),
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
) -> None:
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

    def source_label(source: dict[str, Any]) -> str:
        if not source:
            return ""
        parts = []
        page = source.get("source_page")
        if page:
            parts.append(f"p{page}")
        crop = source.get("crop")
        if isinstance(crop, list) and len(crop) == 4:
            parts.append("crop " + ",".join(str(item) for item in crop))
        role = clean_text(source.get("role"))
        if role:
            parts.append(role)
        note = clean_text(source.get("note"))
        if note:
            parts.append(note)
        return "src " + " ".join(parts) if parts else ""

    def audit_record(image_path: Path | None, product: dict[str, Any], index: int) -> dict[str, Any]:
        existing = record_at(product, "image_audit", index)
        if existing:
            return existing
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
        for line in wrap_text(draw_obj, source_label(card["source"]), label_font, thumb_width):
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

    rows = max(1, math.ceil(len(cards) / columns))
    width = columns * card_width + (columns + 1) * gap
    height = header_height + rows * card_height + (rows + 1) * gap
    sheet = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(sheet)
    draw.text((gap, 18), "商品图片复核联系表", fill=(20, 20, 20), font=title_font)
    draw.text(
        (gap + 180, 22),
        "检查：错图、漏副图、右侧蓝条/文字、相邻产品残边、水印、边框、背景边角料",
        fill=(95, 95, 95),
        font=label_font,
    )

    for card_index, card in enumerate(cards):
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
            filename = ""
        else:
            thumb = open_thumbnail(image_path, (thumb_width, thumb_height))
            sheet.paste(thumb, (image_box_x, image_box_y))
            draw.rectangle(
                (image_box_x, image_box_y, image_box_x + thumb_width, image_box_y + thumb_height),
                outline=(225, 225, 225),
            )
            filename = image_path.name

        label_y = image_box_y + thumb_height + 8
        for line, fill, line_height in card_label_lines(card, draw):
            draw.text((image_box_x, label_y), line, fill=fill, font=label_font)
            label_y += line_height

    output_path.parent.mkdir(parents=True, exist_ok=True)
    if output_path.suffix.lower() in {".jpg", ".jpeg"}:
        sheet.save(output_path, quality=92, optimize=True)
    else:
        sheet.save(output_path)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Create a contact sheet for reviewing product images before Excel generation."
    )
    parser.add_argument("--input", required=True, help="UTF-8 JSON file with a products array")
    parser.add_argument("--out", help="Output image path. Defaults to <input>_图片复核联系表.jpg")
    parser.add_argument("--columns", type=int, default=4, help="Number of columns in the sheet")
    parser.add_argument("--thumb-width", type=int, default=220, help="Thumbnail box width")
    parser.add_argument("--thumb-height", type=int, default=170, help="Thumbnail box height")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    input_path = Path(args.input).resolve()
    output_path = (
        Path(args.out).resolve()
        if args.out
        else input_path.with_name(f"{input_path.stem}_图片复核联系表.jpg").resolve()
    )
    products = load_products(input_path)
    build_review_sheet(
        products,
        output_path,
        max(1, args.columns),
        max(80, args.thumb_width),
        max(80, args.thumb_height),
    )
    print(json.dumps({"review_sheet": str(output_path), "product_count": len(products)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
