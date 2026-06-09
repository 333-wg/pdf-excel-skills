from __future__ import annotations

import argparse
from collections import deque
import json
import re
import sys
from pathlib import Path
from typing import Iterable


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()


MAX_VISUAL_CROP_ATTEMPTS = 2
CROP_RETRY_FLAGS = {
    "small_image",
    "small_side",
    "extreme_aspect_ratio",
    "blank_or_single_color",
    "tiny_content_region",
}


def import_pillow():
    try:
        from PIL import Image, ImageOps

        return Image, ImageOps
    except ModuleNotFoundError:
        print(
            "ERROR: missing Python dependency: pillow\n"
            "Use Codex bundled Python first. If this dependency is missing, install it locally:\n"
            "  python -m pip install --target .deps-python pillow\n"
            "Then run with PYTHONPATH=.deps-python.",
            file=sys.stderr,
        )
        raise SystemExit(2)


def import_fitz():
    try:
        import fitz

        return fitz
    except ModuleNotFoundError:
        print(
            "ERROR: missing Python dependency: pymupdf\n"
            "Use Codex bundled Python first. If this dependency is missing, install it locally:\n"
            "  python -m pip install --target .deps-python pymupdf\n"
            "Then run with PYTHONPATH=.deps-python.",
            file=sys.stderr,
        )
        raise SystemExit(2)


def extract_page_images(fitz, doc, page, page_index: int, images_dir: Path) -> list[dict]:
    page_images = []
    seen_xrefs: set[int] = set()
    images_dir.mkdir(parents=True, exist_ok=True)
    for image_index, image_info in enumerate(page.get_images(full=True), start=1):
        xref = image_info[0]
        if xref in seen_xrefs:
            continue
        seen_xrefs.add(xref)
        extracted = doc.extract_image(xref)
        image_bytes = extracted.get("image")
        if not image_bytes:
            continue
        extension = extracted.get("ext") or "png"
        width = int(extracted.get("width") or 0)
        height = int(extracted.get("height") or 0)
        image_path = images_dir / f"page_{page_index + 1:02d}_img_{image_index:02d}.{extension}"
        image_path.write_bytes(image_bytes)
        page_rects = []
        for rect in page.get_image_rects(xref):
            page_rects.append([float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)])
        page_images.append(
            {
                "xref": xref,
                "path": str(image_path),
                "width": width,
                "height": height,
                "extension": extension,
                "is_tiny_or_line_art": width * height < 2_500 or min(width, height) < 8,
                "page_rects": page_rects,
            }
        )
    return page_images


def extract_text_blocks(page) -> list[dict]:
    blocks = []
    for block in page.get_text("blocks"):
        if len(block) < 5:
            continue
        text = " ".join(str(block[4]).split())
        if not text:
            continue
        blocks.append(
            {
                "text": text,
                "bbox": [float(block[0]), float(block[1]), float(block[2]), float(block[3])],
            }
        )
    return blocks


MODEL_LABEL_RE = re.compile(
    r"(?:model|item\s*no\.?|sku|货号|型号|编号)\s*[:：]?\s*([A-Z0-9][A-Z0-9._/-]{2,})",
    re.IGNORECASE,
)


def extract_model_candidates(text: str) -> list[dict]:
    candidates = []
    seen = set()
    for match in MODEL_LABEL_RE.finditer(text):
        value = match.group(1).strip(" .,:;，。；：")
        if value and value not in seen:
            seen.add(value)
            candidates.append({"value": value, "source": "labeled_text", "confidence": 0.86})
    return candidates


def is_probably_full_page_image(
    page_width: float,
    page_height: float,
    embedded_images: list[dict],
) -> bool:
    if len(embedded_images) != 1:
        return False
    image = embedded_images[0]
    width = int(image.get("width") or 0)
    height = int(image.get("height") or 0)
    if width <= 0 or height <= 0 or page_width <= 0 or page_height <= 0:
        return False
    page_aspect = page_width / page_height
    image_aspect = width / height
    return abs(page_aspect - image_aspect) / max(page_aspect, 0.01) < 0.08


def _is_card_background_pixel(pixel: tuple[int, int, int]) -> bool:
    red, green, blue = pixel
    return (
        210 <= red <= 252
        and 215 <= green <= 253
        and 222 <= blue <= 255
        and max(pixel) < 254
        and blue >= red + 2
    )


def _is_white_card_pixel(pixel: tuple[int, int, int]) -> bool:
    red, green, blue = pixel
    return red >= 245 and green >= 245 and blue >= 245


def _connected_components(
    mask: list[bytearray],
    min_pixels: int,
) -> Iterable[tuple[int, int, int, int, int]]:
    if not mask:
        return
    height = len(mask)
    width = len(mask[0])
    visited = [bytearray(width) for _ in range(height)]
    for start_y in range(height):
        row = mask[start_y]
        for start_x in range(width):
            if not row[start_x] or visited[start_y][start_x]:
                continue
            queue = deque([(start_x, start_y)])
            visited[start_y][start_x] = 1
            min_x = max_x = start_x
            min_y = max_y = start_y
            pixels = 0
            while queue:
                x, y = queue.popleft()
                pixels += 1
                if x < min_x:
                    min_x = x
                if x > max_x:
                    max_x = x
                if y < min_y:
                    min_y = y
                if y > max_y:
                    max_y = y
                for nx, ny in ((x + 1, y), (x - 1, y), (x, y + 1), (x, y - 1)):
                    if (
                        0 <= nx < width
                        and 0 <= ny < height
                        and mask[ny][nx]
                        and not visited[ny][nx]
                    ):
                        visited[ny][nx] = 1
                        queue.append((nx, ny))
            if pixels >= min_pixels:
                yield min_x, min_y, max_x + 1, max_y + 1, pixels


def _scale_box(
    box: tuple[int, int, int, int],
    scale_x: float,
    scale_y: float,
    image_size: tuple[int, int],
    padding: int = 0,
) -> tuple[int, int, int, int]:
    width, height = image_size
    left, top, right, bottom = box
    return (
        max(0, int(left * scale_x) - padding),
        max(0, int(top * scale_y) - padding),
        min(width, int(right * scale_x) + padding),
        min(height, int(bottom * scale_y) + padding),
    )


def find_visual_card_boxes(image) -> list[tuple[int, int, int, int]]:
    width, height = image.size
    if width <= 0 or height <= 0:
        return []
    scan_width = min(520, width)
    scan_height = max(1, round(height * scan_width / width))
    scanner = image.resize((scan_width, scan_height))
    pixels = scanner.load()
    mask_specs = (
        (_is_card_background_pixel, 0.30, False),
        (_is_white_card_pixel, 0.55, True),
    )
    boxes = []
    for predicate, min_fill_ratio, merge_fragments in mask_specs:
        branch_boxes = []
        mask = []
        for y in range(scan_height):
            row = bytearray(scan_width)
            for x in range(scan_width):
                if predicate(pixels[x, y]):
                    row[x] = 1
            mask.append(row)

        min_pixels = max(80, int(scan_width * scan_height * 0.002))
        for left, top, right, bottom, pixels_count in _connected_components(mask, min_pixels):
            box_width = right - left
            box_height = bottom - top
            if box_width < scan_width * 0.12 or box_height < scan_height * 0.05:
                continue
            if merge_fragments and (
                left <= 2
                or top <= 2
                or right >= scan_width - 2
                or bottom >= scan_height - 2
                or (box_width * box_height) > scan_width * scan_height * 0.75
            ):
                continue
            fill_ratio = pixels_count / max(box_width * box_height, 1)
            if fill_ratio < min_fill_ratio:
                continue
            branch_boxes.append(
                _scale_box(
                    (left, top, right, bottom),
                    width / scan_width,
                    height / scan_height,
                    image.size,
                    padding=max(4, min(width, height) // 180),
                )
            )
        if merge_fragments:
            branch_boxes = _merge_nearby_card_fragments(branch_boxes)
        boxes.extend(branch_boxes)

    boxes = _dedupe_boxes(boxes)
    boxes.sort(key=lambda item: (item[1], item[0]))
    return boxes


def _box_contains(
    outer: tuple[int, int, int, int],
    inner: tuple[int, int, int, int],
    tolerance: int = 8,
) -> bool:
    return (
        outer[0] <= inner[0] + tolerance
        and outer[1] <= inner[1] + tolerance
        and outer[2] >= inner[2] - tolerance
        and outer[3] >= inner[3] - tolerance
    )


def _dedupe_boxes(boxes: list[tuple[int, int, int, int]]) -> list[tuple[int, int, int, int]]:
    kept: list[tuple[int, int, int, int]] = []
    for box in sorted(boxes, key=lambda item: (item[2] - item[0]) * (item[3] - item[1]), reverse=True):
        if any(_box_contains(existing, box) for existing in kept):
            continue
        kept.append(box)
    return kept


def _vertical_overlap_ratio(
    a: tuple[int, int, int, int],
    b: tuple[int, int, int, int],
) -> float:
    overlap = max(0, min(a[3], b[3]) - max(a[1], b[1]))
    return overlap / max(1, min(a[3] - a[1], b[3] - b[1]))


def _merge_nearby_card_fragments(
    boxes: list[tuple[int, int, int, int]]
) -> list[tuple[int, int, int, int]]:
    remaining = list(boxes)
    changed = True
    while changed:
        changed = False
        merged: list[tuple[int, int, int, int]] = []
        used = [False] * len(remaining)
        for index, box in enumerate(remaining):
            if used[index]:
                continue
            current = box
            used[index] = True
            for other_index in range(index + 1, len(remaining)):
                other = remaining[other_index]
                if used[other_index]:
                    continue
                horizontal_gap = max(0, max(current[0], other[0]) - min(current[2], other[2]))
                min_height = min(current[3] - current[1], other[3] - other[1])
                if _vertical_overlap_ratio(current, other) > 0.82 and horizontal_gap <= max(10, min_height * 0.06):
                    current = (
                        min(current[0], other[0]),
                        min(current[1], other[1]),
                        max(current[2], other[2]),
                        max(current[3], other[3]),
                    )
                    used[other_index] = True
                    changed = True
            merged.append(current)
        remaining = merged
    return remaining


def _estimate_card_background(crop) -> tuple[int, int, int]:
    if hasattr(crop, "get_flattened_data"):
        pixels = crop.get_flattened_data()
    else:
        pixels = crop.getdata()
    red = green = blue = count = 0
    for pixel in pixels:
        if _is_card_background_pixel(pixel):
            red += pixel[0]
            green += pixel[1]
            blue += pixel[2]
            count += 1
    if count:
        return red // count, green // count, blue // count
    return crop.getpixel((0, 0))


def _foreground_mask(crop) -> list[bytearray]:
    width, height = crop.size
    background = _estimate_card_background(crop)
    pixels = crop.load()
    mask = []
    for y in range(height):
        row = bytearray(width)
        for x in range(width):
            red, green, blue = pixels[x, y]
            max_channel = max(red, green, blue)
            min_channel = min(red, green, blue)
            contrast = max(abs(red - background[0]), abs(green - background[1]), abs(blue - background[2]))
            saturation = max_channel - min_channel
            if contrast > 28 and (max_channel < 218 or saturation > 24):
                row[x] = 1
        mask.append(row)
    return mask


def find_product_box_in_card(
    image,
    card_box: tuple[int, int, int, int],
) -> tuple[int, int, int, int] | None:
    left, top, right, bottom = card_box
    card_width = right - left
    card_height = bottom - top
    if card_width <= 0 or card_height <= 0:
        return None

    card = image.crop(card_box)
    scan_width = min(360, card_width)
    scan_height = max(1, round(card_height * scan_width / card_width))
    scanner = card.resize((scan_width, scan_height))
    mask = _foreground_mask(scanner)
    min_pixels = max(20, int(scan_width * scan_height * 0.0012))
    components = []
    for comp_left, comp_top, comp_right, comp_bottom, pixels_count in _connected_components(mask, min_pixels):
        comp_width = comp_right - comp_left
        comp_height = comp_bottom - comp_top
        if comp_width < 8 or comp_height < 8:
            continue
        aspect = max(comp_width / comp_height, comp_height / comp_width)
        if aspect > 8:
            continue
        bbox_area = comp_width * comp_height
        if bbox_area < scan_width * scan_height * 0.002:
            continue
        density = pixels_count / max(bbox_area, 1)
        if density < 0.04:
            continue
        if bbox_area > scan_width * scan_height * 0.55 and density < 0.18:
            continue
        if comp_top < scan_height * 0.34 and comp_height < scan_height * 0.18:
            continue
        score = pixels_count + bbox_area * 0.02
        components.append(
            {
                "box": (comp_left, comp_top, comp_right, comp_bottom),
                "pixels": pixels_count,
                "bbox_area": bbox_area,
                "density": density,
                "score": score,
            }
        )
    if not components:
        return None

    components.sort(key=lambda item: item["score"], reverse=True)
    best = components[0]
    best_left, best_top, best_right, best_bottom = best["box"]
    union_left, union_top, union_right, union_bottom = best["box"]
    expansion_x = scan_width * 0.10
    expansion_y = scan_height * 0.10
    for component in components[1:]:
        comp_left, comp_top, comp_right, comp_bottom = component["box"]
        if component["score"] < best["score"] * 0.25:
            continue
        if component["density"] < 0.08:
            continue
        overlaps_expanded_best = not (
            comp_right < best_left - expansion_x
            or comp_left > best_right + expansion_x
            or comp_bottom < best_top - expansion_y
            or comp_top > best_bottom + expansion_y
        )
        if not overlaps_expanded_best:
            continue
        union_left = min(union_left, comp_left)
        union_top = min(union_top, comp_top)
        union_right = max(union_right, comp_right)
        union_bottom = max(union_bottom, comp_bottom)

    padding = max(6, int(min(card_width, card_height) * 0.035))
    product_box = _scale_box(
        (union_left, union_top, union_right, union_bottom),
        card_width / scan_width,
        card_height / scan_height,
        (card_width, card_height),
        padding=padding,
    )
    prod_left, prod_top, prod_right, prod_bottom = product_box
    if (prod_right - prod_left) * (prod_bottom - prod_top) > card_width * card_height * 0.70:
        return None
    return (
        left + prod_left,
        top + prod_top,
        left + prod_right,
        top + prod_bottom,
    )


def audit_crop_image(crop) -> list[str]:
    from image_audit import audit_dimensions, audit_visual_content

    width, height = crop.size
    flags = audit_dimensions(width, height)
    flags.extend(audit_visual_content(crop))
    return flags


def requires_retry(flags: list[str]) -> bool:
    return any(flag in CROP_RETRY_FLAGS for flag in flags)


def expand_crop_for_retry(
    crop_box: tuple[int, int, int, int],
    card_box: tuple[int, int, int, int],
) -> tuple[int, int, int, int]:
    left, top, right, bottom = crop_box
    card_left, card_top, card_right, card_bottom = card_box
    width = right - left
    height = bottom - top
    if width <= 0 or height <= 0:
        return crop_box

    target_width = max(width, 180)
    target_height = max(height, 120)
    if width / max(height, 1) > 4:
        target_height = max(target_height, int(width / 3.2))
    if height / max(width, 1) > 4:
        target_width = max(target_width, int(height / 3.2))
    if target_width * target_height < 30_000:
        scale = (30_000 / max(target_width * target_height, 1)) ** 0.5
        target_width = int(target_width * scale) + 1
        target_height = int(target_height * scale) + 1

    target_width = min(target_width, card_right - card_left)
    target_height = min(target_height, card_bottom - card_top)
    center_x = (left + right) / 2
    center_y = (top + bottom) / 2

    retry_left = int(round(center_x - target_width / 2))
    retry_top = int(round(center_y - target_height / 2))
    retry_right = retry_left + int(target_width)
    retry_bottom = retry_top + int(target_height)

    if retry_left < card_left:
        retry_right += card_left - retry_left
        retry_left = card_left
    if retry_top < card_top:
        retry_bottom += card_top - retry_top
        retry_top = card_top
    if retry_right > card_right:
        retry_left -= retry_right - card_right
        retry_right = card_right
    if retry_bottom > card_bottom:
        retry_top -= retry_bottom - card_bottom
        retry_bottom = card_bottom

    retry_left = max(card_left, retry_left)
    retry_top = max(card_top, retry_top)
    retry_right = min(card_right, retry_right)
    retry_bottom = min(card_bottom, retry_bottom)
    if retry_right <= retry_left or retry_bottom <= retry_top:
        return crop_box
    return retry_left, retry_top, retry_right, retry_bottom


def crop_visual_candidate_with_limited_attempts(
    image,
    candidates_dir: Path,
    page_number: int,
    card_index: int,
    product_box: tuple[int, int, int, int],
    card_box: tuple[int, int, int, int],
) -> dict | None:
    previous_attempt_flags: list[str] = []
    crop_box = product_box
    for attempt in range(1, MAX_VISUAL_CROP_ATTEMPTS + 1):
        crop = image.crop(crop_box)
        flags = audit_crop_image(crop)
        should_retry = requires_retry(flags)
        if should_retry and attempt < MAX_VISUAL_CROP_ATTEMPTS:
            previous_attempt_flags = flags
            retry_box = expand_crop_for_retry(crop_box, card_box)
            if retry_box == crop_box:
                return None
            crop_box = retry_box
            continue
        if should_retry:
            return None

        crop_path = candidates_dir / f"page_{page_number:02d}_candidate_{card_index:02d}_attempt_{attempt:02d}.png"
        crop.save(crop_path)
        width, height = crop.size
        left, top, right, bottom = crop_box
        return {
            "path": str(crop_path),
            "source_page": page_number,
            "candidate_type": "visual_product_crop",
            "width": width,
            "height": height,
            "crop_box": [left, top, right, bottom],
            "card_box": list(card_box),
            "crop_attempt": attempt,
            "max_crop_attempts": MAX_VISUAL_CROP_ATTEMPTS,
            "audit_flags": flags,
            "previous_attempt_flags": previous_attempt_flags,
            "confidence": 0.62 if attempt == 1 else 0.56,
            "reason": (
                "Image-only PDF page with full-page embedded bitmap; visual product crop candidate. "
                f"Automatic crop attempt {attempt}/{MAX_VISUAL_CROP_ATTEMPTS}; review before assigning to a product."
            ),
        }
    return None


def detect_visual_product_candidates(
    page_path: Path,
    candidates_dir: Path,
    page_number: int,
    max_candidates: int = 30,
) -> list[dict]:
    Image, ImageOps = import_pillow()
    with Image.open(page_path) as source:
        image = ImageOps.exif_transpose(source).convert("RGB")
    candidates_dir.mkdir(parents=True, exist_ok=True)
    candidates = []
    for card_index, card_box in enumerate(find_visual_card_boxes(image), start=1):
        if len(candidates) >= max_candidates:
            break
        product_box = find_product_box_in_card(image, card_box)
        if not product_box:
            continue
        candidate = crop_visual_candidate_with_limited_attempts(
            image,
            candidates_dir,
            page_number,
            card_index,
            product_box,
            card_box,
        )
        if candidate is None:
            continue
        candidates.append(candidate)
    return candidates

def full_page_candidate_source(
    rendered_page_path: Path,
    page_width: float,
    page_height: float,
    embedded_images: list[dict],
) -> Path:
    if not is_probably_full_page_image(page_width, page_height, embedded_images):
        return rendered_page_path
    embedded_path = Path(str(embedded_images[0].get("path") or ""))
    if embedded_path.exists():
        return embedded_path
    return rendered_page_path


def render_pages(
    pdf_path: Path,
    out_dir: Path,
    scale: float,
    max_pages: int | None,
    extract_images: bool = False,
    inspection_mode: str = "custom",
) -> dict:
    fitz = import_fitz()
    doc = fitz.open(pdf_path)
    pages_dir = out_dir / "pages"
    pages_dir.mkdir(parents=True, exist_ok=True)
    images_dir = out_dir / "embedded_images"
    candidates_dir = out_dir / "visual_candidates"

    page_summaries = []
    image_only_pages = 0
    limit = min(doc.page_count, max_pages or doc.page_count)
    for page_index in range(limit):
        page = doc[page_index]
        text = page.get_text("text").strip()
        text_blocks = extract_text_blocks(page)
        model_candidates = extract_model_candidates(text)
        images = page.get_images(full=True)
        if not text:
            image_only_pages += 1
        page_path = pages_dir / f"page_{page_index + 1:02d}.png"
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        pix.save(page_path)
        embedded_images = extract_page_images(fitz, doc, page, page_index, images_dir) if extract_images else []
        visual_candidates = []
        if not text and is_probably_full_page_image(page.rect.width, page.rect.height, embedded_images):
            candidate_source = full_page_candidate_source(
                page_path,
                page.rect.width,
                page.rect.height,
                embedded_images,
            )
            visual_candidates = detect_visual_product_candidates(candidate_source, candidates_dir, page_index + 1)
        page_summaries.append(
            {
                "page": page_index + 1,
                "text_length": len(text),
                "text_blocks": text_blocks,
                "model_candidates": model_candidates,
                "default_product_entity": bool(text_blocks or model_candidates),
                "image_count": len(images),
                "embedded_images": embedded_images,
                "visual_candidates": visual_candidates,
                "rendered_page": str(page_path),
            }
        )

    result = {
        "pdf": str(pdf_path),
        "inspection_mode": inspection_mode,
        "render_scale": scale,
        "page_count": doc.page_count,
        "rendered_count": limit,
        "image_only_pages": image_only_pages,
        "is_scanned_or_image_pdf": image_only_pages >= max(1, limit * 0.8),
        "product_entity_policy": {
            "default": "one_page_one_product",
            "note": "Use page text/model evidence to draft product entities; merge repeated models across pages.",
        },
        "pages_dir": str(pages_dir),
        "embedded_images_dir": str(images_dir) if extract_images else "",
        "visual_candidates_dir": str(candidates_dir),
        "pages": page_summaries,
    }
    (out_dir / "pdf_inspection.json").write_text(
        json.dumps(result, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return result


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Inspect a product catalog PDF and render pages for visual/OCR extraction."
    )
    parser.add_argument("--pdf", required=True, help="PDF file to inspect")
    parser.add_argument("--out-dir", required=True, help="Output directory for rendered pages")
    parser.add_argument("--scale", type=float, default=1.5, help="Render scale; 1.5 is usually enough")
    parser.add_argument("--max-pages", type=int, help="Limit rendered pages for quick inspection")
    parser.add_argument(
        "--extract-images",
        action="store_true",
        help="Also export embedded PDF images when the source has copy-pasted product images.",
    )
    parser.add_argument(
        "--inspection-mode",
        default="custom",
        choices=["quick", "final", "custom"],
        help="Label the inspection result as quick, final, or custom.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    result = render_pages(
        Path(args.pdf).resolve(),
        Path(args.out_dir).resolve(),
        args.scale,
        args.max_pages,
        args.extract_images,
        args.inspection_mode,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
