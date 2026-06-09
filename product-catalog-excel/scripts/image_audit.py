from __future__ import annotations

from pathlib import Path
from typing import Any

from PIL import Image, ImageChops, ImageOps, ImageStat


MIN_IMAGE_AREA = 30_000
MIN_IMAGE_SIDE = 80
MAX_ASPECT_RATIO = 4.0
MAX_BLANK_EDGE_RATIO = 0.97
MIN_CONTENT_BBOX_RATIO = 0.08


def image_file_signature(image_path: Path) -> dict[str, int]:
    stat = image_path.stat()
    return {
        "file_size": int(stat.st_size),
        "mtime_ns": int(getattr(stat, "st_mtime_ns", int(stat.st_mtime * 1_000_000_000))),
    }


def audit_cache_entry_is_fresh(image_path: Path, cached: dict[str, Any]) -> bool:
    try:
        signature = image_file_signature(image_path)
    except OSError:
        return False
    return all(int(cached.get(key, -1)) == value for key, value in signature.items())


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split()).strip()


def validate_crop(image_size: tuple[int, int], crop: tuple[int, int, int, int]) -> None:
    width, height = image_size
    left, top, right, bottom = crop
    if left < 0 or top < 0 or right > width or bottom > height:
        raise ValueError(f"crop {crop} is outside image bounds {image_size}")
    if right <= left or bottom <= top:
        raise ValueError(f"crop {crop} must have positive width and height")


def audit_dimensions(width: int, height: int) -> list[str]:
    flags: list[str] = []
    if width * height < MIN_IMAGE_AREA:
        flags.append("small_image")
    if min(width, height) < MIN_IMAGE_SIDE:
        flags.append("small_side")
    aspect_ratio = max(width / height, height / width)
    if aspect_ratio > MAX_ASPECT_RATIO:
        flags.append("extreme_aspect_ratio")
    return flags


def _near_blank_ratio(image: Image.Image) -> float:
    stat = ImageStat.Stat(image.convert("L"))
    mean = stat.mean[0]
    return mean / 255


def audit_visual_content(image: Image.Image) -> list[str]:
    flags: list[str] = []
    rgb = image.convert("RGB")
    width, height = rgb.size
    bg = Image.new("RGB", rgb.size, rgb.getpixel((0, 0)))
    diff = ImageChops.difference(rgb, bg).convert("L")
    bbox = diff.point(lambda value: 255 if value > 12 else 0).getbbox()
    if not bbox:
        flags.append("blank_or_single_color")
        return flags

    content_area = (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])
    if content_area / max(width * height, 1) < MIN_CONTENT_BBOX_RATIO:
        flags.append("tiny_content_region")

    edge = max(4, min(width, height) // 40)
    edge_regions = [
        rgb.crop((0, 0, width, edge)),
        rgb.crop((0, height - edge, width, height)),
        rgb.crop((0, 0, edge, height)),
        rgb.crop((width - edge, 0, width, height)),
    ]
    if any(_near_blank_ratio(region) > MAX_BLANK_EDGE_RATIO for region in edge_regions):
        flags.append("large_blank_edge")
    return flags


def audit_image(image_path: Path) -> dict[str, Any]:
    with Image.open(image_path) as source:
        image = ImageOps.exif_transpose(source).convert("RGB")
        width, height = image.size
        flags = audit_dimensions(width, height)
        flags.extend(audit_visual_content(image))
    signature = image_file_signature(image_path)
    return {
        "path": str(image_path),
        "width": width,
        "height": height,
        "flags": flags,
        **signature,
    }


def crop_product_image(
    page_path: Path,
    crop: tuple[int, int, int, int],
    output_path: Path,
    *,
    source_page: int | None = None,
    role: str = "",
    note: str = "",
) -> dict[str, Any]:
    with Image.open(page_path) as page:
        page = ImageOps.exif_transpose(page).convert("RGB")
        validate_crop(page.size, crop)
        image = page.crop(crop)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    image.save(output_path, quality=94, optimize=True)
    width, height = image.size
    flags = audit_dimensions(width, height)
    flags.extend(audit_visual_content(image))
    return {
        "path": str(output_path),
        "source_image": str(page_path),
        "source_page": source_page,
        "crop": list(crop),
        "role": _clean_text(role),
        "note": _clean_text(note),
        "width": width,
        "height": height,
        "flags": flags,
    }
