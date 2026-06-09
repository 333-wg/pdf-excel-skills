from __future__ import annotations

import argparse
import hashlib
import io
import json
import posixpath
import re
import shutil
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from description_zh import normalize_description_pair


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()

try:
    import openpyxl
    from PIL import Image as PILImage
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


IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
CONTENT_TYPE_EXTENSIONS = {
    "png": ".png",
    "jpeg": ".jpg",
    "jpg": ".jpg",
    "gif": ".gif",
    "bmp": ".bmp",
    "tiff": ".tiff",
    "webp": ".webp",
}
EMU_PER_POINT = 12700
EMU_PER_PIXEL = 9525
GENERIC_SHEET_NAMES = {"sheet", "sheet1", "quote", "quotation", "报价", "报价单", "清单", "商品清单"}

NAME_ALIASES = {
    "商品名称",
    "产品名称",
    "品名",
    "名称",
    "货品名称",
    "专柜编号",
    "专属编号",
    "productname",
    "itemname",
    "name",
    "remarks",
}
MODEL_ALIASES = {
    "商品型号",
    "产品型号",
    "型号",
    "货号",
    "编号",
    "编码",
    "sku",
    "itemno",
    "itemnumber",
    "model",
    "code",
    "artno",
}
IMAGE_ALIASES = {
    "商品图片",
    "产品图片",
    "产品图",
    "图片",
    "图",
    "image",
    "images",
    "picture",
    "pictures",
    "photo",
    "photos",
    "pic",
}
CATEGORY_ALIASES = {"分类", "分类名称", "类别", "category", "catalog"}
PRICE_ALIASES = {"价格", "单价", "报价", "price", "unitprice"}
REMARK_ALIASES = {"备注", "说明", "note", "remark", "comments"}
STRONG_MODEL_ALIASES = {"商品型号", "产品型号", "型号", "货号", "sku", "itemno", "itemnumber", "model", "artno"}
WEAK_MODEL_ALIASES = {"编号", "编码", "code"}
SAME_IMAGE_MARKERS = {"同上图", "同上圖片", "同图", "同上", "sameasabove", "sameimage", "ditto"}
PSEUDO_PRODUCT_EXACT_KEYS = {
    "合计",
    "小计",
    "总计",
    "税点",
    "税费",
    "subtotal",
    "total",
    "tax",
}
PSEUDO_PRODUCT_PREFIXES = (
    "装箱清单",
    "包装清单",
    "说明：",
    "说明:",
    "报价说明",
    "付款条件",
    "交货日期",
    "备注：",
    "备注:",
)
NON_PRODUCT_IMAGE_HEADER_WORDS = {
    "logo",
    "qr",
    "qrcode",
    "二维码",
    "二維碼",
    "背景",
    "background",
    "装饰",
    "裝飾",
    "decor",
    "decoration",
    "图标",
    "圖標",
    "icon",
    "水印",
    "watermark",
    "联系方式",
    "contact",
}


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    return " ".join(text.split()).strip()


def compact_key(value: Any) -> str:
    return re.sub(r"[\s:：_\-./\\|,，;；()（）\[\]【】]+", "", clean_text(value).lower())


def safe_stem(value: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", clean_text(value))
    cleaned = cleaned.strip(" ._")
    return cleaned or "image"


def column_letter(col_index: int) -> str:
    return openpyxl.utils.get_column_letter(col_index)


def now() -> float:
    return time.perf_counter()


def elapsed(start: float) -> float:
    return round(time.perf_counter() - start, 4)


def classify_header(value: Any) -> str:
    key = compact_key(value)
    if not key:
        return ""
    if key in {"专柜编号", "专属编号"}:
        return "name"
    if key in NAME_ALIASES:
        return "name"
    if key in MODEL_ALIASES:
        return "model"
    if key in IMAGE_ALIASES:
        return "image"
    if key in CATEGORY_ALIASES:
        return "category"
    if key in PRICE_ALIASES:
        return "price"
    if key in REMARK_ALIASES:
        return "remark"
    if any(alias in key for alias in IMAGE_ALIASES if len(alias) > 1):
        return "image"
    if any(alias in key for alias in MODEL_ALIASES if len(alias) > 1):
        return "model"
    if any(alias in key for alias in NAME_ALIASES if len(alias) > 1):
        return "name"
    if any(alias in key for alias in CATEGORY_ALIASES if len(alias) > 1):
        return "category"
    return "description"


def role_priority(role_name: str, label: str) -> tuple[int, str]:
    key = compact_key(label)
    if role_name == "model":
        if key in STRONG_MODEL_ALIASES:
            return (0, key)
        if any(alias in key for alias in STRONG_MODEL_ALIASES if len(alias) > 1):
            return (1, key)
        if key in WEAK_MODEL_ALIASES or any(alias in key for alias in WEAK_MODEL_ALIASES):
            return (3, key)
        return (2, key)
    return (0, key)


def find_header_row(sheet) -> tuple[int | None, dict[int, str], dict[int, str]]:
    best: tuple[int, int, dict[int, str], dict[int, str]] | None = None
    max_probe_row = min(sheet.max_row or 0, 30)
    for row_index in range(1, max_probe_row + 1):
        roles: dict[int, str] = {}
        labels: dict[int, str] = {}
        score = 0
        has_entity_field = False
        for col_index in range(1, (sheet.max_column or 0) + 1):
            raw = clean_text(sheet.cell(row_index, col_index).value)
            if not raw:
                continue
            role = classify_header(raw)
            labels[col_index] = raw
            roles[col_index] = role
            if role == "name":
                score += 4
                has_entity_field = True
            elif role == "model":
                score += 4
                has_entity_field = True
            elif role == "image":
                score += 3
            elif role in {"category", "price", "remark"}:
                score += 1
            elif role == "description":
                score += 1
        if has_entity_field and score >= 5:
            candidate = (score, -row_index, roles, labels)
            if best is None or candidate > (best[0], best[1], best[2], best[3]):
                best = (score, -row_index, roles, labels)
    if best is None:
        return None, {}, {}
    return -best[1], best[2], best[3]


def normalize_suffix(image_format: str | None, fallback: str = ".png") -> str:
    if image_format:
        mapped = CONTENT_TYPE_EXTENSIONS.get(image_format.lower().lstrip("."))
        if mapped:
            return mapped
    return fallback


def local_xml_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def relationship_source_part(rels_name: str) -> str:
    if "/_rels/" not in rels_name or not rels_name.endswith(".rels"):
        return rels_name
    return rels_name.replace("/_rels/", "/")[:-5]


def resolve_relationship_target(rels_name: str, target: str) -> str:
    normalized = target.replace("\\", "/")
    if normalized.startswith("/"):
        return normalized.lstrip("/")
    source_dir = posixpath.dirname(relationship_source_part(rels_name))
    return posixpath.normpath(posixpath.join(source_dir, normalized)).lstrip("./")


def read_relationship_targets(workbook: zipfile.ZipFile, rels_name: str) -> dict[str, str]:
    try:
        root = ET.fromstring(workbook.read(rels_name))
    except KeyError:
        return {}
    targets: dict[str, str] = {}
    for relationship in root:
        if not local_xml_name(relationship.tag) == "Relationship":
            continue
        rel_id = clean_text(relationship.attrib.get("Id"))
        target = clean_text(relationship.attrib.get("Target"))
        rel_type = clean_text(relationship.attrib.get("Type"))
        if rel_id and target and "/image" in rel_type:
            targets[rel_id] = resolve_relationship_target(rels_name, target)
    return targets


def image_size_from_bytes(image_bytes: bytes) -> tuple[int, int]:
    try:
        with PILImage.open(io.BytesIO(image_bytes)) as image:
            return int(image.width or 0), int(image.height or 0)
    except Exception:
        return 0, 0


def extract_blip_embed_id(node: ET.Element) -> str:
    for key, value in node.attrib.items():
        if key == "embed" or key.endswith("}embed"):
            return clean_text(value)
    return ""


def read_excel_cell_images(excel_path: Path) -> dict[str, dict[str, Any]]:
    """Read WPS/Excel in-cell images stored outside normal drawing anchors."""
    cell_images: dict[str, dict[str, Any]] = {}
    with zipfile.ZipFile(excel_path) as workbook:
        cellimage_parts = [
            name
            for name in workbook.namelist()
            if name.startswith("xl/") and name.endswith("cellimages.xml")
        ]
        for cellimage_part in cellimage_parts:
            rels_name = posixpath.join(
                posixpath.dirname(cellimage_part),
                "_rels",
                posixpath.basename(cellimage_part) + ".rels",
            )
            rel_targets = read_relationship_targets(workbook, rels_name)
            if not rel_targets:
                continue
            try:
                root = ET.fromstring(workbook.read(cellimage_part))
            except KeyError:
                continue
            for cell_image in root.iter():
                if local_xml_name(cell_image.tag) != "cellImage":
                    continue
                image_id = ""
                embed_id = ""
                for node in cell_image.iter():
                    node_name = local_xml_name(node.tag)
                    if node_name == "cNvPr":
                        image_id = clean_text(node.attrib.get("name") or node.attrib.get("descr"))
                    elif node_name == "blip":
                        embed_id = extract_blip_embed_id(node)
                media_name = rel_targets.get(embed_id)
                if not image_id or not media_name or media_name not in workbook.namelist():
                    continue
                image_bytes = workbook.read(media_name)
                suffix = Path(media_name).suffix.lower()
                if suffix not in IMAGE_EXTENSIONS:
                    suffix = ".png"
                width, height = image_size_from_bytes(image_bytes)
                cell_images[image_id] = {
                    "bytes": image_bytes,
                    "suffix": suffix,
                    "width": width,
                    "height": height,
                    "cell_image_id": image_id,
                    "source_part": cellimage_part,
                    "source_media": media_name,
                }
    return cell_images


def dispimg_image_ids(value: Any) -> list[str]:
    text = clean_text(value)
    if "DISPIMG" not in text.upper():
        return []
    pattern = re.compile(r"(?:_xlfn\.)?DISPIMG\s*\(\s*['\"“”]([^'\"“”]+)['\"“”]", re.IGNORECASE)
    return [clean_text(match) for match in pattern.findall(text) if clean_text(match)]


def image_anchor_position(image: Any) -> tuple[int, int]:
    marker = image.anchor._from
    return int(marker.row) + 1, int(marker.col) + 1


def row_height_emu(sheet, row_index: int) -> int:
    height_points = sheet.row_dimensions[row_index].height
    if height_points is None:
        height_points = sheet.sheet_format.defaultRowHeight or 15
    return max(1, int(round(float(height_points) * EMU_PER_POINT)))


def row_top_emu(sheet, row_index: int) -> int:
    return sum(row_height_emu(sheet, current_row) for current_row in range(1, row_index))


def marker_y_emu(sheet, marker: Any) -> int:
    return row_top_emu(sheet, int(marker.row) + 1) + int(getattr(marker, "rowOff", 0) or 0)


def image_vertical_span_emu(sheet, image: Any) -> tuple[int, int]:
    anchor = image.anchor
    start = marker_y_emu(sheet, anchor._from)
    to_marker = getattr(anchor, "to", None)
    if to_marker is not None:
        end = marker_y_emu(sheet, to_marker)
    else:
        ext = getattr(anchor, "ext", None)
        cy = int(getattr(ext, "cy", 0) or 0)
        if cy <= 0:
            cy = int(getattr(image, "height", 0) or 0) * EMU_PER_PIXEL
        end = start + max(1, cy)
    if end <= start:
        end = start + 1
    return start, end


def displayed_image_row(sheet, image: Any, header_row: int) -> int:
    anchor_row, _ = image_anchor_position(image)
    if getattr(image.anchor, "to", None) is None:
        return anchor_row
    start, end = image_vertical_span_emu(sheet, image)
    center = (start + end) / 2
    best_row = anchor_row
    best_key: tuple[float, int, float, int] | None = None
    for row_index in range(header_row + 1, (sheet.max_row or 0) + 1):
        row_start = row_top_emu(sheet, row_index)
        row_end = row_start + row_height_emu(sheet, row_index)
        overlap = max(0, min(end, row_end) - max(start, row_start))
        if overlap <= 0:
            continue
        row_center = (row_start + row_end) / 2
        contains_center = 1 if row_start <= center <= row_end else 0
        key = (float(overlap), contains_center, -abs(center - row_center), -abs(row_index - anchor_row))
        if best_key is None or key > best_key:
            best_key = key
            best_row = row_index
    return best_row


def image_display_position(sheet, image: Any, header_row: int) -> tuple[int, int, int, int]:
    anchor_row, anchor_col = image_anchor_position(image)
    return displayed_image_row(sheet, image, header_row), anchor_col, anchor_row, anchor_col


def write_image_bytes(
    image_bytes: bytes,
    suffix: str,
    out_dir: Path,
    prefix: str,
    source_sheet: str,
    source_row: int,
    source_col: int,
    width: int,
    height: int,
    image_cache: dict[str, Path],
) -> tuple[Path, str]:
    digest = hashlib.sha256(image_bytes).hexdigest()
    existing = image_cache.get(digest)
    if existing is not None:
        return existing, digest
    filename = (
        f"{safe_stem(prefix)}_{safe_stem(source_sheet)}_"
        f"r{source_row:04d}_c{source_col:03d}_{digest[:12]}{suffix}"
    )
    output_path = out_dir / filename
    output_path.write_bytes(image_bytes)
    image_cache[digest] = output_path
    return output_path, digest


def embedded_images_by_row(
    sheet,
    header_row: int,
    labels: dict[int, str],
    out_dir: Path,
    prefix: str,
    image_cache: dict[str, Path],
) -> tuple[dict[int, list[dict[str, Any]]], list[dict[str, Any]]]:
    row_images: dict[int, list[dict[str, Any]]] = {}
    ignored: list[dict[str, Any]] = []
    for image_index, image in enumerate(getattr(sheet, "_images", []), start=1):
        try:
            source_row, source_col, anchor_row, anchor_col = image_display_position(sheet, image, header_row)
        except Exception:
            ignored.append({"source_sheet": sheet.title, "index": image_index, "reason": "missing_anchor"})
            continue
        width = int(getattr(image, "width", 0) or 0)
        height = int(getattr(image, "height", 0) or 0)
        if source_row <= header_row:
            ignored.append(
                {
                    "source_sheet": sheet.title,
                "source_row": source_row,
                "source_col": source_col,
                "anchor_row": anchor_row,
                "anchor_col": anchor_col,
                "reason": "header_or_logo_area",
            }
            )
            continue
        header_key = compact_key(labels.get(source_col))
        if header_key and any(word in header_key for word in NON_PRODUCT_IMAGE_HEADER_WORDS):
            ignored.append(
                {
                    "source_sheet": sheet.title,
                    "source_row": source_row,
                    "source_col": source_col,
                    "anchor_row": anchor_row,
                    "anchor_col": anchor_col,
                    "header": labels.get(source_col),
                    "reason": "non_product_image_column",
                }
            )
            continue
        if width < 64 or height < 64:
            ignored.append(
                {
                    "source_sheet": sheet.title,
                    "source_row": source_row,
                    "source_col": source_col,
                    "anchor_row": anchor_row,
                    "anchor_col": anchor_col,
                    "width": width,
                    "height": height,
                    "reason": "too_small_decorative_candidate",
                }
            )
            continue
        image_bytes = image._data()
        suffix = normalize_suffix(getattr(image, "format", None))
        image_path, digest = write_image_bytes(
            image_bytes,
            suffix,
            out_dir,
            prefix,
            sheet.title,
            source_row,
            source_col,
            width,
            height,
            image_cache,
        )
        row_images.setdefault(source_row, []).append(
            {
                "path": str(image_path),
                "asset_type": "detail",
                "source_sheet": sheet.title,
                "source_row": source_row,
                "source_col": source_col,
                "source_cell": f"{column_letter(source_col)}{source_row}",
                "anchor_row": anchor_row,
                "anchor_col": anchor_col,
                "anchor_cell": f"{column_letter(anchor_col)}{anchor_row}",
                "source_image_index": image_index,
                "source_type": "excel_embedded",
                "skip_image_content_audit": True,
                "width": width,
                "height": height,
                "sha256": digest,
                "reason": "Excel embedded original image display row",
            }
        )
    for records in row_images.values():
        records.sort(key=lambda item: (int(item.get("source_col", 0)), int(item.get("source_image_index", 0))))
        for index, record in enumerate(records):
            record["asset_type"] = "main" if index == 0 else "detail"
    return row_images, ignored


def cell_images_by_row(
    sheet,
    header_row: int,
    labels: dict[int, str],
    cell_images: dict[str, dict[str, Any]],
    out_dir: Path,
    prefix: str,
    image_cache: dict[str, Path],
) -> tuple[dict[int, list[dict[str, Any]]], list[dict[str, Any]]]:
    row_images: dict[int, list[dict[str, Any]]] = {}
    ignored: list[dict[str, Any]] = []
    if not cell_images:
        return row_images, ignored

    for row in sheet.iter_rows():
        for cell in row:
            image_ids = dispimg_image_ids(cell.value)
            if not image_ids:
                continue
            source_row = int(cell.row)
            source_col = int(cell.column)
            for image_index, image_id in enumerate(image_ids, start=1):
                image_record = cell_images.get(image_id)
                if image_record is None:
                    ignored.append(
                        {
                            "source_sheet": sheet.title,
                            "source_row": source_row,
                            "source_col": source_col,
                            "source_cell": f"{column_letter(source_col)}{source_row}",
                            "cell_image_id": image_id,
                            "reason": "cell_image_media_not_found",
                        }
                    )
                    continue
                width = int(image_record.get("width", 0) or 0)
                height = int(image_record.get("height", 0) or 0)
                if source_row <= header_row:
                    ignored.append(
                        {
                            "source_sheet": sheet.title,
                            "source_row": source_row,
                            "source_col": source_col,
                            "source_cell": f"{column_letter(source_col)}{source_row}",
                            "cell_image_id": image_id,
                            "reason": "header_or_logo_area",
                        }
                    )
                    continue
                header_key = compact_key(labels.get(source_col))
                if header_key and any(word in header_key for word in NON_PRODUCT_IMAGE_HEADER_WORDS):
                    ignored.append(
                        {
                            "source_sheet": sheet.title,
                            "source_row": source_row,
                            "source_col": source_col,
                            "source_cell": f"{column_letter(source_col)}{source_row}",
                            "cell_image_id": image_id,
                            "header": labels.get(source_col),
                            "reason": "non_product_image_column",
                        }
                    )
                    continue
                if width < 64 or height < 64:
                    ignored.append(
                        {
                            "source_sheet": sheet.title,
                            "source_row": source_row,
                            "source_col": source_col,
                            "source_cell": f"{column_letter(source_col)}{source_row}",
                            "cell_image_id": image_id,
                            "width": width,
                            "height": height,
                            "reason": "too_small_decorative_candidate",
                        }
                    )
                    continue
                image_path, digest = write_image_bytes(
                    image_record["bytes"],
                    str(image_record.get("suffix") or ".png"),
                    out_dir,
                    prefix,
                    sheet.title,
                    source_row,
                    source_col,
                    width,
                    height,
                    image_cache,
                )
                row_images.setdefault(source_row, []).append(
                    {
                        "path": str(image_path),
                        "asset_type": "detail",
                        "source_sheet": sheet.title,
                        "source_row": source_row,
                        "source_col": source_col,
                        "source_cell": f"{column_letter(source_col)}{source_row}",
                        "source_image_index": image_index,
                        "source_type": "excel_cell_image",
                        "skip_image_content_audit": True,
                        "width": width,
                        "height": height,
                        "sha256": digest,
                        "cell_image_id": image_id,
                        "source_media": image_record.get("source_media"),
                        "source_part": image_record.get("source_part"),
                        "reason": "Excel in-cell image converted to floating image record",
                    }
                )

    for records in row_images.values():
        records.sort(key=lambda item: (int(item.get("source_col", 0)), int(item.get("source_image_index", 0))))
        for index, record in enumerate(records):
            record["asset_type"] = "main" if index == 0 else "detail"
    return row_images, ignored


def merge_row_images(*sources: dict[int, list[dict[str, Any]]]) -> dict[int, list[dict[str, Any]]]:
    merged: dict[int, list[dict[str, Any]]] = {}
    for source in sources:
        for row_index, records in source.items():
            merged.setdefault(row_index, []).extend(records)
    for records in merged.values():
        records.sort(
            key=lambda item: (
                int(item.get("source_col", 0)),
                int(item.get("source_image_index", 0)),
                clean_text(item.get("cell_image_id")),
            )
        )
        for index, record in enumerate(records):
            record["asset_type"] = "main" if index == 0 else "detail"
    return merged


def row_values_for_sheet(sheet, row_index: int) -> dict[int, str]:
    return {
        col_index: clean_text(sheet.cell(row_index, col_index).value)
        for col_index in range(1, (sheet.max_column or 0) + 1)
    }


def first_role_value(
    row_values: dict[int, str],
    roles: dict[int, str],
    labels: dict[int, str],
    role_name: str,
) -> str:
    candidate_columns = [
        col_index
        for col_index, role in roles.items()
        if role == role_name and row_values.get(col_index)
    ]
    candidate_columns.sort(key=lambda col_index: role_priority(role_name, labels.get(col_index, "")))
    for col_index in candidate_columns:
        return row_values[col_index]
    return ""


def looks_like_header_alias(value: Any) -> bool:
    key = compact_key(value)
    if not key:
        return False
    alias_sets = (
        NAME_ALIASES,
        MODEL_ALIASES,
        IMAGE_ALIASES,
        CATEGORY_ALIASES,
        PRICE_ALIASES,
        REMARK_ALIASES,
    )
    return any(key == compact_key(alias) for aliases in alias_sets for alias in aliases)


def looks_like_pseudo_product_value(value: Any) -> bool:
    text = clean_text(value)
    if not text:
        return False
    key = compact_key(text).rstrip(":：")
    if key in PSEUDO_PRODUCT_EXACT_KEYS:
        return True
    return any(text.startswith(prefix) for prefix in PSEUDO_PRODUCT_PREFIXES)


def row_nonempty_values(row_values: dict[int, str]) -> list[str]:
    return [value for value in row_values.values() if clean_text(value)]


def row_description_count(row_values: dict[int, str], roles: dict[int, str]) -> int:
    return sum(
        1
        for col_index, value in row_values.items()
        if roles.get(col_index, "description") == "description" and clean_text(value)
    )


def row_has_price(row_values: dict[int, str], roles: dict[int, str]) -> bool:
    return any(role == "price" and clean_text(row_values.get(col_index)) for col_index, role in roles.items())


def row_entity_value(row_values: dict[int, str], roles: dict[int, str], labels: dict[int, str]) -> str:
    return first_role_value(row_values, roles, labels, "name") or first_role_value(row_values, roles, labels, "model")


def row_has_wide_merge(sheet, row_index: int) -> bool:
    for merged_range in sheet.merged_cells.ranges:
        if merged_range.min_row <= row_index <= merged_range.max_row:
            if merged_range.max_col - merged_range.min_col >= 2:
                return True
    return False


def row_is_group_title(sheet, row_index: int, row_values: dict[int, str], roles: dict[int, str], labels: dict[int, str]) -> bool:
    entity = row_entity_value(row_values, roles, labels)
    if not entity or looks_like_pseudo_product_value(entity):
        return False
    if row_description_count(row_values, roles) or row_has_price(row_values, roles):
        return False
    return len(row_nonempty_values(row_values)) == 1 and row_has_wide_merge(sheet, row_index)


def looks_like_product_entity_value(value: Any) -> bool:
    text = clean_text(value)
    if not text or looks_like_header_alias(text):
        return False
    key = compact_key(text)
    has_model_marker = "型号" in text or "model" in key
    has_code = bool(re.search(r"[A-Za-z0-9]", text))
    return has_code and has_model_marker


def header_row_is_product_row(sheet, header_row: int, roles: dict[int, str], labels: dict[int, str]) -> bool:
    if header_row != 1:
        return False
    row_values = row_values_for_sheet(sheet, header_row)
    candidates = [
        first_role_value(row_values, roles, labels, "name"),
        first_role_value(row_values, roles, labels, "model"),
    ]
    return any(looks_like_product_entity_value(value) for value in candidates)


def product_rows_for_sheet(
    sheet,
    start_row: int,
    roles: dict[int, str],
    labels: dict[int, str],
    row_images: dict[int, list[dict[str, Any]]] | None = None,
) -> list[int]:
    row_images = row_images or {}
    product_rows: list[int] = []
    for row_index in range(start_row, (sheet.max_row or 0) + 1):
        row_values = row_values_for_sheet(sheet, row_index)
        entity = row_entity_value(row_values, roles, labels)
        nonempty_values = row_nonempty_values(row_values)
        if not nonempty_values:
            continue
        description_count = row_description_count(row_values, roles)
        has_price = row_has_price(row_values, roles)
        has_images = bool(row_images.get(row_index))
        if entity and looks_like_pseudo_product_value(entity) and not (description_count or has_price or has_images):
            continue
        if len(nonempty_values) == 1 and looks_like_pseudo_product_value(nonempty_values[0]):
            continue
        if row_is_group_title(sheet, row_index, row_values, roles, labels):
            continue
        if entity:
            product_rows.append(row_index)
            continue
        if description_count and has_price:
            product_rows.append(row_index)
        elif has_images and description_count >= 2 and inherited_group_label(sheet, row_index, start_row, roles, labels):
            product_rows.append(row_index)
    return product_rows


def inherited_group_label(
    sheet,
    row_index: int,
    start_row: int,
    roles: dict[int, str],
    labels: dict[int, str],
) -> str:
    for candidate_row in range(row_index - 1, start_row - 1, -1):
        row_values = row_values_for_sheet(sheet, candidate_row)
        if row_is_group_title(sheet, candidate_row, row_values, roles, labels):
            return row_entity_value(row_values, roles, labels)
        entity = row_entity_value(row_values, roles, labels)
        if entity and not looks_like_pseudo_product_value(entity):
            break
    return ""


def attach_images_to_nearest_product_row(
    row_images: dict[int, list[dict[str, Any]]],
    product_rows: list[int],
    *,
    max_following_rows: int = 4,
) -> dict[int, list[dict[str, Any]]]:
    if not row_images or not product_rows:
        return row_images

    product_row_set = set(product_rows)
    product_rows_sorted = sorted(product_rows)
    reassigned: dict[int, list[dict[str, Any]]] = {}
    for image_row, records in row_images.items():
        target_row = image_row
        if image_row not in product_row_set:
            previous_rows = [row for row in product_rows_sorted if row < image_row and image_row - row <= max_following_rows]
            if previous_rows:
                target_row = previous_rows[-1]

        for record in records:
            item = dict(record)
            if target_row != image_row:
                source_col = int(item.get("source_col") or 1)
                item["image_display_row"] = image_row
                item["image_display_cell"] = f"{column_letter(source_col)}{image_row}"
                item["source_row"] = target_row
                item["source_cell"] = f"{column_letter(source_col)}{target_row}"
                item["reason"] = "Excel embedded original image attached to nearest preceding product row"
            reassigned.setdefault(target_row, []).append(item)

    for records in reassigned.values():
        records.sort(key=lambda item: (int(item.get("source_col", 0)), int(item.get("source_image_index", 0))))
        for index, record in enumerate(records):
            record["asset_type"] = "main" if index == 0 else "detail"
    return reassigned


def looks_like_same_image_marker(value: Any) -> bool:
    key = compact_key(value)
    return bool(key) and key in SAME_IMAGE_MARKERS


def split_image_path_cell(value: Any) -> list[str]:
    text = clean_text(value)
    if not text or looks_like_same_image_marker(text):
        return []
    return [part.strip().strip('"') for part in re.split(r"[\n\r;；|]+", text) if part.strip()]


def copy_referenced_image(
    raw_path: str,
    excel_dir: Path,
    out_dir: Path,
    prefix: str,
    sheet_name: str,
    source_row: int,
    source_col: int,
    image_cache: dict[str, Path],
) -> dict[str, Any] | None:
    path = Path(raw_path)
    if not path.is_absolute():
        path = excel_dir / path
    if path.suffix.lower() not in IMAGE_EXTENSIONS or not path.exists() or not path.is_file():
        return None
    image_bytes = path.read_bytes()
    digest = hashlib.sha256(image_bytes).hexdigest()
    existing = image_cache.get(digest)
    if existing is None:
        filename = (
            f"{safe_stem(prefix)}_{safe_stem(sheet_name)}_"
            f"r{source_row:04d}_c{source_col:03d}_{digest[:12]}{path.suffix.lower()}"
        )
        output_path = out_dir / filename
        shutil.copyfile(path, output_path)
        image_cache[digest] = output_path
    else:
        output_path = existing
    return {
        "path": str(output_path),
        "asset_type": "detail",
        "source_sheet": sheet_name,
        "source_row": source_row,
        "source_col": source_col,
        "source_cell": f"{column_letter(source_col)}{source_row}",
        "source_image_index": 0,
        "source_type": "excel_path_cell",
        "skip_image_content_audit": True,
        "sha256": digest,
        "reason": "Excel image path cell original image",
    }


def description_lines(row_values: dict[int, str], roles: dict[int, str], labels: dict[int, str]) -> list[str]:
    lines: list[str] = []
    seen: set[str] = set()
    for col_index, value in row_values.items():
        role = roles.get(col_index, "description")
        if role in {"name", "model", "image", "category", "price", "remark"}:
            continue
        label = clean_text(labels.get(col_index)) or f"列{column_letter(col_index)}"
        text = clean_text(value)
        if not text:
            continue
        line = normalize_description_pair(label, text)
        if line not in seen:
            seen.add(line)
            lines.append(line)
    return lines


def order_images_for_source_row(images: list[dict[str, Any]]) -> list[dict[str, Any]]:
    ordered = list(images)
    ordered.sort(key=lambda item: (int(item.get("source_col", 0)), int(item.get("source_image_index", 0))))
    for index, image in enumerate(ordered):
        image["asset_type"] = "main" if index == 0 else "detail"
    return ordered


def category_for_sheet(sheet_name: str) -> list[str]:
    key = compact_key(sheet_name)
    if not key or key in GENERIC_SHEET_NAMES:
        return []
    if key.startswith("sheet"):
        return []
    return [sheet_name]


def strip_private_fields(product: dict[str, Any]) -> dict[str, Any]:
    return {key: value for key, value in product.items() if not key.startswith("_")}


def inspect_excel(
    excel_path: Path,
    out_dir: Path,
    *,
    output_json: Path | None = None,
    prefix: str = "excel",
) -> dict[str, Any]:
    timings: dict[str, float] = {}
    total_start = now()
    out_dir.mkdir(parents=True, exist_ok=True)
    images_dir = out_dir / "images"
    images_dir.mkdir(parents=True, exist_ok=True)

    step = now()
    workbook = openpyxl.load_workbook(excel_path)
    timings["load_workbook_seconds"] = elapsed(step)

    step = now()
    cell_images = read_excel_cell_images(excel_path)
    timings["read_cell_images_seconds"] = elapsed(step)

    products: list[dict[str, Any]] = []
    sheet_summaries: list[dict[str, Any]] = []
    ignored_images: list[dict[str, Any]] = []
    image_cache: dict[str, Path] = {}
    source_order = 0

    step = now()
    for sheet in workbook.worksheets:
        header_row, roles, labels = find_header_row(sheet)
        if header_row is None:
            sheet_summaries.append({"sheet": sheet.title, "status": "skipped_no_header"})
            continue
        header_is_product = header_row_is_product_row(sheet, header_row, roles, labels)
        data_start_row = header_row if header_is_product else header_row + 1
        image_header_limit = 0 if header_is_product else header_row
        floating_row_images, sheet_ignored = embedded_images_by_row(
            sheet,
            image_header_limit,
            labels,
            images_dir,
            prefix,
            image_cache,
        )
        cell_row_images, cell_ignored = cell_images_by_row(
            sheet,
            image_header_limit,
            labels,
            cell_images,
            images_dir,
            prefix,
            image_cache,
        )
        row_images = merge_row_images(floating_row_images, cell_row_images)
        sheet_ignored.extend(cell_ignored)
        product_rows = product_rows_for_sheet(sheet, data_start_row, roles, labels, row_images)
        product_row_set = set(product_rows)
        row_images = attach_images_to_nearest_product_row(row_images, product_rows)
        ignored_images.extend(sheet_ignored)
        image_cols = [col for col, role in roles.items() if role == "image"]
        previous_images: list[dict[str, Any]] = []
        sheet_product_count = 0

        for row_index in range(data_start_row, (sheet.max_row or 0) + 1):
            row_values = row_values_for_sheet(sheet, row_index)
            if row_index not in product_row_set:
                continue

            def first_value(role_name: str) -> str:
                return first_role_value(row_values, roles, labels, role_name)

            name = first_value("name")
            model = first_value("model")
            if not name or not model:
                group_label = inherited_group_label(sheet, row_index, data_start_row, roles, labels)
                if group_label:
                    name = name or group_label
                    model = model or group_label
            if not name and not model:
                continue

            inherited = any(looks_like_same_image_marker(row_values.get(col_index)) for col_index in image_cols)
            images = [dict(item) for item in row_images.get(row_index, [])]
            for col_index in image_cols:
                for raw_path in split_image_path_cell(row_values.get(col_index)):
                    copied = copy_referenced_image(
                        raw_path,
                        excel_path.parent,
                        images_dir,
                        prefix,
                        sheet.title,
                        row_index,
                        col_index,
                        image_cache,
                    )
                    if copied:
                        images.append(copied)
            if inherited and previous_images and not images:
                images = [dict(item, inherited_from_previous_row=True, source_row=row_index) for item in previous_images]

            images = order_images_for_source_row(images)
            if images:
                previous_images = [dict(item) for item in images]

            category_text = first_value("category")
            category_path = [part for part in re.split(r"[/／>＞\\|,，]+", category_text) if clean_text(part)]
            if not category_path:
                category_path = category_for_sheet(sheet.title)
            remark = first_value("remark")
            description = "\n".join(description_lines(row_values, roles, labels))
            source_order += 1
            product = {
                "name": name or model,
                "category_path": category_path[:2],
                "model": model,
                "price": "",
                "description": description,
                "remark": remark,
                "images": images,
                "source_sheet": sheet.title,
                "source_row": row_index,
                "_source_order": source_order,
                "_source_values": row_values,
                "_source_labels": labels,
            }

            products.append(product)
            sheet_product_count += 1

        sheet_summaries.append(
            {
                "sheet": sheet.title,
                "status": "processed",
                "header_row": header_row,
                "data_start_row": data_start_row,
                "product_count": sheet_product_count,
                "embedded_image_count": sum(len(items) for items in row_images.values()),
                "floating_image_count": sum(len(items) for items in floating_row_images.values()),
                "cell_image_count": sum(len(items) for items in cell_row_images.values()),
                "ignored_image_count": len(sheet_ignored),
                "ignored_images": sheet_ignored,
            }
        )
    timings["inspect_sheets_seconds"] = elapsed(step)

    products = [strip_private_fields(product) for product in products]
    payload = {
        "products": products,
        "source": {
            "type": "excel",
            "path": str(excel_path),
        },
        "inspection": {
            "sheets": sheet_summaries,
            "ignored_images": ignored_images,
        },
    }
    if output_json is None:
        output_json = out_dir / f"{excel_path.stem}_products.json"
    step = now()
    output_json.parent.mkdir(parents=True, exist_ok=True)
    output_json.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    timings["write_json_seconds"] = elapsed(step)
    timings["total_seconds"] = elapsed(total_start)

    return {
        "input": str(excel_path),
        "output_json": str(output_json),
        "out_dir": str(out_dir),
        "product_count": len(products),
        "image_count": sum(len(product.get("images", [])) for product in products),
        "sheet_count": len(sheet_summaries),
        "ignored_image_count": len(ignored_images),
        "timings": timings,
        "sheets": sheet_summaries,
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Inspect an Excel quote sheet, extract embedded images with anchors, and write products JSON."
    )
    parser.add_argument("--excel", required=True, help="Source .xlsx workbook")
    parser.add_argument("--out-dir", required=True, help="Directory for extracted images and default JSON")
    parser.add_argument("--out", help="Output products JSON path")
    parser.add_argument("--prefix", default="excel", help="Output image file name prefix")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    excel_path = Path(args.excel).resolve()
    if not excel_path.exists():
        raise FileNotFoundError(f"excel file not found: {excel_path}")
    result = inspect_excel(
        excel_path,
        Path(args.out_dir).resolve(),
        output_json=Path(args.out).resolve() if args.out else None,
        prefix=args.prefix,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
