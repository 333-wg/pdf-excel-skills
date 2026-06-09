from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from image_audit import audit_cache_entry_is_fresh, audit_image


PLACEHOLDER_NAME_PATTERNS = [
    re.compile(r"第\s*\d+\s*页\s*商品\s*\d+", re.IGNORECASE),
    re.compile(r"page[_\s-]*\d+[_\s-]*(product|item|candidate|crop|block)[_\s-]*\d+", re.IGNORECASE),
    re.compile(r"(候选|图块|切块|网格|裁切)\s*\d*", re.IGNORECASE),
]

GRID_OR_PAGE_IMAGE_PATTERNS = [
    re.compile(r"page[_\s-]*\d+\.(png|jpg|jpeg|webp|bmp)$", re.IGNORECASE),
    re.compile(r"page[_\s-]*\d+[_\s-]*(crop|block|grid|tile|cell)[_\s-]*\d+", re.IGNORECASE),
    re.compile(r"(grid|tile|cell|crop|block)[_\s-]*\d+", re.IGNORECASE),
    re.compile(r"(整页|页面|截图|网格|图块|切块|裁切)", re.IGNORECASE),
]

NON_PRODUCT_IMAGE_PATTERNS = [
    re.compile(r"(text|copy|caption|label|spec|parameter|table|poster|banner|ad|promo|marketing)", re.IGNORECASE),
    re.compile(r"(logo|qr|qrcode|icon|contact|watermark|background|decor|decoration)", re.IGNORECASE),
    re.compile(r"(edge|corner|border|fragment|residue|artifact|noise|junk|misc|layout|screenshot)", re.IGNORECASE),
    re.compile(r"(文字|文案|说明|参数|规格|表格|标签|标题|海报|广告|营销|宣传|版面|截图)", re.IGNORECASE),
    re.compile(r"(水印|边角料|杂图|杂物|残边|残片|边框|页眉|页脚|二维码|联系方式|背景|装饰|图标)", re.IGNORECASE),
]

PRODUCT_ROLE_WORDS = {
    "main",
    "product_main",
    "product",
    "detail",
    "function",
    "package",
    "structure",
    "angle",
    "variant",
    "主图",
    "产品图",
    "商品图",
    "细节图",
    "功能图",
    "包装图",
    "结构图",
    "角度图",
    "款式图",
}

DECORATIVE_ROLE_WORDS = {
    "logo",
    "qr",
    "qrcode",
    "decor",
    "decoration",
    "background",
    "icon",
    "page_number",
    "contact",
    "watermark",
    "水印",
}

WATERMARK_WORDS = {"watermark", "水印"}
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

BLOCKING_AUDIT_FLAGS = {
    "small_image",
    "small_side",
    "extreme_aspect_ratio",
    "blank_or_single_color",
    "tiny_content_region",
}

UNCERTAIN_WORDS = {"uncertain", "needs_review", "review", "待复核", "需确认", "不确定"}

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}


def now() -> float:
    return time.perf_counter()


def elapsed(start: float) -> float:
    return round(time.perf_counter() - start, 4)


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).replace("\r", "\n").split()).strip()


def as_list(value: Any) -> list[Any]:
    if value is None:
        return []
    return value if isinstance(value, list) else [value]


def load_products(input_path: Path) -> list[dict[str, Any]]:
    data = json.loads(input_path.read_text(encoding="utf-8-sig"))
    if isinstance(data, dict):
        products = data.get("products", [])
    else:
        products = data
    if not isinstance(products, list):
        raise ValueError("input JSON must be a list or an object with a products array")
    return [item for item in products if isinstance(item, dict)]


def image_path_text(item: Any) -> str:
    if isinstance(item, dict):
        return clean_text(item.get("path") or item.get("image_path") or item.get("file") or item.get("src"))
    return clean_text(item)


def image_metadata_text(item: Any) -> str:
    if not isinstance(item, dict):
        return ""
    parts = []
    for key in ("asset_type", "role", "type", "reason", "note", "source", "source_page", "crop_box", "crop", "confidence", "audit", "flags"):
        if key in item:
            parts.append(f"{key}={clean_text(item.get(key))}")
    return " ".join(parts)


def image_role_text(item: Any) -> str:
    if not isinstance(item, dict):
        return ""
    return clean_text(item.get("asset_type") or item.get("role") or item.get("type")).lower()


def has_placeholder_name(name: str) -> bool:
    return any(pattern.search(name) for pattern in PLACEHOLDER_NAME_PATTERNS)


def compact_key(value: Any) -> str:
    return re.sub(r"[\s:：_\-./\\|,，;；()（）\[\]【】]+", "", clean_text(value).lower())


def looks_like_pseudo_product_name(value: Any) -> bool:
    text = clean_text(value)
    if not text:
        return False
    key = compact_key(text).rstrip(":：")
    if key in PSEUDO_PRODUCT_EXACT_KEYS:
        return True
    return any(text.startswith(prefix) for prefix in PSEUDO_PRODUCT_PREFIXES)


def looks_like_grid_or_page_image(path_text: str, metadata_text: str) -> bool:
    target = f"{Path(path_text).name} {metadata_text}"
    return any(pattern.search(target) for pattern in GRID_OR_PAGE_IMAGE_PATTERNS)


def is_decorative_only(images: list[Any]) -> bool:
    if not images:
        return False
    roles = []
    for item in images:
        if isinstance(item, dict):
            role = clean_text(item.get("asset_type") or item.get("role") or item.get("type")).lower()
            if role:
                roles.append(role)
    return bool(roles) and all(any(word in role for word in DECORATIVE_ROLE_WORDS) for role in roles)


def image_has_main_role(images: list[Any]) -> bool:
    if not images:
        return False
    first = images[0]
    if isinstance(first, dict):
        role = clean_text(first.get("asset_type") or first.get("role") or first.get("type")).lower()
        if role:
            return role in {"main", "主图", "product_main"} or "main" in role or "主图" in role
    return True


def has_review_marker(product: dict[str, Any], images: list[Any]) -> bool:
    texts = [
        clean_text(product.get("remark") or product.get("备注")),
        clean_text(product.get("status")),
        clean_text(product.get("needs_review")),
        clean_text(product.get("review_note")),
    ]
    texts.extend(image_metadata_text(item) for item in images)
    joined = " ".join(texts).lower()
    return any(word.lower() in joined for word in UNCERTAIN_WORDS)


def has_watermark_marker(item: Any) -> bool:
    text = f"{image_path_text(item)} {image_metadata_text(item)}".lower()
    return any(word.lower() in text for word in WATERMARK_WORDS)


def has_non_product_marker(item: Any) -> bool:
    text = f"{Path(image_path_text(item)).name} {image_metadata_text(item)}"
    return any(pattern.search(text) for pattern in NON_PRODUCT_IMAGE_PATTERNS)


def has_table_cell_evidence(item: dict[str, Any]) -> bool:
    if clean_text(item.get("source_cell") or item.get("table_cell")):
        return True
    row = clean_text(item.get("source_row") or item.get("table_row") or item.get("row"))
    col = clean_text(
        item.get("source_col")
        or item.get("source_column")
        or item.get("table_col")
        or item.get("table_column")
        or item.get("column_name")
    )
    return bool(row and col)


def is_pdf_table_cell_image(item: Any) -> bool:
    if not isinstance(item, dict):
        return False
    if not has_table_cell_evidence(item):
        return False
    source_type = clean_text(item.get("source_type")).lower()
    if source_type in PDF_TABLE_CELL_SOURCE_TYPES:
        return True
    layout = clean_text(item.get("source_layout") or item.get("layout") or item.get("source_context")).lower()
    if source_type.startswith("pdf") and any(word.lower() in layout for word in PDF_TABLE_LAYOUT_WORDS):
        return True
    return False


def skips_image_content_audit(item: Any) -> bool:
    if not isinstance(item, dict):
        return False
    if item.get("skip_image_content_audit") is True:
        return True
    source_type = clean_text(item.get("source_type")).lower()
    return source_type in {"excel_embedded", "excel_cell_image", "excel_path_cell"} or is_pdf_table_cell_image(item)


def should_warn_for_table_cell_text_or_watermark(item: Any) -> bool:
    return is_pdf_table_cell_image(item) and (has_watermark_marker(item) or has_non_product_marker(item))


def has_product_role(item: Any) -> bool:
    role = image_role_text(item)
    if not role:
        return True
    return any(word.lower() in role for word in PRODUCT_ROLE_WORDS)


def image_exists_and_readable(image_path: Path) -> bool:
    return image_path.exists() and image_path.is_file()


def default_audit_cache_path(input_path: Path) -> Path:
    return input_path.with_suffix(input_path.suffix + ".image_audit_cache.json")


def load_audit_cache(cache_path: Path) -> dict[str, dict[str, Any]]:
    if not cache_path.exists():
        return {}
    try:
        data = json.loads(cache_path.read_text(encoding="utf-8-sig"))
    except Exception:
        return {}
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


def write_audit_cache(cache_path: Path, cache: dict[str, dict[str, Any]]) -> None:
    payload = {
        "images": dict(sorted(cache.items())),
    }
    cache_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def cached_audit_image(image_path: Path, audit_cache: dict[str, dict[str, Any]]) -> dict[str, Any]:
    key = str(image_path.resolve())
    cached = audit_cache.get(key)
    if cached and audit_cache_entry_is_fresh(image_path, cached):
        return cached
    audit = audit_image(image_path)
    audit_cache[key] = audit
    return audit


def blocking_audit_flags(image_path: Path, audit_cache: dict[str, dict[str, Any]]) -> list[str]:
    audit = cached_audit_image(image_path, audit_cache)
    flags = audit.get("flags", [])
    if not isinstance(flags, list):
        flags = [flags]
    return [clean_text(flag) for flag in flags if clean_text(flag) in BLOCKING_AUDIT_FLAGS]


def validate_products(
    products: list[dict[str, Any]],
    input_path: Path,
    audit_cache: dict[str, dict[str, Any]] | None = None,
) -> dict[str, Any]:
    audit_cache = audit_cache if audit_cache is not None else {}
    findings: list[dict[str, Any]] = []
    placeholder_count = 0
    no_image_count = 0
    no_main_count = 0

    for index, product in enumerate(products, start=1):
        name = clean_text(product.get("name") or product.get("商品名称"))
        model = clean_text(product.get("model") or product.get("商品型号"))
        remark = clean_text(product.get("remark") or product.get("备注"))
        images = as_list(product.get("images") or product.get("商品图片"))

        def add(level: str, code: str, message: str) -> None:
            findings.append(
                {
                    "level": level,
                    "index": index,
                    "name": name,
                    "model": model,
                    "code": code,
                    "message": message,
                }
            )

        if not name:
            add("error", "missing_name", "商品缺少名称")
        elif has_placeholder_name(name):
            placeholder_count += 1
            add("error", "placeholder_name", "商品名称像页码/网格切块占位名，不允许直接生成最终 Excel")
        elif looks_like_pseudo_product_name(name):
            add("error", "pseudo_product_row", "商品名称像报价单页脚/汇总/说明行，不允许作为商品实体生成")

        if not images:
            no_image_count += 1
            add("warning", "missing_images", "商品缺少主图；如果是无图资料，需要在备注说明需确认")
        elif not image_has_main_role(images):
            no_main_count += 1
            add("warning", "missing_main_role", "结构化图片未标明第一张为主图")

        if is_decorative_only(images):
            add("error", "decorative_only", "图片角色全是 Logo/二维码/装饰/背景，不能作为商品图")

        if images and has_review_marker(product, images):
            add("warning", "needs_review", "记录含需确认/不确定标记，生成前必须进入复核表")

        if not model and not remark and images and has_placeholder_name(name):
            add("error", "weak_product_evidence", "缺少型号/备注证据且名称为占位名，疑似无商品实体的伪商品")

        for image_index, item in enumerate(images, start=1):
            path_text = image_path_text(item)
            metadata = image_metadata_text(item)
            if not path_text:
                add("error", "empty_image_path", f"第 {image_index} 张图片缺少路径")
                continue
            image_path = Path(path_text)
            if not image_path.is_absolute():
                image_path = input_path.parent / image_path
            if image_path.suffix.lower() not in IMAGE_EXTENSIONS:
                add("error", "invalid_image_extension", f"第 {image_index} 张图片不是支持的图片格式：{path_text}")
            if not image_exists_and_readable(image_path):
                add("error", "missing_image_file", f"第 {image_index} 张图片文件不存在或不可读：{path_text}")
                continue
            if not has_product_role(item):
                add("error", "invalid_image_role", f"第 {image_index} 张图片角色不是商品图角色，只允许主图/产品图/细节图/功能图/包装图/结构图/角度图/款式图：{path_text}")
            if should_warn_for_table_cell_text_or_watermark(item):
                add(
                    "warning",
                    "table_cell_image_has_text_or_watermark",
                    f"第 {image_index} 张图片来自 PDF 表格图片列，允许保留商品本体文字/轻微水印，但生成前需在复核表确认归属和可读性：{path_text}",
                )
            if not skips_image_content_audit(item):
                if looks_like_grid_or_page_image(path_text, metadata):
                    add("error", "grid_or_page_image", f"第 {image_index} 张图片疑似整页截图或固定网格裁切：{path_text}")
                if has_watermark_marker(item):
                    add("error", "watermarked_image", f"第 {image_index} 张图片标记为带水印，不允许写入 images：{path_text}")
                if has_non_product_marker(item):
                    add("error", "non_product_image", f"第 {image_index} 张图片标记为文字/水印/边角料/杂图/版面元素，不允许写入 images：{path_text}")
                audit_flags = blocking_audit_flags(image_path, audit_cache)
                if audit_flags:
                    add("error", "bad_image_content", f"第 {image_index} 张图片不是合格产品图，审计标记：{', '.join(audit_flags)}：{path_text}")

    error_count = sum(1 for item in findings if item["level"] == "error")
    warning_count = sum(1 for item in findings if item["level"] == "warning")
    product_count = len(products)
    if product_count >= 30 and placeholder_count / max(product_count, 1) > 0.2:
        findings.append(
            {
                "level": "error",
                "index": 0,
                "name": "",
                "model": "",
                "code": "bulk_placeholder_products",
                "message": "大量商品名称像页码/网格占位名，疑似把页面切块当商品",
            }
        )
        error_count += 1
    if product_count >= 30 and no_image_count / max(product_count, 1) > 0.5:
        findings.append(
            {
                "level": "warning",
                "index": 0,
                "name": "",
                "model": "",
                "code": "many_products_without_images",
                "message": "大量商品缺图，需要确认是否为真实商品实体草稿",
            }
        )
        warning_count += 1

    return {
        "input": str(input_path),
        "product_count": product_count,
        "error_count": error_count,
        "warning_count": warning_count,
        "findings": findings,
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Validate product-image ownership before generating catalog Excel.")
    parser.add_argument("--input", required=True, help="UTF-8 JSON file with a products array")
    parser.add_argument("--allow-errors", action="store_true", help="Return 0 even when errors are found")
    parser.add_argument(
        "--audit-cache",
        help="Audit cache JSON path. Defaults to <input>.image_audit_cache.json.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    total_start = now()
    timings: dict[str, float] = {}
    parser = build_parser()
    args = parser.parse_args(argv)
    input_path = Path(args.input).resolve()
    cache_path = Path(args.audit_cache).resolve() if args.audit_cache else default_audit_cache_path(input_path)
    step = now()
    audit_cache = load_audit_cache(cache_path)
    products = load_products(input_path)
    timings["read_json_seconds"] = elapsed(step)
    timings["audit_cache_entries_before"] = len(audit_cache)
    step = now()
    result = validate_products(products, input_path, audit_cache)
    timings["audit_images_seconds"] = elapsed(step)
    step = now()
    write_audit_cache(cache_path, audit_cache)
    timings["write_audit_cache_seconds"] = elapsed(step)
    timings["audit_cache_entries_after"] = len(audit_cache)
    timings["total_seconds"] = elapsed(total_start)
    result["audit_cache"] = str(cache_path)
    result["timings"] = timings
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if result["error_count"] and not args.allow_errors:
        return 1
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
