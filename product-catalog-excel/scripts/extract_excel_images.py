from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any


IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
CONTENT_TYPE_EXTENSIONS = {
    "image/png": ".png",
    "image/jpeg": ".jpeg",
    "image/jpg": ".jpg",
    "image/gif": ".gif",
    "image/bmp": ".bmp",
    "image/tiff": ".tiff",
    "image/webp": ".webp",
}


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split()).strip()


def safe_stem(value: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", clean_text(value))
    cleaned = cleaned.strip(" ._")
    return cleaned or "image"


def media_sort_key(name: str) -> tuple[int, str]:
    match = re.search(r"image(\d+)", Path(name).stem, re.IGNORECASE)
    return (int(match.group(1)) if match else 10**9, name)


def read_content_type_extensions(workbook: zipfile.ZipFile) -> dict[str, str]:
    try:
        text = workbook.read("[Content_Types].xml").decode("utf-8", errors="replace")
    except KeyError:
        return {}
    mapping: dict[str, str] = {}
    for ext, content_type in re.findall(r'Extension="([^"]+)"\s+ContentType="([^"]+)"', text):
        normalized = CONTENT_TYPE_EXTENSIONS.get(content_type.lower())
        if normalized:
            mapping[ext.lower()] = normalized
    return mapping


def normalize_output_suffix(path: Path, content_type_map: dict[str, str]) -> str:
    suffix = path.suffix.lower()
    if suffix in IMAGE_EXTENSIONS:
        return suffix
    mapped = content_type_map.get(suffix.lstrip(".").lower())
    return mapped or suffix or ".bin"


def extract_excel_images(
    excel_path: Path,
    out_dir: Path,
    *,
    prefix: str = "image",
    overwrite: bool = False,
) -> list[dict[str, Any]]:
    if not excel_path.exists():
        raise FileNotFoundError(f"excel file not found: {excel_path}")
    out_dir.mkdir(parents=True, exist_ok=True)

    records: list[dict[str, Any]] = []
    with zipfile.ZipFile(excel_path) as workbook:
        content_type_map = read_content_type_extensions(workbook)
        media_names = sorted(
            (name for name in workbook.namelist() if name.startswith("xl/media/")),
            key=media_sort_key,
        )
        for index, media_name in enumerate(media_names, start=1):
            source_name = Path(media_name)
            suffix = normalize_output_suffix(source_name, content_type_map)
            if suffix not in IMAGE_EXTENSIONS:
                continue
            output_path = out_dir / f"{safe_stem(prefix)}_{index:02d}{suffix}"
            if output_path.exists() and not overwrite:
                raise FileExistsError(f"output image already exists: {output_path}")
            with workbook.open(media_name) as source, output_path.open("wb") as target:
                shutil.copyfileobj(source, target)
            records.append(
                {
                    "index": index,
                    "source": media_name,
                    "path": str(output_path),
                }
            )
    return records


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Extract original embedded images from an Excel workbook without page cropping."
    )
    parser.add_argument("--excel", required=True, help="Source .xlsx workbook")
    parser.add_argument("--out-dir", required=True, help="Directory for extracted images")
    parser.add_argument("--prefix", default="image", help="Output file name prefix")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite existing extracted files")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    records = extract_excel_images(
        Path(args.excel).resolve(),
        Path(args.out_dir).resolve(),
        prefix=args.prefix,
        overwrite=args.overwrite,
    )
    print(json.dumps({"count": len(records), "images": records}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)