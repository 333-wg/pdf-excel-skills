from __future__ import annotations

import base64
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw


def configure_utf8_output() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


configure_utf8_output()

try:
    import openpyxl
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


PNG_1X1 = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8"
    "/x8AAwMCAO+/p9sAAAAASUVORK5CYII="
)


def assert_equal(actual, expected, label):
    if actual != expected:
        raise AssertionError(f"{label}: expected {expected!r}, got {actual!r}")


def main() -> int:
    script_dir = Path(__file__).resolve().parent
    skill_dir = script_dir.parent
    generator = script_dir / "generate_catalog_excel.py"
    for rel_path in [
        "SKILL.md",
        "references/schema.md",
        "references/prompts.md",
        "scripts/inspect_pdf.py",
        "scripts/generate_catalog_excel.py",
        "scripts/make_image_review_sheet.py",
        "scripts/self_test.py",
        "agents/openai.yaml",
    ]:
        (skill_dir / rel_path).read_text(encoding="utf-8")

    with tempfile.TemporaryDirectory(prefix="catalog-excel-test-") as tmp:
        tmp_path = Path(tmp)
        image_a = tmp_path / "lamp.png"
        image_b = tmp_path / "lamp-side.png"
        image_a.write_bytes(base64.b64decode(PNG_1X1))
        image_b.write_bytes(base64.b64decode(PNG_1X1))

        from inspect_pdf import detect_visual_product_candidates, find_visual_card_boxes

        synthetic_page = tmp_path / "scan_like_page.png"
        synthetic_candidates = tmp_path / "visual_candidates"
        page = Image.new("RGB", (800, 1200), "white")
        draw = ImageDraw.Draw(page)
        draw.rounded_rectangle((60, 120, 740, 460), radius=12, fill=(236, 240, 249))
        draw.rectangle((125, 205, 360, 360), fill=(200, 70, 45))
        draw.rectangle((180, 175, 420, 330), fill=(240, 180, 50))
        draw.text((560, 210), "BT-P001", fill=(20, 35, 75))
        draw.text((560, 270), "Size: 40*30*30cm", fill=(20, 35, 75))
        draw.rounded_rectangle((60, 520, 740, 860), radius=12, fill=(236, 240, 249))
        draw.text((100, 600), "BT-P002", fill=(20, 35, 75))
        draw.text((100, 660), "Size: 50*40*40cm", fill=(20, 35, 75))
        draw.ellipse((430, 585, 660, 790), fill=(80, 170, 210))
        page.save(synthetic_page)
        visual_candidates = detect_visual_product_candidates(synthetic_page, synthetic_candidates, 1)
        if len(visual_candidates) < 2:
            raise AssertionError(f"expected visual product candidates, got {visual_candidates!r}")
        for candidate in visual_candidates:
            candidate_path = Path(candidate["path"])
            if not candidate_path.exists():
                raise AssertionError(f"missing visual candidate crop: {candidate_path}")
            width = candidate["width"]
            height = candidate["height"]
            if width < 120 or height < 100:
                raise AssertionError(f"visual candidate crop is too small: {candidate!r}")
            if width * height > 800 * 1200 * 0.35:
                raise AssertionError(f"visual candidate crop looks like a page crop: {candidate!r}")
            if candidate.get("source_page") != 1:
                raise AssertionError(f"visual candidate source page not preserved: {candidate!r}")

        grid_page = Image.new("RGB", (900, 700), "white")
        grid_draw = ImageDraw.Draw(grid_page)
        for offset_x in (60, 330, 600):
            grid_draw.rounded_rectangle((offset_x, 120, offset_x + 220, 520), radius=10, fill=(236, 240, 249))
            grid_draw.text((offset_x + 55, 150), "BT-P001", fill=(20, 35, 75))
            grid_draw.rectangle((offset_x + 55, 280, offset_x + 170, 450), fill=(150, 80, 50))
        grid_boxes = find_visual_card_boxes(grid_page)
        if len(grid_boxes) != 3:
            raise AssertionError(f"expected separate light-blue grid cards, got {grid_boxes!r}")

        payload = {
            "products": [
                {
                    "name": "夹子灯",
                    "category_path": ["灯具", "夹子灯"],
                    "model": "BK-8511",
                    "price": "",
                    "description": {"材质": "ABS", "产品尺寸": "20x10x5 cm"},
                    "remark": "",
                    "images": [str(image_a), str(image_b)],
                },
                {
                    "name": "塑料杯",
                    "category": "日用品/塑料杯",
                    "model": "ZY-260",
                    "description": ["容量：260 ml", "毛重：12 kg"],
                    "images": [str(image_a)],
                },
                {
                    "name": "超长商品名称测试用于验证单元格自动换行完整展示",
                    "category_path": ["宠物用品", "多功能测试分类名称"],
                    "model": "LONG-MODEL-2026",
                    "description": [
                        "包装尺寸：122*12*82cm",
                        "猫砂盆：56.5*39.5*32cm",
                        "包装重量：13.96kg",
                        "猫砂盆：3.45kg",
                    ],
                    "remark": "长备注也需要自动换行显示完整",
                    "images": [],
                },
            ]
        }
        input_json = tmp_path / "products.json"
        input_json.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

        review_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "make_image_review_sheet.py"),
                "--input",
                str(input_json),
                "--out",
                str(tmp_path / "review.jpg"),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if review_result.returncode != 0:
            raise AssertionError(
                "image review sheet generation failed\nSTDOUT:\n"
                + review_result.stdout
                + "\nSTDERR:\n"
                + review_result.stderr
            )
        review_path = tmp_path / "review.jpg"
        if not review_path.exists():
            raise AssertionError("missing image review sheet")
        if review_path.stat().st_size < 500:
            raise AssertionError("image review sheet looks too small to be useful")

        result = subprocess.run(
            [
                sys.executable,
                str(generator),
                "--input",
                str(input_json),
                "--out-dir",
                str(tmp_path),
                "--source-name",
                "测试资料",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if result.returncode != 0:
            raise AssertionError(
                "generator failed\nSTDOUT:\n"
                + result.stdout
                + "\nSTDERR:\n"
                + result.stderr
            )

        catalog_path = tmp_path / "测试资料_商品图册.xlsx"
        category_path = tmp_path / "测试资料_商品图册分类模板.xlsx"
        if not catalog_path.exists():
            raise AssertionError("missing catalog workbook")
        if not category_path.exists():
            raise AssertionError("missing category workbook")

        catalog = openpyxl.load_workbook(catalog_path)
        sheet1 = catalog["Sheet1"]
        sheet2 = catalog["Sheet2"]
        assert_equal(
            [sheet1.cell(1, col).value for col in range(1, 8)],
            ["商品名称", "分类名称", "商品型号", "商品价格", "商品描述", "备注", "商品图片"],
            "Sheet1 headers",
        )
        assert_equal(sheet1["C2"].value, "BK-8511", "Sheet1 model column row 2")
        assert_equal(sheet1["D2"].value, None, "Sheet1 price column row 2")
        assert_equal(sheet1["E2"].value, "材质：ABS\n产品尺寸：20x10x5 cm", "Sheet1 description row 2")
        assert_equal(sheet1["F4"].value, "长备注也需要自动换行显示完整", "Sheet1 remark row 4")
        assert_equal(len(getattr(sheet1, "_images", [])), 3, "Sheet1 embedded image count")
        anchors = []
        for image in getattr(sheet1, "_images", []):
            marker = image.anchor._from
            anchors.append((marker.row + 1, marker.col + 1))
        assert_equal(anchors, [(2, 7), (2, 8), (3, 7)], "Sheet1 image anchors")
        assert_equal(len(getattr(sheet2, "_images", [])), 0, "Sheet2 embedded image count")
        for cell_ref in ["A4", "B4", "C4", "E4", "F4"]:
            assert_equal(
                sheet1[cell_ref].alignment.wrap_text,
                True,
                f"Sheet1 {cell_ref} wrap_text",
            )
        if (sheet1.column_dimensions["A"].width or 0) < 24:
            raise AssertionError("Sheet1 product name column should expand for long names")
        if (sheet1.row_dimensions[4].height or 0) < 70:
            raise AssertionError("Sheet1 row height should expand for wrapped long text")
        if (sheet1.column_dimensions["G"].width or 0) < 22:
            raise AssertionError("Sheet1 image column G should be wide enough")
        if (sheet1.column_dimensions["H"].width or 0) < 22:
            raise AssertionError("Sheet1 image column H should be wide enough for multiple images")
        if (sheet1.row_dimensions[2].height or 0) < 120:
            raise AssertionError("Sheet1 rows with images should be tall enough to show images")

        categories = openpyxl.load_workbook(category_path)["Sheet1"]
        assert_equal(
            [categories.cell(1, col).value for col in range(1, 4)],
            ["一级分类", "二级分类", "三级分类"],
            "category headers",
        )
        assert_equal(categories["A2"].value, "灯具", "category row 2 level 1")
        assert_equal(categories["B2"].value, "夹子灯", "category row 2 level 2")
        assert_equal(categories["A3"].value, "日用品", "category row 3 level 1")
        assert_equal(categories["B3"].value, "塑料杯", "category row 3 level 2")
        right_side_values = [
            cell.value
            for row in categories.iter_rows(min_col=4)
            for cell in row
            if cell.value is not None
        ]
        assert_equal(right_side_values, [], "category template reference area")
        assert_equal(list(categories.merged_cells.ranges), [], "category template merged ranges")

        fake_home = tmp_path / "fake-home"
        fake_desktop = fake_home / "Desktop"
        fake_desktop.mkdir(parents=True)
        env = os.environ.copy()
        env["USERPROFILE"] = str(fake_home)
        env["HOME"] = str(fake_home)
        env["PYTHONIOENCODING"] = "utf-8"
        default_result = subprocess.run(
            [
                sys.executable,
                str(generator),
                "--input",
                str(input_json),
                "--source-name",
                "默认桌面",
            ],
            cwd=skill_dir,
            env=env,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if default_result.returncode != 0:
            raise AssertionError(
                "default desktop generation failed\nSTDOUT:\n"
                + default_result.stdout
                + "\nSTDERR:\n"
                + default_result.stderr
            )
        if not (fake_desktop / "默认桌面_商品图册.xlsx").exists():
            raise AssertionError("missing default desktop catalog workbook")
        if not (fake_desktop / "默认桌面_商品图册分类模板.xlsx").exists():
            raise AssertionError("missing default desktop category workbook")

    print("self_test passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
