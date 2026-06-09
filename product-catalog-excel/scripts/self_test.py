from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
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


def assert_equal(actual, expected, label):
    if actual != expected:
        raise AssertionError(f"{label}: expected {expected!r}, got {actual!r}")


def assert_key_exists(mapping, key, label):
    if key not in mapping:
        raise AssertionError(f"{label}: missing key {key!r} in {mapping!r}")


def inject_wps_cell_images(workbook_path: Path, image_path: Path) -> None:
    """Add WPS-style DISPIMG cell-image metadata to a saved xlsx fixture."""
    content_type_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    relationships_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    image_bytes = image_path.read_bytes()
    temp_path = workbook_path.with_suffix(".cellimages.tmp.xlsx")

    def xml_bytes(root: ET.Element) -> bytes:
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def next_rid(root: ET.Element) -> str:
        used = set()
        for item in root:
            value = item.attrib.get("Id", "")
            if value.startswith("rId") and value[3:].isdigit():
                used.add(int(value[3:]))
        index = 1
        while index in used:
            index += 1
        return f"rId{index}"

    cellimages_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<etc:cellImages xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <etc:cellImage>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="1" name="ID_CELL_1"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
  </etc:cellImage>
  <etc:cellImage>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="ID_CELL_2"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
  </etc:cellImage>
</etc:cellImages>
""".encode("utf-8")
    cellimages_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/wps-cell-image.png"/>
</Relationships>
""".encode("utf-8")

    with zipfile.ZipFile(workbook_path, "r") as source, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "[Content_Types].xml":
                root = ET.fromstring(data)
                override_exists = any(
                    child.attrib.get("PartName") == "/xl/cellimages.xml"
                    for child in root
                    if child.tag.endswith("Override")
                )
                if not override_exists:
                    ET.SubElement(
                        root,
                        f"{{{content_type_ns}}}Override",
                        {
                            "PartName": "/xl/cellimages.xml",
                            "ContentType": "application/vnd.wps-officedocument.cellimage+xml",
                        },
                    )
                data = xml_bytes(root)
            elif item.filename == "xl/_rels/workbook.xml.rels":
                root = ET.fromstring(data)
                rel_exists = any(
                    child.attrib.get("Target") == "cellimages.xml"
                    for child in root
                    if child.tag.endswith("Relationship")
                )
                if not rel_exists:
                    ET.SubElement(
                        root,
                        f"{{{relationships_ns}}}Relationship",
                        {
                            "Id": next_rid(root),
                            "Type": "http://www.wps.cn/officeDocument/2017/relationships/cellimages",
                            "Target": "cellimages.xml",
                        },
                    )
                data = xml_bytes(root)
            target.writestr(item, data)
        target.writestr("xl/cellimages.xml", cellimages_xml)
        target.writestr("xl/_rels/cellimages.xml.rels", cellimages_rels_xml)
        target.writestr("xl/media/wps-cell-image.png", image_bytes)

    temp_path.replace(workbook_path)


def main() -> int:
    script_dir = Path(__file__).resolve().parent
    skill_dir = script_dir.parent
    repo_dir = skill_dir.parent
    if str(script_dir) not in sys.path:
        sys.path.insert(0, str(script_dir))
    import make_image_review_sheet

    generator = script_dir / "generate_catalog_excel.py"
    for rel_path in [
        "SKILL.md",
        "references/schema.md",
        "references/prompts.md",
        "scripts/inspect_pdf.py",
        "scripts/description_zh.py",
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
        Image.new("RGB", (320, 180), (220, 60, 45)).save(image_a, format="PNG")
        Image.new("RGB", (260, 160), (70, 150, 210)).save(image_b, format="PNG")
        extra_images = []
        for index in range(12):
            image_path = tmp_path / f"multi-{index + 1:02d}.png"
            Image.new("RGB", (120 + index, 100), (40 + index * 8, 110, 180)).save(image_path, format="PNG")
            extra_images.append(image_path)

        from make_image_review_sheet import (
            normalize_images as normalize_review_images,
            skips_image_content_audit as review_skips_image_content_audit,
        )

        review_paths, _ = normalize_review_images([str(image_a), str(image_a)], tmp_path)
        assert_equal(len(review_paths), 2, "image review should preserve duplicate image positions")
        assert_equal(
            review_skips_image_content_audit({"source_type": "excel_cell_image"}),
            True,
            "image review should skip content audit for Excel in-cell images",
        )

        from inspect_pdf import detect_visual_product_candidates, find_visual_card_boxes, render_pages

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
            assert_equal(candidate.get("max_crop_attempts"), 2, "visual crop max attempts")
            if not 1 <= int(candidate.get("crop_attempt") or 0) <= 2:
                raise AssertionError(f"visual candidate crop attempt should be 1 or 2: {candidate!r}")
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

        retry_page = tmp_path / "retry_crop_page.png"
        retry_candidates_dir = tmp_path / "retry_candidates"
        retry_image = Image.new("RGB", (800, 900), "white")
        retry_draw = ImageDraw.Draw(retry_image)
        retry_draw.rounded_rectangle((80, 120, 720, 760), radius=12, fill=(236, 240, 249))
        retry_draw.rectangle((270, 420, 530, 460), fill=(180, 65, 45))
        retry_image.save(retry_page)
        retry_candidates = detect_visual_product_candidates(retry_page, retry_candidates_dir, 2)
        retry_candidate = next((item for item in retry_candidates if item.get("crop_attempt") == 2), None)
        if retry_candidate is None:
            raise AssertionError(f"expected one retry crop candidate with crop_attempt=2, got {retry_candidates!r}")
        assert_equal(retry_candidate.get("max_crop_attempts"), 2, "retry crop max attempts")
        if not retry_candidate.get("previous_attempt_flags"):
            raise AssertionError(f"retry candidate should preserve first attempt audit flags: {retry_candidate!r}")
        retry_candidate_files = list(retry_candidates_dir.glob("*.png"))
        if len(retry_candidate_files) > 2:
            raise AssertionError(f"PDF visual crop should not create more than 2 crop files, got {retry_candidate_files!r}")

        grid_page = Image.new("RGB", (900, 700), "white")
        grid_draw = ImageDraw.Draw(grid_page)
        for offset_x in (60, 330, 600):
            grid_draw.rounded_rectangle((offset_x, 120, offset_x + 220, 520), radius=10, fill=(236, 240, 249))
            grid_draw.text((offset_x + 55, 150), "BT-P001", fill=(20, 35, 75))
            grid_draw.rectangle((offset_x + 55, 280, offset_x + 170, 450), fill=(150, 80, 50))
        grid_boxes = find_visual_card_boxes(grid_page)
        if len(grid_boxes) != 3:
            raise AssertionError(f"expected separate light-blue grid cards, got {grid_boxes!r}")

        import fitz

        spatial_pdf = tmp_path / "spatial.pdf"
        spatial_doc = fitz.open()
        spatial_page = spatial_doc.new_page(width=320, height=420)
        spatial_page.insert_text((28, 42), "DB1000 New Arrival", fontsize=18)
        spatial_page.insert_text((28, 72), "Model: DB1000\nRange: 1300M", fontsize=11)
        spatial_page.insert_image(fitz.Rect(40, 120, 190, 270), filename=str(image_a))
        spatial_doc.save(spatial_pdf)
        spatial_doc.close()
        spatial_result = render_pages(spatial_pdf, tmp_path / "spatial-inspect", 1.0, 1, True)
        spatial_page_summary = spatial_result["pages"][0]
        assert_equal(spatial_result["render_scale"], 1.0, "PDF render scale metadata")
        assert_equal(
            spatial_result["product_entity_policy"]["default"],
            "one_page_one_product",
            "PDF entity policy default",
        )
        assert_equal(spatial_page_summary["default_product_entity"], True, "PDF page default product entity")
        if not any("DB1000" in block["text"] and block.get("bbox") for block in spatial_page_summary["text_blocks"]):
            raise AssertionError(f"PDF text blocks should include text and coordinates: {spatial_page_summary!r}")
        if "DB1000" not in [candidate["value"] for candidate in spatial_page_summary["model_candidates"]]:
            raise AssertionError(f"PDF model candidates should include DB1000: {spatial_page_summary!r}")
        embedded = spatial_page_summary["embedded_images"]
        if not embedded or not embedded[0].get("page_rects"):
            raise AssertionError(f"PDF embedded images should include page placement rectangles: {embedded!r}")

        high_res_page_image = tmp_path / "high-res-full-page.png"
        high_res = Image.new("RGB", (1600, 2400), "white")
        high_res_draw = ImageDraw.Draw(high_res)
        high_res_draw.rounded_rectangle((120, 260, 1480, 960), radius=24, fill=(236, 240, 249))
        high_res_draw.rectangle((260, 430, 720, 760), fill=(210, 60, 45))
        high_res_draw.rectangle((390, 360, 860, 690), fill=(245, 185, 45))
        high_res_draw.text((1100, 450), "HR-P001", fill=(20, 35, 75))
        high_res.save(high_res_page_image, format="PNG")
        high_res_pdf = tmp_path / "high-res-full-page.pdf"
        high_res_doc = fitz.open()
        high_res_pdf_page = high_res_doc.new_page(width=400, height=600)
        high_res_pdf_page.insert_image(fitz.Rect(0, 0, 400, 600), filename=str(high_res_page_image))
        high_res_doc.save(high_res_pdf)
        high_res_doc.close()
        high_res_result = render_pages(high_res_pdf, tmp_path / "high-res-inspect", 1.0, 1, True)
        high_res_candidates = high_res_result["pages"][0]["visual_candidates"]
        if not high_res_candidates:
            raise AssertionError(f"expected high-res visual candidate, got {high_res_result!r}")
        high_res_candidate_path = Path(high_res_candidates[0]["path"])
        if high_res_candidate_path.suffix.lower() != ".png":
            raise AssertionError(f"visual candidates should be lossless PNG crops: {high_res_candidates!r}")
        with Image.open(high_res_candidate_path) as candidate_image:
            if candidate_image.width < 500:
                raise AssertionError(
                    "visual candidates should preserve embedded full-page image resolution, "
                    f"got {candidate_image.width}x{candidate_image.height}: {high_res_candidates!r}"
                )

        powershell = shutil.which("powershell") or shutil.which("pwsh")
        if powershell:
            multi_pdf = tmp_path / "multi-page.pdf"
            multi_doc = fitz.open()
            for page_number in range(1, 8):
                page_obj = multi_doc.new_page(width=240, height=320)
                page_obj.insert_text((24, 42), f"Model: QUICK-{page_number:02d}", fontsize=11)
            multi_doc.save(multi_pdf)
            multi_doc.close()

            quick_result = subprocess.run(
                [
                    powershell,
                    "-NoProfile",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(repo_dir / "run_catalog_tool.ps1"),
                    "inspect-pdf-quick",
                    "-Pdf",
                    str(multi_pdf),
                    "-OutDir",
                    str(tmp_path / "quick-inspect"),
                    "-Python",
                    sys.executable,
                ],
                text=True,
                encoding="utf-8",
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            if quick_result.returncode != 0:
                raise AssertionError(
                    "quick PDF inspection command failed\nSTDOUT:\n"
                    + quick_result.stdout
                    + "\nSTDERR:\n"
                    + quick_result.stderr
                )
            quick_payload = json.loads(quick_result.stdout)
            assert_equal(quick_payload["inspection_mode"], "quick", "quick PDF inspection mode")
            assert_equal(quick_payload["render_scale"], 1.5, "quick PDF inspection scale")
            assert_equal(quick_payload["rendered_count"], 5, "quick PDF inspection page limit")
            assert_equal(quick_payload["embedded_images_dir"] != "", True, "quick PDF inspection exports images")

            final_result = subprocess.run(
                [
                    powershell,
                    "-NoProfile",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(repo_dir / "run_catalog_tool.ps1"),
                    "inspect-pdf-final",
                    "-Pdf",
                    str(multi_pdf),
                    "-OutDir",
                    str(tmp_path / "final-inspect"),
                    "-MaxPages",
                    "1",
                    "-Python",
                    sys.executable,
                ],
                text=True,
                encoding="utf-8",
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            if final_result.returncode != 0:
                raise AssertionError(
                    "final PDF inspection command failed\nSTDOUT:\n"
                    + final_result.stdout
                    + "\nSTDERR:\n"
                    + final_result.stderr
                )
            final_payload = json.loads(final_result.stdout)
            assert_equal(final_payload["inspection_mode"], "final", "final PDF inspection mode")
            assert_equal(final_payload["render_scale"], 3.0, "final PDF inspection scale")
            assert_equal(final_payload["rendered_count"], 1, "final PDF inspection honors explicit max pages")

        from openpyxl.drawing.image import Image as OpenpyxlImage
        from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor

        quote_dir = tmp_path / "quote-source-images"
        quote_dir.mkdir()
        cup_image = quote_dir / "cup.png"
        box_main_image = quote_dir / "box-main.png"
        box_side_image = quote_dir / "box-side.png"
        key_image = quote_dir / "key.png"
        shifted_a_image = quote_dir / "shifted-a.png"
        shifted_b_image = quote_dir / "shifted-b.png"
        below_title_image = quote_dir / "below-title.png"
        cell_image = quote_dir / "cell-image.png"
        first_row_block_image = quote_dir / "first-row-block.png"
        grouped_quote_images = [quote_dir / f"grouped-quote-{index + 1}.png" for index in range(3)]
        sheet2_image = quote_dir / "sheet2.png"
        exact_sheet_image = quote_dir / "exact-sheet.png"
        logo_image = quote_dir / "logo.png"
        Image.new("RGB", (220, 160), (180, 40, 40)).save(cup_image, format="PNG")
        Image.new("RGB", (260, 180), (40, 140, 210)).save(box_main_image, format="PNG")
        Image.new("RGB", (520, 300), (40, 170, 95)).save(box_side_image, format="PNG")
        Image.new("RGB", (180, 180), (80, 80, 80)).save(key_image, format="PNG")
        Image.new("RGB", (240, 160), (230, 80, 30)).save(shifted_a_image, format="PNG")
        Image.new("RGB", (240, 160), (30, 90, 230)).save(shifted_b_image, format="PNG")
        Image.new("RGB", (240, 160), (40, 190, 120)).save(below_title_image, format="PNG")
        Image.new("RGB", (240, 150), (190, 40, 160)).save(cell_image, format="PNG")
        Image.new("RGB", (240, 160), (200, 120, 30)).save(first_row_block_image, format="PNG")
        for index, grouped_quote_image in enumerate(grouped_quote_images):
            Image.new("RGB", (220 + index * 20, 160), (80 + index * 40, 130, 190)).save(grouped_quote_image, format="PNG")
        Image.new("RGB", (210, 150), (120, 70, 180)).save(sheet2_image, format="PNG")
        Image.new("RGB", (210, 150), (40, 120, 180)).save(exact_sheet_image, format="PNG")
        Image.new("RGB", (36, 36), (30, 30, 30)).save(logo_image, format="PNG")

        quote_book = openpyxl.Workbook()
        quote_sheet = quote_book.active
        quote_sheet.title = "Quote"
        quote_sheet.append(["商品名称", "ITEM NO", "规格", "材质", "产品图", "备注", "二维码"])
        quote_sheet.append(["水杯", "M-200", "200ml", "ABS", "", "较大规格"])
        quote_sheet.append(["水杯", "M-100", "100ml", "ABS 食品级", "同上图", "同上图，参数更完整"])
        quote_sheet.append(["收纳盒", "BOX-1", "大号", "PP", "", "一行多图"])
        quote_sheet.append(["钥匙扣", "KEY-1", "标准", "金属", "", "重复图片"])
        quote_sheet.append(["Display Anchor A", "SHIFT-1", "row 6", "ABS", "", "normal image row"])
        quote_sheet.append(["Display Anchor B", "SHIFT-2", "row 7", "ABS", "", "image anchor begins in previous row"])
        quote_sheet.append(["Below Title Image", "MERGE-1", "image under title row", "ABS", "", "image below product title"])
        quote_sheet.append(["", "", "", "", "", ""])
        quote_sheet.row_dimensions[6].height = 100
        quote_sheet.row_dimensions[7].height = 100
        quote_sheet.row_dimensions[9].height = 100
        quote_sheet.add_image(OpenpyxlImage(str(logo_image)), "A1")
        quote_sheet.add_image(OpenpyxlImage(str(cup_image)), "E2")
        quote_sheet.add_image(OpenpyxlImage(str(box_main_image)), "E4")
        quote_sheet.add_image(OpenpyxlImage(str(box_side_image)), "F4")
        quote_sheet.add_image(OpenpyxlImage(str(key_image)), "E5")
        quote_sheet.add_image(OpenpyxlImage(str(key_image)), "F5")
        quote_sheet.add_image(OpenpyxlImage(str(logo_image)), "G5")
        quote_sheet.add_image(OpenpyxlImage(str(shifted_a_image)), "E6")
        shifted_b = OpenpyxlImage(str(shifted_b_image))
        shifted_b.anchor = TwoCellAnchor(
            _from=AnchorMarker(col=4, row=5, rowOff=1200000, colOff=0),
            to=AnchorMarker(col=4, row=6, rowOff=1200000, colOff=1200000),
        )
        quote_sheet.add_image(shifted_b)
        quote_sheet.add_image(OpenpyxlImage(str(below_title_image)), "E9")
        quote_sheet.append(["单元格图片 A", "CELL-1", "WPS/Excel 单元格图片", "ABS", '=_xlfn.DISPIMG("ID_CELL_1",1)', "图片嵌入单元格"])
        quote_sheet.append(["单元格图片 B", "CELL-2", "同媒体不同 ID", "ABS", '=DISPIMG("ID_CELL_2",1)', "图片嵌入单元格"])

        counter_sheet = quote_book.create_sheet("Counter")
        counter_sheet.append(["专属编号", "商品图片", "型号", "价格/只", "包装数量"])
        counter_sheet.append(["手电筒-HY-1", "", "L-56", 7.2, "120pcs"])
        counter_sheet.add_image(OpenpyxlImage(str(sheet2_image)), "B2")

        second_sheet = quote_book.create_sheet("Second")
        second_sheet.append(["说明", "", "", ""])
        second_sheet.append(["Name", "SKU", "Picture", "Material"])
        second_sheet.append(["Second Item", "S-001", "", "Steel"])
        second_sheet.add_image(OpenpyxlImage(str(sheet2_image)), "C3")

        block_sheet = quote_book.create_sheet("BlockLayout")
        block_sheet.append(["型号（FIRST-1）最新款", "配置/价格", "1条表带", "参数及主要功能", "", "标准配置"])
        block_sheet.append(["", "芯片", "杰里", "产品尺寸：49*43.5*15mm", "", "包装箱：50*40*30cm"])
        block_sheet.append(["", "价格", "16", "", "", ""])
        block_sheet.row_dimensions[2].height = 100
        block_sheet.add_image(OpenpyxlImage(str(first_row_block_image)), "A2")

        grouped_sheet = quote_book.create_sheet("GroupedQuote")
        grouped_sheet.append(["项目/型号", "基础描述", "功能描述", "产品参数", "", "数量", "", "", "单价", "合计", "备注"])
        grouped_sheet.append(["标准型号", "", "", "", "", "", "", "", "", "", ""])
        grouped_sheet.merge_cells("A2:K2")
        grouped_sheet.append(["", "基础 A", "功能 A", "尺寸：93*61*112cm", "", "", "", "", "1199人民币（不含税）", "", ""])
        grouped_sheet.append(["", "基础 B", "", "尺寸：90*57*103cm", "", "", "", "", "1399人民币（不含税）", "", ""])
        grouped_sheet.append(["", "基础 C", "", "颜色：粉色", "", "", "", "", "1399人民币（不含税）", "", ""])
        grouped_sheet.append(["装箱清单：车（1）电源（1）说明书（1）", "", "", "", "", "", "", "", "", "", ""])
        grouped_sheet.append(["合计:", "", "", "", "", "", "", "", "", "", ""])
        grouped_sheet.append(["税点", "", "", "", "", "", "", "", "", "", ""])
        grouped_sheet.append(["合计", "", "", "", "", "", "", "", "", "", ""])
        grouped_sheet.append(["说明：以上报价以现有规格为准", "", "", "", "", "", "", "", "", "", ""])
        for row_index in (3, 4, 5):
            grouped_sheet.row_dimensions[row_index].height = 90
        for row_index, grouped_quote_image in zip((3, 4, 5), grouped_quote_images):
            grouped_sheet.add_image(OpenpyxlImage(str(grouped_quote_image)), f"A{row_index}")

        exact_sheet = quote_book.create_sheet("ExactSheet ")
        exact_sheet.append(["商品名称", "型号", "产品图"])
        exact_sheet.append(["精确工作表名分类", "EXACT-SPACE-1", ""])
        exact_sheet.add_image(OpenpyxlImage(str(exact_sheet_image)), "C2")

        quote_path = tmp_path / "quote.xlsx"
        quote_book.save(quote_path)
        inject_wps_cell_images(quote_path, cell_image)
        inspect_out_dir = tmp_path / "quote-inspect"
        inspect_json = tmp_path / "quote-products.json"
        inspect_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "inspect_excel.py"),
                "--excel",
                str(quote_path),
                "--out-dir",
                str(inspect_out_dir),
                "--out",
                str(inspect_json),
                "--prefix",
                "quote",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if inspect_result.returncode != 0:
            raise AssertionError(
                "Excel inspection failed\nSTDOUT:\n"
                + inspect_result.stdout
                + "\nSTDERR:\n"
                + inspect_result.stderr
            )
        inspect_payload = json.loads(inspect_result.stdout)
        assert_equal(inspect_payload["product_count"], 16, "Excel inspection product count")
        assert_key_exists(inspect_payload, "timings", "Excel inspection output")
        quote_products_payload = json.loads(inspect_json.read_text(encoding="utf-8-sig"))
        quote_products = quote_products_payload["products"]
        grouped_products = [product for product in quote_products if product["source_sheet"] == "GroupedQuote"]
        by_model = {product["model"]: product for product in quote_products if product["source_sheet"] != "GroupedQuote"}
        assert_equal(
            sorted(by_model),
            [
                "BOX-1",
                "CELL-1",
                "CELL-2",
                "EXACT-SPACE-1",
                "KEY-1",
                "L-56",
                "M-100",
                "M-200",
                "MERGE-1",
                "S-001",
                "SHIFT-1",
                "SHIFT-2",
                "型号（FIRST-1）最新款",
            ],
            "Excel inspection product models",
        )
        assert_equal(len(grouped_products), 3, "Excel grouped quote detail product count")
        assert_equal([product["source_row"] for product in grouped_products], [3, 4, 5], "Excel grouped quote skips group title and footer rows")
        assert_equal([product["model"] for product in grouped_products], ["标准型号", "标准型号", "标准型号"], "Excel grouped quote inherits group model")
        assert_equal([len(product["images"]) for product in grouped_products], [1, 1, 1], "Excel grouped quote keeps one image per detail row")
        for index, product in enumerate(grouped_products):
            assert_equal(
                Path(product["images"][0]["path"]).read_bytes(),
                grouped_quote_images[index].read_bytes(),
                "Excel grouped quote image remains on its visible detail row",
            )
        assert_equal(by_model["L-56"]["name"], "手电筒-HY-1", "Excel true model column wins over counter code")
        assert_equal("包装数量：120pcs" in by_model["L-56"]["description"], True, "Excel counter sheet keeps remaining fields in description")
        assert_equal(len(by_model["L-56"]["images"]), 1, "Excel counter sheet image count")
        assert_equal(by_model["M-200"]["name"], "水杯", "Excel source rows remain separate products")
        assert_equal(len(by_model["M-200"]["images"]), 1, "Excel first source row keeps its image")
        assert_equal(by_model["M-100"]["name"], "水杯", "Excel same-image marker keeps separate row")
        assert_equal("ABS 食品级" in by_model["M-100"]["description"], True, "Excel same-image variant keeps richer parameters")
        assert_equal(len(by_model["M-100"]["images"]), 1, "Excel same-image product image count")
        assert_equal("材质：钢" in by_model["S-001"]["description"], True, "Excel English description is translated to Chinese")
        assert_equal("Material：Steel" in by_model["S-001"]["description"], False, "Excel English description should not leak through")
        assert_equal(len(by_model["BOX-1"]["images"]), 2, "Excel one-row multi-image count")
        assert_equal(
            Path(by_model["BOX-1"]["images"][0]["path"]).read_bytes(),
            box_main_image.read_bytes(),
            "Excel row image order is preserved",
        )
        assert_equal(
            Path(by_model["BOX-1"]["images"][1]["path"]).read_bytes(),
            box_side_image.read_bytes(),
            "Excel row second image is preserved",
        )
        assert_equal(len(by_model["KEY-1"]["images"]), 2, "Excel row duplicate image anchors are preserved")
        assert_equal(len(by_model["SHIFT-1"]["images"]), 1, "Excel display-row first row image count")
        assert_equal(len(by_model["SHIFT-2"]["images"]), 1, "Excel display-row second row image count")
        assert_equal(
            Path(by_model["SHIFT-1"]["images"][0]["path"]).read_bytes(),
            shifted_a_image.read_bytes(),
            "Excel display-row first image stays on its visible row",
        )
        assert_equal(
            Path(by_model["SHIFT-2"]["images"][0]["path"]).read_bytes(),
            shifted_b_image.read_bytes(),
            "Excel image whose anchor starts in previous row moves to visible row",
        )
        assert_equal(
            by_model["SHIFT-2"]["images"][0]["source_row"],
            7,
            "Excel display-row image records visible source row",
        )
        assert_equal(len(by_model["MERGE-1"]["images"]), 1, "Excel image under title row attaches to product row")
        assert_equal(
            Path(by_model["MERGE-1"]["images"][0]["path"]).read_bytes(),
            below_title_image.read_bytes(),
            "Excel image under title row preserves original bytes",
        )
        assert_equal(len(by_model["CELL-1"]["images"]), 1, "Excel in-cell image first row image count")
        assert_equal(len(by_model["CELL-2"]["images"]), 1, "Excel in-cell image second row image count")
        assert_equal(
            Path(by_model["CELL-1"]["images"][0]["path"]).read_bytes(),
            cell_image.read_bytes(),
            "Excel in-cell image first row preserves original bytes",
        )
        assert_equal(
            Path(by_model["CELL-2"]["images"][0]["path"]).read_bytes(),
            cell_image.read_bytes(),
            "Excel in-cell image second row preserves original bytes",
        )
        assert_equal(by_model["CELL-1"]["images"][0]["source_type"], "excel_cell_image", "Excel in-cell image source type")
        assert_equal(by_model["CELL-1"]["images"][0]["source_cell"], "E10", "Excel in-cell image source cell")
        assert_equal(by_model["CELL-2"]["images"][0]["source_cell"], "E11", "Excel in-cell image second source cell")
        assert_equal(
            len(by_model["型号（FIRST-1）最新款"]["images"]),
            1,
            "Excel first-row product block keeps its image",
        )
        assert_equal(
            Path(by_model["型号（FIRST-1）最新款"]["images"][0]["path"]).read_bytes(),
            first_row_block_image.read_bytes(),
            "Excel first-row product block preserves original bytes",
        )
        ignored_reasons = [
            item.get("reason")
            for sheet_summary in inspect_payload["sheets"]
            for item in sheet_summary.get("ignored_images", [])
        ]
        assert_equal("non_product_image_column" in ignored_reasons, True, "Excel ignores QR/logo image columns")
        assert_equal(
            by_model["EXACT-SPACE-1"]["category_path"],
            ["ExactSheet "],
            "Excel sheet-name category preserves exact worksheet title",
        )
        assert_equal(len(by_model["S-001"]["images"]), 1, "Excel inspection processes all sheets")
        for product in quote_products:
            for image_record in product["images"]:
                image_path = Path(image_record["path"])
                if not image_path.exists():
                    raise AssertionError(f"Excel inspection image path missing: {image_path}")
                if image_record.get("source_sheet") not in {"Quote", "Counter", "Second", "BlockLayout", "GroupedQuote", "ExactSheet "}:
                    raise AssertionError(f"Excel image source sheet missing: {image_record!r}")
                if not image_record.get("source_row"):
                    raise AssertionError(f"Excel image source row missing: {image_record!r}")

        excel_skip_audit_payload = {
            "products": [
                {
                    "name": "Excel 原图审计跳过测试",
                    "model": "EXCEL-SKIP-1",
                    "images": [
                        dict(
                            by_model["M-200"]["images"][0],
                            reason="Excel embedded image with text label qr marker should keep original bytes",
                        )
                    ],
                }
            ]
        }
        excel_skip_audit_json = tmp_path / "excel-skip-audit-products.json"
        excel_skip_audit_json.write_text(json.dumps(excel_skip_audit_payload, ensure_ascii=False), encoding="utf-8")
        excel_skip_validate = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(excel_skip_audit_json),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if excel_skip_validate.returncode != 0:
            raise AssertionError(
                "Excel embedded original images should skip content/purity audit\nSTDOUT:\n"
                + excel_skip_validate.stdout
                + "\nSTDERR:\n"
                + excel_skip_validate.stderr
            )
        excel_skip_review = subprocess.run(
            [
                sys.executable,
                str(script_dir / "make_image_review_sheet.py"),
                "--input",
                str(excel_skip_audit_json),
                "--out",
                str(tmp_path / "excel-skip-audit-review.jpg"),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if excel_skip_review.returncode != 0:
            raise AssertionError(
                "Excel embedded original images should not require review-time image audit\nSTDOUT:\n"
                + excel_skip_review.stdout
                + "\nSTDERR:\n"
                + excel_skip_review.stderr
            )

        pdf_table_cell_payload = {
            "products": [
                {
                    "name": "PDF 表格图片列商品",
                    "model": "PDF-TABLE-1",
                    "images": [
                        {
                            "path": str(image_a),
                            "asset_type": "main",
                            "source_type": "pdf_table_cell_image",
                            "source_layout": "quote_table",
                            "source_row": 2,
                            "source_col": "图片",
                            "reason": "PDF 报价表图片列中的商品图，图片内带水印和文字但属于商品图片",
                        }
                    ],
                }
            ]
        }
        pdf_table_cell_json = tmp_path / "pdf-table-cell-products.json"
        pdf_table_cell_json.write_text(json.dumps(pdf_table_cell_payload, ensure_ascii=False), encoding="utf-8")
        pdf_table_cell_validate = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(pdf_table_cell_json),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if pdf_table_cell_validate.returncode != 0:
            raise AssertionError(
                "PDF quote-table cell images should allow product text/watermark markers\nSTDOUT:\n"
                + pdf_table_cell_validate.stdout
                + "\nSTDERR:\n"
                + pdf_table_cell_validate.stderr
            )
        pdf_table_cell_validate_payload = json.loads(pdf_table_cell_validate.stdout)
        pdf_table_cell_codes = {item["code"] for item in pdf_table_cell_validate_payload["findings"]}
        if "watermarked_image" in pdf_table_cell_codes or "non_product_image" in pdf_table_cell_codes:
            raise AssertionError(f"PDF table cell product image should not be blocked: {pdf_table_cell_validate_payload!r}")
        assert_equal(
            "table_cell_image_has_text_or_watermark" in pdf_table_cell_codes,
            True,
            "PDF table cell product image should keep a review warning for text/watermark markers",
        )
        pdf_table_cell_review_label = make_image_review_sheet.review_source_label(
            pdf_table_cell_payload["products"][0]["images"][0]
        )
        for expected_text in ("PDF表格图", "row 2", "col 图片", "允许内部文字/轻微水印"):
            if expected_text not in pdf_table_cell_review_label:
                raise AssertionError(
                    "PDF table cell review source label is missing clear table evidence: "
                    f"{pdf_table_cell_review_label!r}"
                )
        assert_equal(
            make_image_review_sheet.skips_image_content_audit(
                pdf_table_cell_payload["products"][0]["images"][0]
            ),
            True,
            "review sheet should skip generic purity audit for PDF table-cell product images",
        )

        ordinary_pdf_watermark_payload = {
            "products": [
                {
                    "name": "普通 PDF 水印图测试",
                    "model": "PDF-WATERMARK-1",
                    "images": [
                        {
                            "path": str(image_a),
                            "asset_type": "main",
                            "source_type": "pdf_embedded",
                            "reason": "普通 PDF 展示图，带水印",
                        }
                    ],
                }
            ]
        }
        ordinary_pdf_watermark_json = tmp_path / "ordinary-pdf-watermark-products.json"
        ordinary_pdf_watermark_json.write_text(
            json.dumps(ordinary_pdf_watermark_payload, ensure_ascii=False),
            encoding="utf-8",
        )
        ordinary_pdf_watermark_validate = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(ordinary_pdf_watermark_json),
                "--allow-errors",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if ordinary_pdf_watermark_validate.returncode != 0:
            raise AssertionError(
                "ordinary PDF watermark validation command failed\nSTDOUT:\n"
                + ordinary_pdf_watermark_validate.stdout
                + "\nSTDERR:\n"
                + ordinary_pdf_watermark_validate.stderr
            )
        ordinary_pdf_watermark_payload = json.loads(ordinary_pdf_watermark_validate.stdout)
        ordinary_pdf_watermark_errors = {
            item["code"] for item in ordinary_pdf_watermark_payload["findings"] if item["level"] == "error"
        }
        assert_equal(
            "watermarked_image" in ordinary_pdf_watermark_errors,
            True,
            "ordinary PDF watermarked image should remain blocked",
        )

        if powershell:
            cli_out_json = tmp_path / "quote-cli-products.json"
            cli_out_dir = tmp_path / "quote-cli-inspect"
            cli_excel_result = subprocess.run(
                [
                    powershell,
                    "-NoProfile",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(repo_dir / "run_catalog_tool.ps1"),
                    "excel-to-json",
                    "-Excel",
                    str(quote_path),
                    "-OutDir",
                    str(cli_out_dir),
                    "-Out",
                    str(cli_out_json),
                    "-Prefix",
                    "quotecli",
                    "-Python",
                    sys.executable,
                ],
                text=True,
                encoding="utf-8",
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            if cli_excel_result.returncode != 0:
                raise AssertionError(
                    "Excel to JSON command failed\nSTDOUT:\n"
                    + cli_excel_result.stdout
                    + "\nSTDERR:\n"
                    + cli_excel_result.stderr
                )
            cli_payload = json.loads(cli_excel_result.stdout)
            assert_equal(cli_payload["product_count"], 16, "Excel to JSON command product count")
            if not cli_out_json.exists():
                raise AssertionError("Excel to JSON command did not write products JSON")

        payload = {
            "products": [
                {
                    "name": "夹子灯",
                    "category_path": ["灯具", "夹子灯", "三级应被截断"],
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
                {
                    "name": "多图商品",
                    "category_path": ["测试分类", "多图商品"],
                    "model": "MULTI-12",
                    "description": "同一商品多张图片向右展开",
                    "images": [str(path) for path in extra_images],
                },
                {
                    "name": "同源重复图商品",
                    "category_path": ["测试分类", "重复图商品"],
                    "model": "DUP-2",
                    "description": "同一商品行两个图片位置都要保留",
                    "images": [str(image_a), str(image_a)],
                },
                {
                    "name": "源表空格分类测试",
                    "category_path": ["ExactSheet"],
                    "source_sheet": "ExactSheet ",
                    "model": "SRC-SHEET-SPACE",
                    "description": "source_sheet 分类优先保留原工作表名",
                    "images": [],
                },
                {
                    "name": "英文描述兜底测试",
                    "category_path": ["测试分类", "描述中文化"],
                    "model": "EN-DESC",
                    "description": {
                        "Material": "Steel",
                        "Product Size": "20x10x5 cm",
                        "Features": "Waterproof, portable",
                    },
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
        review_payload = json.loads(review_result.stdout)
        assert_key_exists(review_payload, "timings", "image review sheet result")
        review_path = tmp_path / "review.jpg"
        if not review_path.exists():
            raise AssertionError("missing image review sheet")
        if review_path.stat().st_size < 500:
            raise AssertionError("image review sheet looks too small to be useful")

        paginated_review_payload = {
            "products": [
                {"name": f"分页复核测试 {index + 1}", "images": [str(image_a)]}
                for index in range(8)
            ]
        }
        paginated_review_json = tmp_path / "paginated-review-products.json"
        paginated_review_json.write_text(json.dumps(paginated_review_payload, ensure_ascii=False), encoding="utf-8")
        paginated_review_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "make_image_review_sheet.py"),
                "--input",
                str(paginated_review_json),
                "--out",
                str(tmp_path / "paginated-review.jpg"),
                "--columns",
                "1",
                "--thumb-width",
                "80",
                "--thumb-height",
                "9000",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if paginated_review_result.returncode != 0:
            raise AssertionError(
                "paginated image review sheet generation failed\nSTDOUT:\n"
                + paginated_review_result.stdout
                + "\nSTDERR:\n"
                + paginated_review_result.stderr
            )
        paginated_review_output = json.loads(paginated_review_result.stdout)
        paginated_paths = [Path(path) for path in paginated_review_output.get("review_sheets", [])]
        if len(paginated_paths) < 2:
            raise AssertionError(f"expected paginated review sheets, got {paginated_review_output!r}")
        for path in paginated_paths:
            if not path.exists():
                raise AssertionError(f"missing paginated review sheet: {path}")

        import generate_catalog_excel as generator_module

        real_excel_image = generator_module.ExcelImage
        image_initializations: list[str] = []

        def counting_excel_image(path: str):
            image_initializations.append(path)
            return real_excel_image(path)

        generator_module.ExcelImage = counting_excel_image
        try:
            generator_module.write_catalog(
                skill_dir / "assets" / "商品图册模板.xlsx",
                tmp_path / "image-init-count_商品图册.xlsx",
                [
                    {
                        "name": "图片初始化次数测试",
                        "category_path": ["测试分类"],
                        "model": "INIT-COUNT",
                        "price": "",
                        "description": "图片对象只初始化一次",
                        "remark": "",
                        "images": [image_a, image_b, image_a],
                    }
                ],
            )
        finally:
            generator_module.ExcelImage = real_excel_image
        assert_equal(
            len(image_initializations),
            3,
            "generator should initialize each image position once",
        )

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
        generator_payload = json.loads(result.stdout)
        assert_key_exists(generator_payload, "timings", "generator output")
        for timing_key in ["read_json_seconds", "embed_images_seconds", "save_catalog_workbook_seconds"]:
            assert_key_exists(generator_payload["timings"], timing_key, "generator timings")
        assert_key_exists(generator_payload, "catalog_image_check", "generator output")
        generator_image_check = generator_payload["catalog_image_check"]
        assert_equal(generator_image_check["image_count"], 17, "generator image layout check image count")
        assert_equal(generator_image_check["media_count"], 17, "generator image layout check media count")
        assert_equal(generator_image_check["one_cell_anchor_count"], 0, "generator image layout check one-cell anchors")
        assert_equal(generator_image_check["edit_as_two_cell_count"], 17, "generator image layout check two-cell behavior")
        assert_equal(generator_image_check["same_cell_anchor_count"], 17, "generator image layout check same-cell anchors")
        assert_equal(generator_image_check["oversized_display_count"], 0, "generator image layout check oversized images")
        assert_equal(generator_image_check["max_display_width_pixels"], 220, "generator image layout check max display width")
        if generator_image_check["max_display_height_pixels"] > generator_image_check["preview_max_height_pixels"]:
            raise AssertionError(f"generator image layout check max display height: {generator_image_check!r}")

        skip_layout_result = subprocess.run(
            [
                sys.executable,
                str(generator),
                "--input",
                str(input_json),
                "--out-dir",
                str(tmp_path),
                "--source-name",
                "skip-layout-check",
                "--skip-layout-check",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if skip_layout_result.returncode != 0:
            raise AssertionError(
                "generator skip-layout-check failed\nSTDOUT:\n"
                + skip_layout_result.stdout
                + "\nSTDERR:\n"
                + skip_layout_result.stderr
            )
        skip_layout_payload = json.loads(skip_layout_result.stdout)
        assert_key_exists(skip_layout_payload, "timings", "skip layout generator output")
        assert_key_exists(skip_layout_payload, "catalog_image_check", "skip layout generator output")
        assert_equal(
            skip_layout_payload["catalog_image_check"].get("skipped"),
            True,
            "skip layout generator should mark layout inspection skipped",
        )
        if "inspect_catalog_image_layout_seconds" in skip_layout_payload["timings"]:
            raise AssertionError(f"skip layout generator should not time layout inspection: {skip_layout_payload!r}")

        catalog_path = tmp_path / "测试资料_商品图册.xlsx"
        category_path = tmp_path / "测试资料_商品图册分类模板.xlsx"
        if not catalog_path.exists():
            raise AssertionError("missing catalog workbook")
        if not category_path.exists():
            raise AssertionError("missing category workbook")

        catalog = openpyxl.load_workbook(catalog_path)
        assert_equal(catalog.sheetnames, ["Sheet1", "Sheet2", "Sheet3"], "catalog workbook sheets")
        sheet1 = catalog["Sheet1"]
        sheet2 = catalog["Sheet2"]
        sheet3 = catalog["Sheet3"]
        assert_equal(
            [sheet1.cell(1, col).value for col in range(1, 8)],
            ["商品名称", "分类名称", "商品型号", "商品价格", "商品描述", "备注", "商品图片"],
            "Sheet1 headers",
        )
        assert_equal(sheet1["C2"].value, "BK-8511", "Sheet1 model column row 2")
        assert_equal(sheet1["B2"].value, "灯具/夹子灯", "Sheet1 category row 2 should keep two levels")
        assert_equal(sheet1["D2"].value, None, "Sheet1 price column row 2")
        assert_equal(sheet1["E2"].value, "材质：ABS\n产品尺寸：20x10x5 cm", "Sheet1 description row 2")
        assert_equal(sheet1["F4"].value, "长备注也需要自动换行显示完整", "Sheet1 remark row 4")
        assert_equal(
            sheet1["B7"].value,
            "ExactSheet ",
            "Sheet1 category from source_sheet should preserve exact worksheet title",
        )
        assert_equal(
            sheet1["E8"].value,
            "材质：钢\n产品尺寸：20x10x5 cm\n特点：防水，便携",
            "Sheet1 English descriptions should be translated to Chinese",
        )
        assert_equal(sheet1["G2"].value, None, "Sheet1 image cell should not contain paths")
        assert_equal(len(getattr(sheet1, "_images", [])), 17, "Sheet1 embedded image count")
        anchors = []
        image_dimensions = []
        for image in getattr(sheet1, "_images", []):
            marker = image.anchor._from
            anchors.append((marker.row + 1, marker.col + 1))
            image_dimensions.append((image.width, image.height))
        assert_equal(anchors[:3], [(2, 7), (2, 8), (3, 7)], "Sheet1 first image anchors")
        assert_equal(anchors[3:15], [(5, col) for col in range(7, 19)], "Sheet1 expands product images to the right")
        assert_equal(anchors[15:], [(6, 7), (6, 8)], "Sheet1 preserves duplicate image positions in one product row")
        assert_equal(
            image_dimensions[:3] + image_dimensions[15:],
            [(320, 180), (260, 160), (320, 180), (320, 180), (320, 180)],
            "Sheet1 image display dimensions should preserve source pixels",
        )
        assert_equal(len(getattr(sheet2, "_images", [])), 0, "Sheet2 embedded image count")
        assert_equal(len(getattr(sheet3, "_images", [])), 0, "Sheet3 embedded image count")
        with zipfile.ZipFile(catalog_path) as workbook_zip:
            drawing_xml_parts = [
                workbook_zip.read(name).decode("utf-8")
                for name in workbook_zip.namelist()
                if name.startswith("xl/drawings/drawing") and name.endswith(".xml")
            ]
            drawing_xml = "\n".join(drawing_xml_parts)
            if "<oneCellAnchor>" in drawing_xml or "<xdr:oneCellAnchor>" in drawing_xml:
                raise AssertionError("output workbook images should not be floating one-cell anchors")
            if drawing_xml.count("twoCellAnchor") < len(getattr(sheet1, "_images", [])):
                raise AssertionError("output workbook images should use two-cell anchors")
            if 'editAs="twoCell"' not in drawing_xml:
                raise AssertionError("output workbook images should move and size with cells")
            drawing_anchor_info = []
            for drawing_xml_part in drawing_xml_parts:
                root = ET.fromstring(drawing_xml_part)
                for anchor in root.iter():
                    if not anchor.tag.endswith("twoCellAnchor"):
                        continue
                    from_marker = next(child for child in anchor if child.tag.endswith("from"))
                    to_marker = next(child for child in anchor if child.tag.endswith("to"))

                    def marker_int(marker, name: str) -> int:
                        child = next(item for item in marker if item.tag.endswith(name))
                        return int(child.text or 0)

                    from_col = marker_int(from_marker, "col")
                    from_row = marker_int(from_marker, "row")
                    from_col_off = marker_int(from_marker, "colOff")
                    from_row_off = marker_int(from_marker, "rowOff")
                    to_col = marker_int(to_marker, "col")
                    to_row = marker_int(to_marker, "row")
                    to_col_off = marker_int(to_marker, "colOff")
                    to_row_off = marker_int(to_marker, "rowOff")
                    if from_col != to_col or from_row != to_row:
                        raise AssertionError(
                            "output workbook images should fit inside one target cell; "
                            f"got from=({from_row + 1}, {from_col + 1}) to=({to_row + 1}, {to_col + 1})"
                        )
                    drawing_anchor_info.append(
                        {
                            "position": (from_row + 1, from_col + 1),
                            "offset_pixels": (round(from_col_off / 9525), round(from_row_off / 9525)),
                            "size_pixels": (
                                round((to_col_off - from_col_off) / 9525),
                                round((to_row_off - from_row_off) / 9525),
                            ),
                        }
                    )
            assert_equal(
                [item["position"] for item in drawing_anchor_info],
                anchors,
                "Sheet1 drawing XML anchor positions",
            )
            anchor_display_sizes = [item["size_pixels"] for item in drawing_anchor_info]
            assert_equal(
                anchor_display_sizes[:3] + anchor_display_sizes[15:],
                [(220, 124), (220, 135), (220, 124), (220, 124), (220, 124)],
                "Sheet1 image display dimensions should fit the preview box without distortion",
            )
            if any(width > 220 or height > 160 for width, height in anchor_display_sizes):
                raise AssertionError(f"Sheet1 image display sizes exceed preview box: {anchor_display_sizes!r}")
            for index, (source_width, source_height) in enumerate([(320, 180), (260, 160), (320, 180)]):
                display_width, display_height = anchor_display_sizes[index]
                source_ratio = source_width / source_height
                display_ratio = display_width / display_height
                if abs(source_ratio - display_ratio) > 0.02:
                    raise AssertionError(
                        "Sheet1 image display should preserve aspect ratio: "
                        f"source={source_width}x{source_height}, display={display_width}x{display_height}"
                    )
            media_bytes = [
                workbook_zip.read(name)
                for name in workbook_zip.namelist()
                if name.startswith("xl/media/")
            ]
        if image_a.read_bytes() not in media_bytes:
            raise AssertionError("output workbook should embed original image bytes for lamp.png")
        if image_b.read_bytes() not in media_bytes:
            raise AssertionError("output workbook should embed original image bytes for lamp-side.png")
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
        if (sheet1.column_dimensions["G"].width or 0) > 36:
            raise AssertionError("Sheet1 image column G should use a practical preview width")
        if (sheet1.column_dimensions["H"].width or 0) > 36:
            raise AssertionError("Sheet1 image column H should use a practical preview width")
        if not 105 <= (sheet1.row_dimensions[2].height or 0) <= 130:
            raise AssertionError("Sheet1 rows with images should use a practical preview height")

        categories = openpyxl.load_workbook(category_path)["Sheet1"]
        assert_equal(
            [categories.cell(1, col).value for col in range(1, 3)],
            ["一级分类", "二级分类"],
            "category headers",
        )
        assert_equal(categories["C1"].value, None, "category template should not keep third-level header")
        assert_equal(categories["A2"].value, "灯具", "category row 2 level 1")
        assert_equal(categories["B2"].value, "夹子灯", "category row 2 level 2")
        assert_equal(categories["C2"].value, None, "category row 2 should not keep level 3")
        assert_equal(categories["A3"].value, "日用品", "category row 3 level 1")
        assert_equal(categories["B3"].value, "塑料杯", "category row 3 level 2")
        assert_equal(categories["A7"].value, "ExactSheet ", "category template preserves exact worksheet title")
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

        validate_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(input_json),
                "--allow-errors",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if validate_result.returncode != 0:
            raise AssertionError(
                "image validation command failed\nSTDOUT:\n"
                + validate_result.stdout
                + "\nSTDERR:\n"
                + validate_result.stderr
            )
        validate_payload = json.loads(validate_result.stdout)
        assert_key_exists(validate_payload, "timings", "image validation output")
        pseudo_product_json = tmp_path / "pseudo-products.json"
        pseudo_product_json.write_text(
            json.dumps(
                {
                    "products": [
                        {"name": "合计", "model": "合计", "images": []},
                        {"name": "说明：以上报价以现有规格为准", "model": "", "images": []},
                    ]
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        pseudo_validate_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(pseudo_product_json),
                "--allow-errors",
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if pseudo_validate_result.returncode != 0:
            raise AssertionError(
                "pseudo product validation command failed\nSTDOUT:\n"
                + pseudo_validate_result.stdout
                + "\nSTDERR:\n"
                + pseudo_validate_result.stderr
            )
        pseudo_validate_payload = json.loads(pseudo_validate_result.stdout)
        pseudo_error_codes = {item["code"] for item in pseudo_validate_payload["findings"] if item["level"] == "error"}
        assert_equal("pseudo_product_row" in pseudo_error_codes, True, "validation rejects quote footer pseudo products")
        audit_cache_path = input_json.with_suffix(input_json.suffix + ".image_audit_cache.json")
        if not audit_cache_path.exists():
            raise AssertionError("image validation did not write audit cache sidecar")
        cached_review_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "make_image_review_sheet.py"),
                "--input",
                str(input_json),
                "--out",
                str(tmp_path / "review-from-cache.jpg"),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if cached_review_result.returncode != 0:
            raise AssertionError(
                "cached image review sheet generation failed\nSTDOUT:\n"
                + cached_review_result.stdout
                + "\nSTDERR:\n"
                + cached_review_result.stderr
            )
        cached_review_payload = json.loads(cached_review_result.stdout)
        if cached_review_payload["timings"].get("audit_cache_entries", 0) <= 0:
            raise AssertionError(f"review did not reuse audit cache: {cached_review_payload!r}")

        cache_freshness_image = tmp_path / "cache-freshness.png"
        cache_source = Image.new("RGB", (220, 180), "white")
        cache_draw = ImageDraw.Draw(cache_source)
        cache_draw.rectangle((55, 42, 175, 138), fill=(40, 90, 160))
        cache_source.save(cache_freshness_image, format="PNG")
        cache_freshness_json = tmp_path / "cache-freshness-products.json"
        cache_freshness_json.write_text(
            json.dumps(
                {
                    "products": [
                        {
                            "name": "缓存刷新测试商品",
                            "model": "CACHE-1",
                            "images": [str(cache_freshness_image)],
                        }
                    ]
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        cache_first_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(cache_freshness_json),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if cache_first_result.returncode != 0:
            raise AssertionError(
                "cache freshness initial validation failed\nSTDOUT:\n"
                + cache_first_result.stdout
                + "\nSTDERR:\n"
                + cache_first_result.stderr
            )
        Image.new("RGB", (20, 20), "white").save(cache_freshness_image, format="PNG")
        cache_second_result = subprocess.run(
            [
                sys.executable,
                str(script_dir / "validate_product_images.py"),
                "--input",
                str(cache_freshness_json),
            ],
            cwd=skill_dir,
            text=True,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        if cache_second_result.returncode == 0:
            raise AssertionError(
                "image audit cache should be invalidated when image bytes change\nSTDOUT:\n"
                + cache_second_result.stdout
                + "\nSTDERR:\n"
                + cache_second_result.stderr
            )
        cache_second_payload = json.loads(cache_second_result.stdout)
        cache_second_error_codes = {
            item["code"] for item in cache_second_payload["findings"] if item["level"] == "error"
        }
        assert_equal(
            "bad_image_content" in cache_second_error_codes,
            True,
            "image audit cache refresh detects changed invalid image content",
        )

        if powershell:
            extracted_dir = tmp_path / "excel-media"
            extract_result = subprocess.run(
                [
                    powershell,
                    "-NoProfile",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(repo_dir / "run_catalog_tool.ps1"),
                    "extract-excel-images",
                    "-Excel",
                    str(catalog_path),
                    "-OutDir",
                    str(extracted_dir),
                    "-Prefix",
                    "media",
                    "-Python",
                    sys.executable,
                ],
                text=True,
                encoding="utf-8",
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            if extract_result.returncode != 0:
                raise AssertionError(
                    "Excel media extraction command failed\nSTDOUT:\n"
                    + extract_result.stdout
                    + "\nSTDERR:\n"
                    + extract_result.stderr
                )
            extract_payload = json.loads(extract_result.stdout)
            assert_equal(extract_payload["count"], 17, "Excel media extraction count")
            extracted_bytes = [Path(record["path"]).read_bytes() for record in extract_payload["images"]]
            if image_a.read_bytes() not in extracted_bytes:
                raise AssertionError("Excel media extraction should copy original lamp.png bytes")
            if image_b.read_bytes() not in extracted_bytes:
                raise AssertionError("Excel media extraction should copy original lamp-side.png bytes")

    print("self_test passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
