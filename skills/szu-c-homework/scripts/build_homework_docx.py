from __future__ import annotations

import argparse
import json
import math
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image


BODY_FONT = "宋体"
LATIN_FONT = "Times New Roman"
CODE_FONT = "Consolas"
BLACK = RGBColor(0, 0, 0)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

PAGE_HEIGHT_CM = 29.7
USABLE_HEIGHT_CM = 29.7 - 1.7 - 1.6
FRONT_MATTER_HEIGHT_CM = 2.3
HEADING_HEIGHT_CM = 0.78
IMAGE_GAP_CM = 0.24
SAFETY_MARGIN_CM = 0.18
CM_PER_POINT = 2.54 / 72

LAYOUT_CANDIDATES = [
    (9.5, 16.4),
    (9.0, 16.4),
    (9.0, 15.5),
    (8.5, 15.5),
    (8.5, 14.5),
    (8.0, 14.5),
    (8.0, 13.5),
    (8.0, 13.0),
    (7.5, 12.5),
    (7.5, 12.0),
    (7.5, 11.5),
]


class LayoutOverflowError(RuntimeError):
    pass


def set_run_font(run, family: str, size: float, bold: bool = False) -> None:
    run.font.name = family
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = BLACK
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), family)


def configure_document(document: Document) -> None:
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(PAGE_HEIGHT_CM)
    section.top_margin = Cm(1.7)
    section.bottom_margin = Cm(1.6)
    section.left_margin = Cm(1.9)
    section.right_margin = Cm(1.9)
    section.header_distance = Cm(0.8)
    section.footer_distance = Cm(0.8)

    normal = document.styles["Normal"]
    normal.font.name = LATIN_FONT
    normal.font.size = Pt(11)
    normal.font.color.rgb = BLACK
    normal._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), BODY_FONT)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.1


def add_front_matter(document: Document, name: str, student_id: str) -> None:
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(10)
    title.paragraph_format.keep_with_next = True
    title_run = title.add_run("C程序设计作业")
    set_run_font(title_run, BODY_FONT, 22, bold=True)

    identity = document.add_paragraph()
    identity.alignment = WD_ALIGN_PARAGRAPH.LEFT
    identity.paragraph_format.left_indent = Cm(0)
    identity.paragraph_format.first_line_indent = Cm(0)
    identity.paragraph_format.space_before = Pt(0)
    identity.paragraph_format.space_after = Pt(14)
    identity.paragraph_format.keep_with_next = True

    label_name = identity.add_run("姓名：")
    set_run_font(label_name, BODY_FONT, 12)
    name_run = identity.add_run(name)
    set_run_font(name_run, BODY_FONT, 12, bold=True)
    spacer = identity.add_run("        ")
    set_run_font(spacer, LATIN_FONT, 12)
    label_id = identity.add_run("学号：")
    set_run_font(label_id, BODY_FONT, 12)
    id_run = identity.add_run(student_id)
    set_run_font(id_run, LATIN_FONT, 12)


def add_heading(document: Document, heading: str, first: bool) -> None:
    paragraph = document.add_paragraph()
    if not first:
        paragraph.paragraph_format.page_break_before = True
    paragraph.paragraph_format.space_before = Pt(0 if first else 2)
    paragraph.paragraph_format.space_after = Pt(7)
    paragraph.paragraph_format.keep_with_next = True

    run = paragraph.add_run(heading)
    set_run_font(run, BODY_FONT, 12, bold=True)


def add_source(document: Document, source_text: str, font_size: float) -> None:
    text = source_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    line_spacing = font_size * 1.12
    for line in text.split("\n"):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = Pt(line_spacing)
        paragraph.paragraph_format.left_indent = Cm(0.15)
        paragraph.paragraph_format.keep_together = True
        paragraph.paragraph_format.keep_with_next = True

        run = paragraph.add_run(line if line else " ")
        set_run_font(run, CODE_FONT, font_size)
        for text_node in run._r.xpath(".//w:t"):
            text_node.set(XML_SPACE, "preserve")


def add_screenshot(document: Document, image_path: Path, width_cm: float, alt_text: str) -> None:
    gap = document.add_paragraph()
    gap.paragraph_format.space_after = Pt(0)
    gap.paragraph_format.line_spacing = Pt(7)
    gap.paragraph_format.keep_with_next = True
    gap_run = gap.add_run(" ")
    set_run_font(gap_run, LATIN_FONT, 4)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.keep_together = True
    picture_run = paragraph.add_run()
    shape = picture_run.add_picture(str(image_path), width=Cm(width_cm))
    doc_pr = shape._inline.docPr
    doc_pr.set("descr", alt_text)
    doc_pr.set("title", alt_text)


def add_analysis(document: Document, lines: list[str]) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(9)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.1
    paragraph.paragraph_format.keep_together = True

    label = paragraph.add_run("分析：")
    set_run_font(label, BODY_FONT, 10.5, bold=True)
    for index, line in enumerate(lines):
        if index:
            paragraph.add_run().add_break()
        run = paragraph.add_run(line)
        set_run_font(run, BODY_FONT, 10.5)


def validate_analysis_fields(item: dict) -> None:
    heading = item.get("heading", "<unknown>")
    required = item.get("analysis_required")
    if not isinstance(required, bool):
        raise ValueError(f"{heading}: analysis_required must be true or false")
    lines = item.get("analysis", [])
    if required:
        if not item.get("analysis_basis"):
            raise ValueError(f"{heading}: analysis_required=true needs analysis_basis from the assignment")
        if not isinstance(lines, list) or not any(str(line).strip() for line in lines):
            raise ValueError(f"{heading}: analysis_required=true needs non-empty analysis text")
    elif lines:
        raise ValueError(f"{heading}: analysis text is forbidden when analysis_required=false")


def estimate_analysis_height(lines: list[str]) -> float:
    if not lines:
        return 0.0
    visual_lines = 0
    for line in lines:
        chars_per_line = 44
        visual_lines += max(1, math.ceil(len(str(line)) / chars_per_line))
    return 0.32 + visual_lines * 10.5 * 1.12 * CM_PER_POINT


def choose_layout(
    heading: str,
    source_line_count: int,
    image_width_px: int,
    image_height_px: int,
    analysis_lines: list[str],
    first: bool,
) -> dict:
    budget = USABLE_HEIGHT_CM - SAFETY_MARGIN_CM
    if first:
        budget -= FRONT_MATTER_HEIGHT_CM
    analysis_height = estimate_analysis_height(analysis_lines)

    for code_font, image_width in LAYOUT_CANDIDATES:
        code_height = source_line_count * code_font * 1.12 * CM_PER_POINT
        image_height = image_width * image_height_px / image_width_px
        estimated = HEADING_HEIGHT_CM + code_height + IMAGE_GAP_CM + image_height + analysis_height
        if estimated <= budget:
            return {
                "heading": heading,
                "fit": True,
                "code_font_pt": code_font,
                "code_line_spacing_pt": round(code_font * 1.12, 2),
                "image_width_cm": image_width,
                "estimated_height_cm": round(estimated, 2),
                "available_height_cm": round(budget, 2),
                "remaining_cm": round(budget - estimated, 2),
            }

    smallest = LAYOUT_CANDIDATES[-1]
    minimum_height = (
        HEADING_HEIGHT_CM
        + source_line_count * smallest[0] * 1.12 * CM_PER_POINT
        + IMAGE_GAP_CM
        + smallest[1] * image_height_px / image_width_px
        + analysis_height
    )
    raise LayoutOverflowError(
        f"{heading}: cannot fit one item on one page at readable minimums "
        f"(needs about {minimum_height:.1f} cm, available {budget:.1f} cm; "
        f"code_font>={smallest[0]} pt, image_width>={smallest[1]} cm)"
    )


def build(manifest_path: Path, output_path: Path, layout_report_path: Path | None = None) -> dict:
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    document = Document()
    configure_document(document)
    document.core_properties.title = manifest["title"]
    document.core_properties.subject = "C语言程序设计作业"
    document.core_properties.author = manifest["student_name"]

    add_front_matter(document, manifest["student_name"], manifest["student_id"])
    report_items: list[dict] = []

    for index, item in enumerate(manifest["items"]):
        validate_analysis_fields(item)
        source_path = Path(item["source"])
        image_path = Path(item["image"])
        if not source_path.is_file():
            raise FileNotFoundError(source_path)
        if not image_path.is_file():
            raise FileNotFoundError(image_path)

        source_text = source_path.read_text(encoding="utf-8-sig")
        normalized_source = source_text.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
        source_lines = normalized_source.split("\n")
        with Image.open(image_path) as image:
            image_width_px, image_height_px = image.size

        analysis_lines = item.get("analysis", []) if item["analysis_required"] else []
        layout = choose_layout(
            item["heading"],
            len(source_lines),
            image_width_px,
            image_height_px,
            analysis_lines,
            first=index == 0,
        )

        add_heading(document, item["heading"], first=index == 0)
        add_source(document, normalized_source, layout["code_font_pt"])
        add_screenshot(
            document,
            image_path,
            layout["image_width_cm"],
            f'{item["heading"]} 源码与运行结果截图',
        )
        if item["analysis_required"]:
            add_analysis(document, analysis_lines)

        layout["source_lines"] = len(source_lines)
        layout["analysis"] = item["analysis_required"]
        report_items.append(layout)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)
    report = {
        "ok": True,
        "output": str(output_path.resolve()),
        "item_count": len(report_items),
        "analysis_count": sum(1 for item in report_items if item["analysis"]),
        "items": report_items,
    }
    if layout_report_path:
        layout_report_path.parent.mkdir(parents=True, exist_ok=True)
        layout_report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    return report


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--layout-report", type=Path)
    args = parser.parse_args()
    try:
        report = build(args.manifest, args.output, args.layout_report)
    except Exception as error:
        print(
            json.dumps(
                {
                    "ok": False,
                    "error_type": type(error).__name__,
                    "error": str(error),
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 1
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
