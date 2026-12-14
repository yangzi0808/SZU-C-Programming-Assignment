from __future__ import annotations

import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


BODY_FONT = "宋体"
LATIN_FONT = "Times New Roman"
CODE_FONT = "Consolas"
BLACK = RGBColor(0, 0, 0)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def set_run_font(run, family: str, size: float, bold: bool = False) -> None:
    run.font.name = family
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = BLACK
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), family)


def configure_document(document: Document) -> None:
    section = document.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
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
    title_run = title.add_run("C程序设计作业")
    set_run_font(title_run, BODY_FONT, 22, bold=True)

    identity = document.add_paragraph()
    identity.alignment = WD_ALIGN_PARAGRAPH.LEFT
    identity.paragraph_format.left_indent = Cm(0)
    identity.paragraph_format.first_line_indent = Cm(0)
    identity.paragraph_format.space_before = Pt(0)
    identity.paragraph_format.space_after = Pt(14)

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


def add_source(document: Document, source_text: str) -> None:
    text = source_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    for line in text.split("\n"):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = Pt(10.6)
        paragraph.paragraph_format.left_indent = Cm(0.15)
        paragraph.paragraph_format.keep_together = True

        run = paragraph.add_run(line if line else " ")
        set_run_font(run, CODE_FONT, 9.5)
        for text_node in run._r.xpath(".//w:t"):
            text_node.set(XML_SPACE, "preserve")


def add_screenshot(document: Document, image_path: Path, alt_text: str) -> None:
    gap = document.add_paragraph()
    gap.paragraph_format.space_after = Pt(0)
    gap.paragraph_format.line_spacing = 1
    gap_run = gap.add_run(" ")
    set_run_font(gap_run, LATIN_FONT, 4)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(3)
    paragraph.paragraph_format.space_after = Pt(0)
    picture_run = paragraph.add_run()
    shape = picture_run.add_picture(str(image_path), width=Cm(16.4))
    doc_pr = shape._inline.docPr
    doc_pr.set("descr", alt_text)
    doc_pr.set("title", alt_text)


def add_analysis(document: Document, lines: list[str]) -> None:
    if not lines:
        return
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(9)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.1

    label = paragraph.add_run("分析：")
    set_run_font(label, BODY_FONT, 10.5, bold=True)
    for index, line in enumerate(lines):
        if index:
            paragraph.add_run().add_break()
        run = paragraph.add_run(line)
        set_run_font(run, BODY_FONT, 10.5)


def build(manifest_path: Path, output_path: Path) -> None:
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    document = Document()
    configure_document(document)
    document.core_properties.title = manifest["title"]
    document.core_properties.subject = "C语言程序设计作业"
    document.core_properties.author = manifest["student_name"]

    add_front_matter(document, manifest["student_name"], manifest["student_id"])

    for index, item in enumerate(manifest["items"]):
        source_path = Path(item["source"])
        image_path = Path(item["image"])
        if not source_path.is_file():
            raise FileNotFoundError(source_path)
        if not image_path.is_file():
            raise FileNotFoundError(image_path)

        add_heading(document, item["heading"], first=index == 0)
        add_source(document, source_path.read_text(encoding="utf-8-sig"))
        add_screenshot(document, image_path, f'{item["heading"]} 源码与运行结果截图')
        add_analysis(document, item.get("analysis", []))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    build(args.manifest, args.output)


if __name__ == "__main__":
    main()
