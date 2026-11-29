from __future__ import annotations

import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def font(style, size, bold=False):
    style.font.name = "Times New Roman"
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    fonts = style._element.get_or_add_rPr().rFonts
    fonts.set(qn("w:eastAsia"), "宋体")
    fonts.set(qn("w:cs"), "Times New Roman")


def default_styles(document):
    section = document.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.5)
    section.top_margin = section.bottom_margin = Cm(2.8)

    normal = document.styles["Normal"]
    font(normal, 13.5)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.widow_control = False

    label = document.styles.add_style("Slide Page", WD_STYLE_TYPE.PARAGRAPH)
    label.base_style = normal
    font(label, 14.5, True)
    label.paragraph_format.space_before = Pt(9)
    label.paragraph_format.space_after = Pt(8)
    label.paragraph_format.keep_with_next = True

    picture = document.styles.add_style("Slide Thumbnail", WD_STYLE_TYPE.PARAGRAPH)
    picture.base_style = normal
    picture.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    picture.paragraph_format.line_spacing = 1
    picture.paragraph_format.space_after = Pt(5)
    picture.paragraph_format.keep_with_next = True

    speech = document.styles.add_style("Speech Text", WD_STYLE_TYPE.PARAGRAPH)
    speech.base_style = normal
    speech.paragraph_format.first_line_indent = Pt(27)
    speech.paragraph_format.keep_together = True
    speech._element.get_or_add_pPr().ind.set(qn("w:firstLineChars"), "200")


def load_pages(plan):
    records = json.loads(plan.read_text(encoding="utf-8-sig"))
    if not isinstance(records, list) or not records:
        raise ValueError("The plan must be a non-empty list of slide records.")
    previous = 0
    for record in records:
        page_number = record["page"]
        if type(page_number) is not int or page_number <= previous:
            raise ValueError("Page numbers must be positive and strictly increasing.")
        image = plan.parent / record["image"]
        if not image.is_file():
            raise FileNotFoundError(f"Page {page_number}: {image}")
        parts = record["text"].strip().split("\n\n")
        if not parts or not all(text.strip() for text in parts):
            raise ValueError(f"Page {page_number} has an empty speech paragraph.")
        width = float(record.get("width_cm", 7.5))
        if not 0 < width <= 16:
            raise ValueError(f"Page {page_number}: screenshot width must fit the body area.")
        yield page_number, image, parts, width
        previous = page_number


def build(plan, output, title):
    pages = list(load_pages(plan))
    doc = Document()
    doc.core_properties.title = title
    default_styles(doc)
    for number, image, parts, width in pages:
        doc.add_paragraph(f"Page {number}", "Slide Page")
        screenshot = doc.add_paragraph(style="Slide Thumbnail").add_run()
        screenshot.add_picture(str(image), width=Cm(width))
        for index, body in enumerate(parts):
            para = doc.add_paragraph(body.strip(), "Speech Text")
            para.paragraph_format.keep_with_next = index < len(parts) - 1
    doc.save(output)


def main():
    parser = argparse.ArgumentParser(description="Build an editable Page / screenshot / speech DOCX.")
    parser.add_argument("plan", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--title", default="逐页讲稿")
    args = parser.parse_args()
    if args.output.exists():
        parser.error(f"Output already exists: {args.output}")
    build(args.plan, args.output, args.title)


if __name__ == "__main__":
    main()

