"""Render client-ready site recommendations from a structured JSON brief."""
import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Mm, Pt


def add_table(document, data, task_title):
    columns = data["columns"]
    rows = [columns, *data["rows"]]
    if not columns or any(len(row) != len(columns) for row in rows):
        raise ValueError(f"Incorrect number of table cells in {task_title}")

    table = document.add_table(rows=1, cols=len(columns), style="Light Shading Accent 1")
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for row_index, values in enumerate(rows):
        row = table.rows[0] if row_index == 0 else table.add_row()
        for cell, value in zip(row.cells, values):
            cell.text = value


def add_image(document, path, caption):
    section = document.sections[0]
    content_width = section.page_width - section.left_margin - section.right_margin
    picture = document.add_picture(str(path), width=content_width)
    max_height = Mm(175)
    if picture.height > max_height:
        picture.width = round(picture.width * max_height / picture.height)
        picture.height = max_height
    if caption:
        document.paragraphs[-1].paragraph_format.keep_with_next = True
        document.add_paragraph(caption, style="Caption")


def add_labeled_text(document, label, value):
    paragraph = document.add_paragraph()
    paragraph.add_run(f"{label}. ").bold = True
    paragraph.add_run(value)


def render(brief, output, asset_dir=Path(".")):
    document = Document()
    section = document.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = section.right_margin = Mm(22)
    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(11)

    title = "Рекомендации по оптимизации и развитию сайта"
    document.core_properties.title = title
    document.add_heading(title, 0).alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph(brief["site"]).alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph(brief["period"]).alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph(brief["intro"])

    if brief.get("query_coverage"):
        document.add_heading("Какие запросы прорабатываем", 1)
        add_table(document, brief["query_coverage"], "Какие запросы прорабатываем")

    task_number = 0
    for group in brief["sections"]:
        document.add_heading(group["title"], 1)
        for task in group["tasks"]:
            task_number += 1
            document.add_heading(f"{task_number}. {task['title']}", 2)
            for field, label in (("url", "Страница"), ("location", "Место"), ("observation", "Сейчас")):
                if task.get(field):
                    add_labeled_text(document, label, task[field])
            add_labeled_text(document, "Что сделать", task["action"])
            if "table" in task:
                add_table(document, task["table"], task["title"])
            if "image" in task:
                add_image(document, asset_dir / task["image"], task.get("image_caption"))
            for block in task.get("blocks", []):
                if "title" in block:
                    document.add_heading(block["title"], 3)
                for paragraph in block.get("paragraphs", []):
                    document.add_paragraph(paragraph)
                if "table" in block:
                    add_table(document, block["table"], task["title"])
                if "image" in block:
                    add_image(document, asset_dir / block["image"], block.get("image_caption"))
            if task.get("seo_reason"):
                add_labeled_text(document, "Почему это важно для SEO", task["seo_reason"])
            if task.get("target_queries"):
                add_labeled_text(document, "Запросы и страницы", task["target_queries"])
            add_labeled_text(document, "Как проверить", task["acceptance"])
    document.save(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("brief", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--validated", action="store_true", help="Require a complete audit review")
    args = parser.parse_args()
    brief = json.loads(args.brief.read_text(encoding="utf-8"))
    if args.validated:
        from validate_site_plan import validate

        errors = validate(brief)
        if errors:
            parser.exit(1, "\n".join(errors) + "\n")
    render(brief, args.output, args.brief.parent)


if __name__ == "__main__":
    main()
