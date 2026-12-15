"""Render client-ready site recommendations from a structured JSON brief."""
import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt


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

    for group in brief["sections"]:
        document.add_heading(group["title"], 1)
        for task in group["tasks"]:
            document.add_heading(task["title"], 2)
            document.add_paragraph(task["observation"])
            document.add_paragraph(task["action"])
            if "table" in task:
                columns = task["table"]["columns"]
                table = document.add_table(rows=1, cols=len(columns), style="Light Shading Accent 1")
                for row_index, values in enumerate([columns, *task["table"]["rows"]]):
                    if len(values) != len(columns):
                        raise ValueError(f"Incorrect number of table cells in {task['title']}")
                    row = table.rows[0] if row_index == 0 else table.add_row()
                    for cell, value in zip(row.cells, values):
                        cell.text = value
            if "image" in task:
                image_path = asset_dir / task["image"]
                content_width = section.page_width - section.left_margin - section.right_margin
                document.add_picture(str(image_path), width=content_width)
                if task.get("image_caption"):
                    document.add_paragraph(task["image_caption"], style="Caption")
            document.add_paragraph(task["acceptance"])
    document.save(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("brief", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    render(json.loads(args.brief.read_text(encoding="utf-8")), args.output, args.brief.parent)


if __name__ == "__main__":
    main()
