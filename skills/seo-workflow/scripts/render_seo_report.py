"""Render a client SEO presentation from a UTF-8 JSON brief."""
import argparse
import json
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt


INK = RGBColor.from_string("17304A")
ACCENT = RGBColor.from_string("006B75")
MUTED = RGBColor.from_string("526779")
PALETTE = ("006B75", "527BB5", "B86329", "7B5DA6")


def add_text(slide, lines, top, height, size, color, bold=False):
    frame = slide.shapes.add_textbox(
        Inches(0.65), Inches(top), Inches(12), Inches(height)
    ).text_frame
    frame.word_wrap = True
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.font.name = "Arial"
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = color
        paragraph.space_after = Pt(5)


def add_table(slide, data, height):
    columns = data["columns"]
    rows = [columns, *data["rows"]]
    if not columns or any(len(row) != len(columns) for row in rows):
        raise ValueError("Table rows must match the column count")
    table = slide.shapes.add_table(
        len(rows), len(columns), Inches(0.7), Inches(1.45), Inches(11.9), Inches(height)
    ).table
    for row_index, row in enumerate(rows):
        for column_index, value in enumerate(row):
            cell = table.cell(row_index, column_index)
            cell.text = "—" if value is None else str(value)
            cell.fill.solid()
            background = "006B75" if row_index == 0 else ("FFFFFF" if row_index % 2 else "EDF4F7")
            cell.fill.fore_color.rgb = RGBColor.from_string(background)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.name = "Arial"
                paragraph.font.size = Pt(14)
                paragraph.font.bold = row_index == 0
                paragraph.font.color.rgb = RGBColor.from_string("FFFFFF") if row_index == 0 else INK


def add_chart(slide, data, height):
    chart_types = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS}
    chart_type = data["type"]
    series = data["series"]
    categories = data["categories"]
    if not categories or not series or any(len(item["values"]) != len(categories) for item in series):
        raise ValueError("Chart series must match the category count")
    chart_data = CategoryChartData()
    chart_data.categories = categories
    for item in series:
        chart_data.add_series(item["name"], item["values"])
    chart = slide.shapes.add_chart(
        chart_types[chart_type], Inches(0.7), Inches(1.45), Inches(11.9), Inches(height), chart_data
    ).chart
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    for index, item in enumerate(chart.series):
        color = RGBColor.from_string(PALETTE[index % len(PALETTE)])
        if chart_type == "line":
            item.format.line.color.rgb = color
        else:
            item.format.fill.solid()
            item.format.fill.fore_color.rgb = color


def render(brief, output):
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    presentation.core_properties.title = f"Отчёт по SEO-продвижению {brief['site']}"
    blank = presentation.slide_layouts[6]

    cover = presentation.slides.add_slide(blank)
    add_text(cover, [brief["period"]], 1.65, 0.6, 20, ACCENT, bold=True)
    add_text(cover, ["Отчёт по SEO-продвижению"], 2.45, 1.45, 42, INK, bold=True)
    add_text(cover, [brief["site"]], 4.2, 0.7, 26, MUTED)

    for number, content in enumerate(brief["slides"], start=2):
        slide = presentation.slides.add_slide(blank)
        add_text(slide, [content["title"]], 0.45, 0.85, 26, INK, bold=True)
        body = content.get("body", [])
        has_visual = "table" in content or "chart" in content
        if "table" in content and "chart" in content:
            raise ValueError(f"Slide {number} may contain one table or chart")
        height = 3.65 if body else 4.85
        if "table" in content:
            add_table(slide, content["table"], height)
        if "chart" in content:
            add_chart(slide, content["chart"], height)
        if body:
            add_text(slide, body, 5.25 if has_visual else 1.5, 1.45 if has_visual else 5.3,
                     16 if has_visual else 20, INK)
        footer = f"{number}  |  {brief['site']}  |  {brief['period']}"
        if content.get("source"):
            footer += f"  |  {content['source']}"
        add_text(slide, [footer], 6.96, 0.45, 10, MUTED)
    presentation.save(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("brief", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    render(json.loads(args.brief.read_text(encoding="utf-8")), args.output)


if __name__ == "__main__":
    main()
