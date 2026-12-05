"""Build the three-slide PowerPoint using native editable Office elements."""

from collections import defaultdict
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.presentation import Presentation as Deck
from pptx.slide import Slide
from pptx.text.text import TextFrame
from pptx.util import Inches, Pt

from .formatting import (
    BLUE,
    FONT,
    GREY,
    INK,
    LINE,
    NAVY,
    PALE,
    WHITE,
    chart_axis,
    chart_formats,
    shorten,
)
from .reporting import CALCULATION_LABELS, MONEY_LABELS, REVIEW_NOTE, ReportView

WIDTH = 40 / 3


def color(hexadecimal: str) -> RGBColor:
    return RGBColor.from_string(hexadecimal)


def write_text(
    frame: TextFrame,
    value: str,
    size: int,
    shade: str,
    *,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> None:
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.text = value
    for paragraph in frame.paragraphs:
        paragraph.alignment = align
        paragraph.font.name = FONT
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = color(shade)
        paragraph.space_after = Pt(0)
        paragraph.space_before = Pt(0)


def text(
    slide: Slide,
    value: str,
    x: float,
    y: float,
    w: float,
    h: float,
    size: int,
    shade: str = INK,
    *,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> None:
    frame = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    write_text(frame, value, size, shade, bold=bold, align=align)


def rectangle(slide: Slide, x: float, y: float, w: float, h: float, shade: str) -> None:
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color(shade)
    shape.line.fill.background()
    shape.element.xpath("./p:style/a:effectRef")[0].set("idx", "0")


def base_slide(deck: Deck, view: ReportView, number: int, title: str) -> Slide:
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color(WHITE)
    text(slide, title, 0.62, 0.41, 12.08, 0.54, 30, NAVY, bold=True)
    rectangle(slide, 0.62, 1.04, 12.08, 0.016, LINE)
    rectangle(slide, 0.62, 6.96, 12.08, 0.012, LINE)
    footer = (
        "Fictional demonstration data" if view.report.demonstration else "Acquisition target report"
    )
    text(slide, footer, 0.62, 7.04, 8, 0.24, 10, GREY)
    text(slide, f"{number} / 3", 11.46, 7.04, 1.24, 0.24, 10, GREY, align=PP_ALIGN.RIGHT)
    return slide


def overview(deck: Deck, view: ReportView) -> None:
    slide = base_slide(deck, view, 1, "Company Overview")
    year = view.latest_year
    text(slide, shorten(view.company, 130), 0.62, 1.21, 12.08, 0.84, 36, NAVY, bold=True)
    text(
        slide,
        f"{year}   |   {view.scope} statements   |   Currency: {view.currency}",
        0.64,
        2.13,
        12,
        0.34,
        16,
        GREY,
    )
    for index, metric in enumerate(("revenue", "ebitda", "net_income")):
        x = 0.62 + index * 4.1
        rectangle(slide, x, 2.81, 3.88, 1.49, PALE)
        rectangle(slide, x, 2.81, 3.88, 0.035, BLUE)
        text(slide, MONEY_LABELS[metric], x + 0.2, 3.04, 3.48, 0.29, 15, GREY, bold=True)
        text(
            slide, view.figures[metric, year].display, x + 0.2, 3.4, 3.48, 0.57, 29, NAVY, bold=True
        )
    for index, metric in enumerate(
        ("revenue_growth", "ebitda_margin", "ebit_margin", "net_profit_margin")
    ):
        x = 0.64 + index * 3.04
        text(slide, CALCULATION_LABELS[metric], x, 4.75, 2.87, 0.29, 13, GREY)
        text(slide, view.figures[metric, year].display, x, 5.08, 2.87, 0.45, 21, NAVY, bold=True)
    text(
        slide,
        "Source: Financial Report Extractor JSON. See Data Quality & Review Notes.",
        0.64,
        6.02,
        12,
        0.3,
        12,
        GREY,
    )
    text(slide, view.period_note, 0.64, 6.39, 12, 0.3, 11, GREY)


def revenue_chart(slide: Slide, view: ReportView) -> None:
    chart_data = CategoryChartData()
    chart_data.categories = [str(year) for year in view.years]
    label_format, axis_format = chart_formats(view.chart.points)
    chart_data.add_series("Revenue", view.chart.points, number_format=label_format)
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(7.0),
        Inches(2.47),
        Inches(5.7),
        Inches(3.19),
        chart_data,
    ).chart
    chart.has_legend = False
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = color(BLUE)
    chart.category_axis.tick_labels.font.name = FONT
    chart.category_axis.tick_labels.font.size = Pt(12)
    chart.category_axis.major_tick_mark = XL_TICK_MARK.NONE
    axis = chart.value_axis
    axis.minimum_scale = 0
    maximum, step = chart_axis(view.chart.points)
    axis.maximum_scale = float(maximum)
    axis.major_unit = float(step)
    axis.tick_labels.number_format = axis_format
    axis.tick_labels.font.name = FONT
    axis.tick_labels.font.size = Pt(10)
    axis.major_tick_mark = XL_TICK_MARK.NONE
    axis.major_gridlines.format.line.color.rgb = color(LINE)
    plot = chart.plots[0]
    plot.gap_width = 85
    plot.has_data_labels = True
    labels = plot.data_labels
    labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
    labels.number_format = label_format
    labels.font.name = FONT
    labels.font.size = Pt(12)
    labels.font.color.rgb = color(NAVY)


def performance(deck: Deck, view: ReportView) -> None:
    slide = base_slide(deck, view, 2, "Financial Performance")
    text(slide, shorten(view.company, 110), 0.62, 1.2, 12.08, 0.45, 19, NAVY, bold=True)
    records = [["Metric", *map(str, view.years)]]
    for metric, label in (MONEY_LABELS | CALCULATION_LABELS).items():
        records.append([label, *(view.figures[metric, year].display for year in view.years)])
    table = slide.shapes.add_table(
        len(records),
        len(records[0]),
        Inches(0.62),
        Inches(1.86),
        Inches(6.11),
        Inches(4.32),
    ).table
    table.columns[0].width = Inches(2.31)
    for column in list(table.columns)[1:]:
        column.width = Inches(3.8 / len(view.years))
    for row_index, record in enumerate(records):
        for column_index, value in enumerate(record):
            cell = table.cell(row_index, column_index)
            cell.fill.solid()
            cell.fill.fore_color.rgb = color(
                NAVY if not row_index else (PALE if row_index % 2 else WHITE)
            )
            cell.margin_left = cell.margin_right = Inches(0.13)
            cell.margin_top = cell.margin_bottom = Inches(0.035)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            write_text(
                cell.text_frame,
                value,
                14,
                WHITE if not row_index else INK,
                bold=not row_index,
                align=PP_ALIGN.RIGHT if column_index else PP_ALIGN.LEFT,
            )
    text(slide, "Revenue comparison", 7.05, 1.78, 5.48, 0.36, 16, NAVY, bold=True)
    if view.chart.has_data:
        text(slide, view.chart.units, 7.07, 2.15, 5.43, 0.26, 11, GREY)
        revenue_chart(slide, view)
    if view.chart.note:
        y = 5.85 if view.chart.has_data else 2.67
        text(slide, view.chart.note, 7.07, y, 5.43, 0.63, 12, GREY)
    text(slide, view.period_note, 0.62, 6.45, 12, 0.32, 11, GREY)


def quality(deck: Deck, view: ReportView) -> None:
    slide = base_slide(deck, view, 3, "Data Quality & Review Notes")
    for index, status in enumerate(("EXTRACTED", "MISSING", "AMBIGUOUS")):
        x = 0.62 + index * 4.1
        rectangle(slide, x, 1.30, 3.88, 0.64, PALE)
        text(
            slide,
            f"{view.status_counts[status]}  {status.title()}",
            x + 0.16,
            1.38,
            3.56,
            0.46,
            17,
            NAVY,
            bold=True,
        )

    warnings = view.report.warnings
    text(
        slide,
        f"Upstream validation warnings ({len(warnings)})",
        0.62,
        2.19,
        5.8,
        0.31,
        16,
        NAVY,
        bold=True,
    )
    if not warnings:
        text(slide, "No upstream validation warnings.", 0.62, 2.65, 5.8, 0.46, 13)
    for index, warning in enumerate(warnings[:3]):
        pages = ", ".join(map(str, warning.source_pages))
        suffix = f" · pp. {pages}" if pages else ""
        year = f" {warning.reporting_year}" if warning.reporting_year else ""
        metric = f" · {MONEY_LABELS[warning.metric]}" if warning.metric is not None else ""
        label = f"{warning.code}{metric}{year}{suffix}"
        text(
            slide,
            shorten(f"{label}\n{warning.message}", 150),
            0.62,
            2.66 + index * 0.62,
            5.8,
            0.55,
            12,
        )

    text(
        slide,
        f"Unavailable calculations ({len(view.unavailable)})",
        6.79,
        2.19,
        5.91,
        0.31,
        16,
        NAVY,
        bold=True,
    )
    groups = defaultdict(list)
    for label, year, reason in view.unavailable:
        groups[reason].append(f"{label} {year}")
    if not groups:
        text(slide, "All displayed calculations supplied.", 6.79, 2.65, 5.9, 0.46, 13)
    for index, (reason, entries) in enumerate(list(groups.items())[:3]):
        text(
            slide,
            shorten(f"{reason} {'; '.join(entries)}", 150),
            6.79,
            2.66 + index * 0.62,
            5.91,
            0.55,
            12,
        )
    pages = ", ".join(map(str, view.source_pages)) or "None supplied"
    text(
        slide,
        shorten(f"Source PDF pages: {pages}  |  Statement scope: {view.scope}", 145),
        0.62,
        4.73,
        12.08,
        0.34,
        13,
        NAVY,
        bold=True,
    )
    text(slide, view.period_note, 0.62, 5.12, 12.08, 0.31, 12, GREY)
    text(
        slide,
        "See Excel’s Data Quality & Sources for all warnings, calculation notes and evidence.",
        0.62,
        5.49,
        12.08,
        0.34,
        12,
        GREY,
    )
    rectangle(slide, 0.62, 6.0, 12.08, 0.68, PALE)
    text(slide, REVIEW_NOTE, 0.82, 6.08, 11.68, 0.5, 12, NAVY)


def write_presentation(view: ReportView, path: Path) -> None:
    deck = Presentation()
    deck.slide_width = Inches(WIDTH)
    deck.slide_height = Inches(7.5)
    deck.core_properties.title = "Automated Deal Reporting"
    overview(deck, view)
    performance(deck, view)
    quality(deck, view)
    deck.save(path)
