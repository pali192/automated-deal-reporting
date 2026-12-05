"""Build the two-sheet workbook and its native revenue chart."""

import json
from itertools import zip_longest
from math import ceil
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import Cell
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, NumData, NumVal, StrData, StrRef, StrVal
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .formatting import (
    BLUE,
    FONT,
    GREY,
    INK,
    NAVY,
    PALE,
    PERCENT_FORMAT,
    WHITE,
    chart_axis,
    chart_formats,
    money_cell_format,
    percentage_cell,
)
from .reporting import (
    CALCULATION_LABELS,
    MONEY_LABELS,
    PERIOD_LABELS,
    QUALITY_SHEET,
    REVIEW_NOTE,
    ReportView,
)

QUALITY_WIDTHS = (23, 11, 20, 17, 47, 57, 49)


def put(sheet: Worksheet, row: int, column: int, value: object) -> Cell:
    cell = sheet.cell(row, column, value)
    if isinstance(value, str):
        # Force an inline string even if openpyxl recognizes a formula or error literal.
        cell.data_type = "s"
    return cell


def band(
    sheet: Worksheet, row: int, labels: list[str], *, dark: bool = True, size: int = 11
) -> None:
    for column, label in enumerate(labels, 1):
        cell = put(sheet, row, column, label)
        cell.font = Font(name=FONT, size=size, bold=True, color=WHITE if dark else NAVY)
        cell.fill = PatternFill("solid", fgColor=NAVY if dark else PALE)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = 23 if size < 15 else 30


def banner(sheet: Worksheet, row: int, last: int, value: str, *, size: int = 11) -> None:
    band(sheet, row, [value, *[""] * (last - 1)], size=size)
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last)


def note(sheet: Worksheet, row: int, last: int, value: str, *, height: int = 23) -> None:
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last)
    cell = put(sheet, row, 1, value)
    cell.font = Font(name=FONT, size=10, color=GREY)
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = height


def setup(sheet: Worksheet, widths: tuple[int, ...], freeze: str) -> None:
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = freeze
    for column, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(column)].width = width


def add_revenue_chart(sheet: Worksheet, view: ReportView) -> None:
    first, last = 2, 1 + len(view.years)
    label_format, axis_format = chart_formats(view.chart.points)
    for row, (year, point) in enumerate(zip(view.years, view.chart.points, strict=True), first):
        put(sheet, row, 16, str(year))
        put(sheet, row, 17, point)
    sheet.column_dimensions["P"].hidden = True
    sheet.column_dimensions["Q"].hidden = True

    chart = BarChart()
    chart.type = "col"
    chart.title = "Revenue comparison"
    chart.height, chart.width = 10.1, 15.9
    chart.legend = None
    chart.gapWidth = 85
    chart.x_axis.axPos = "b"
    chart.x_axis.delete = False
    chart.y_axis.axPos = "l"
    chart.y_axis.delete = False
    chart.y_axis.title = view.chart.units
    chart.y_axis.scaling.min = 0
    maximum, step = chart_axis(view.chart.points)
    chart.y_axis.scaling.max = float(maximum)
    chart.y_axis.majorUnit = float(step)
    chart.y_axis.numFmt = axis_format
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "nextTo"
    chart.visible_cells_only = False
    chart.display_blanks = "gap"
    chart.dLbls = DataLabelList(showVal=True, dLblPos="outEnd", numFmt=label_format)
    chart.add_data(Reference(sheet, min_col=17, min_row=first, max_row=last))
    categories = Reference(sheet, min_col=16, min_row=first, max_row=last)
    chart.series[0].cat = AxDataSource(
        strRef=StrRef(
            f=str(categories),
            strCache=StrData(
                ptCount=len(view.years),
                pt=[StrVal(idx=index, v=str(year)) for index, year in enumerate(view.years)],
            ),
        )
    )
    chart.series[0].val.numRef.numCache = NumData(
        formatCode=label_format,
        ptCount=len(view.years),
        pt=[
            NumVal(idx=index, v=point)
            for index, point in enumerate(view.chart.points)
            if point is not None
        ],
    )
    chart.series[0].graphicalProperties.solidFill = BLUE
    chart.series[0].graphicalProperties.line.noFill = True
    sheet.add_chart(chart, "G6")


def financial_overview(sheet: Worksheet, view: ReportView) -> None:
    setup(sheet, (25, 26, 21, 26, 21), "B7")
    banner(sheet, 1, 5, "Financial Overview", size=17)
    note(sheet, 2, 5, view.company, height=34)
    sheet["A2"].font = Font(name=FONT, size=15, color=NAVY, bold=True)
    note(
        sheet,
        3,
        5,
        f"{view.scope} statements  |  Currency: {view.currency}  |  Amounts in full currency units",
    )
    if view.report.demonstration:
        note(sheet, 4, 5, "Fictional demonstration data")
    headers = ["Financial metric"]
    for year in view.years:
        headers.extend([str(year), "Extraction status"])
    band(sheet, 6, headers)
    labels = MONEY_LABELS | CALCULATION_LABELS
    for row, (metric, label) in enumerate(labels.items(), 7):
        put(sheet, row, 1, label)
        for column, year in enumerate(view.years, 1):
            figure = view.figures[metric, year]
            entry = view.values.get((metric, year))
            value = figure.display
            number_format = "General"
            status = figure.status
            if figure.amount is not None:
                value = figure.amount
                currency = figure.currency if view.report.currency is None else None
                number_format = money_cell_format(value, currency)
                if entry.period != "calendar_year":
                    status += "\n" + PERIOD_LABELS[entry.period]
            elif figure.percentage is not None:
                value, number_format = percentage_cell(figure.percentage)
            cell = put(sheet, row, column * 2, value)
            cell.number_format = number_format
            if figure.percentage is not None and (
                number_format != PERCENT_FORMAT or figure.percentage != value * 100
            ):
                cell.comment = Comment(
                    f"Upstream percentage: {figure.percentage}%", "Financial Report Extractor"
                )
            put(sheet, row, column * 2 + 1, status)
        shade = PALE if row % 2 else WHITE
        for cell in sheet[row][: len(headers)]:
            cell.font = Font(name=FONT, size=11, color=INK, bold=cell.column == 1)
            cell.fill = PatternFill("solid", fgColor=shade)
            cell.alignment = Alignment(
                vertical="center",
                horizontal="right" if cell.column % 2 == 0 else "left",
                wrap_text=True,
                indent=1 if cell.column in (3, 5) else 0,
            )
        sheet.row_dimensions[row].height = 34
    note(
        sheet, 16, 5, "See Data Quality & Sources for calculation explanations and source evidence."
    )
    if view.chart.has_data:
        add_revenue_chart(sheet, view)
    if view.chart.note:
        chart_note = put(sheet, 17 if view.chart.has_data else 6, 7, view.chart.note)
        chart_note.font = Font(name=FONT, size=10, color=GREY)
        chart_note.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.merge_cells(
            start_row=chart_note.row, start_column=7, end_row=chart_note.row + 1, end_column=13
        )


def text_chunks(value: str, width: int) -> list[str]:
    """Keep long context in readable continuation rows without dropping characters."""
    chunks = [""]
    lines = 0
    budget = max(8, width - 7)
    for line in value.splitlines(keepends=True):
        pieces = [line[start : start + budget] for start in range(0, len(line), budget)]
        for piece in pieces:
            if lines == 15:
                chunks.append("")
                lines = 0
            chunks[-1] += piece
            lines += 1
    return chunks


def detail(sheet: Worksheet, row: int, values: tuple[object, ...]) -> int:
    columns = [
        text_chunks(value, width) if isinstance(value, str) else [value]
        for value, width in zip(values, QUALITY_WIDTHS, strict=True)
    ]
    for continuation, parts in enumerate(zip_longest(*columns)):
        line_count = 1
        for column, (value, width) in enumerate(zip(parts, QUALITY_WIDTHS, strict=True), 1):
            if continuation and column == 1 and value is None:
                value = "Continued"
            cell = put(sheet, row, column, value)
            cell.font = Font(name=FONT, size=10, color=INK)
            cell.fill = PatternFill("solid", fgColor=PALE if row % 2 else WHITE)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if isinstance(value, str):
                line_count = max(
                    line_count,
                    sum(max(1, ceil(len(line) / max(8, width - 3))) for line in value.split("\n")),
                )
        sheet.row_dimensions[row].height = 8 + 13 * line_count
        row += 1
    return row


def data_quality(sheet: Worksheet, view: ReportView) -> None:
    setup(sheet, QUALITY_WIDTHS, "C7")
    banner(sheet, 1, 7, QUALITY_SHEET, size=17)
    note(sheet, 2, 7, view.company)
    note(sheet, 3, 7, REVIEW_NOTE)
    if view.report.demonstration:
        note(sheet, 4, 7, "Fictional demonstration data")
    banner(sheet, 5, 7, "Financial values and source evidence")
    band(
        sheet,
        6,
        [
            "Metric",
            "Year",
            "Status",
            "PDF page",
            "Original source excerpt",
            "Reporting and table context",
            "Source row and column mapping",
        ],
        dark=False,
    )
    row = 7
    for (metric, year), figure in view.figures.items():
        if metric not in MONEY_LABELS:
            continue
        value = view.values.get((metric, year))
        context = "No value entry supplied."
        if value is not None:
            context = f"{value.scope.title()} · {PERIOD_LABELS[value.period]}"
            if value.original_amount is not None:
                context += f"\nOriginal amount: {value.original_amount} × {value.unit_multiplier}"
        evidence_items = value.evidence if value and value.evidence else [None]
        for evidence in evidence_items:
            details = context
            mapping = ""
            if evidence:
                details += (
                    f"\n{evidence.source_context}\n{evidence.statement_heading or ''}"
                    f"\n{evidence.table_context}\nEvidence scope: {evidence.scope}"
                    f" · {PERIOD_LABELS[evidence.period]}"
                    f"\nEvidence currency: {evidence.currency or 'Unknown'}"
                    f" · Units: {evidence.original_units or 'Unknown'}"
                    f" · Multiplier: {evidence.unit_multiplier or 'Unknown'}"
                )
                mapping = (
                    f"Column: {evidence.column if evidence.column is not None else 'Unknown'}"
                    f"\nHeader: {json.dumps(evidence.header, ensure_ascii=False)}"
                    f"\nRow: {json.dumps(evidence.row, ensure_ascii=False)}"
                )
                if evidence.reporting_year is not None:
                    mapping += f"\nEvidence year: {evidence.reporting_year}"
            row = detail(
                sheet,
                row,
                (
                    MONEY_LABELS[metric],
                    year,
                    figure.status,
                    evidence.source_page if evidence else None,
                    evidence.source_excerpt if evidence else None,
                    details,
                    mapping,
                ),
            )
    row += 1
    banner(sheet, row, 7, f"Upstream validation warnings ({len(view.report.warnings)})")
    band(sheet, row + 1, ["Metric", "Year", "Code", "PDF pages", "Message"], dark=False)
    row += 2
    for warning in view.report.warnings:
        row = detail(
            sheet,
            row,
            (
                MONEY_LABELS.get(warning.metric, "Report"),
                warning.reporting_year,
                warning.code,
                ", ".join(map(str, warning.source_pages)),
                warning.message,
                None,
                None,
            ),
        )
    if not view.report.warnings:
        note(sheet, row, 7, "No upstream validation warnings.")
        row += 1
    row += 1
    banner(sheet, row, 7, f"Unavailable calculations ({len(view.unavailable)})")
    band(sheet, row + 1, ["Calculation", "Year", "Status", "", "Explanation"], dark=False)
    row += 2
    for label, year, reason in view.unavailable:
        row = detail(sheet, row, (label, year, "Unavailable", None, reason, None, None))
    if not view.unavailable:
        note(sheet, row, 7, "All displayed calculations supplied.")


def write_workbook(view: ReportView, path: Path) -> None:
    book = Workbook()
    book.properties.title = "Automated Deal Reporting"
    overview_sheet = book.active
    overview_sheet.title = "Financial Overview"
    financial_overview(overview_sheet, view)
    data_quality(book.create_sheet(QUALITY_SHEET), view)
    book.save(path)
