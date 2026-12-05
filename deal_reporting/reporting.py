"""Shared display rows, chart eligibility and output publication."""

import os
from collections import Counter
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory

from .formatting import MILLION, THOUSAND, format_amount, format_percentage
from .models import FinancialValue, Report

MONEY_LABELS = {
    "revenue": "Revenue",
    "ebitda": "EBITDA",
    "ebit": "EBIT",
    "net_income": "Net income",
}
CALCULATION_LABELS = {
    "ebitda_margin": "EBITDA margin",
    "ebit_margin": "EBIT margin",
    "net_profit_margin": "Net profit margin",
    "revenue_growth": "Revenue growth",
}
PERIOD_LABELS = {
    "calendar_year": "Full calendar year",
    "incompatible": "Incompatible period",
    "unknown": "Unverified period",
}
QUALITY_SHEET = "Data Quality & Sources"
REVIEW_NOTE = (
    "Review source disclosures and upstream validation before relying on figures in deal analysis. "
    "This report relies on the supplied JSON and its validation results."
)


@dataclass(frozen=True)
class Figure:
    display: str
    amount: Decimal | None = None
    percentage: Decimal | None = None
    status: str | None = None
    currency: str | None = None
    reason: str | None = None


@dataclass(frozen=True)
class RevenueChart:
    points: tuple[Decimal | None, ...]
    units: str
    note: str

    @property
    def has_data(self) -> bool:
        return any(point is not None for point in self.points)


class ReportView:
    """Interpret validated source entries once for use by both renderers."""

    def __init__(self, report: Report) -> None:
        self.report = report
        self.years = report.reporting_years
        self.latest_year = self.years[-1]
        self.company = report.company_name or "Company name unavailable"
        self.currency = report.currency or "Mixed or unverified"
        self.scope = report.scope.title()
        self.status_counts = Counter(value.status for value in report.financial_values)
        self.values = {
            (value.metric, value.reporting_year): value for value in report.financial_values
        }
        calculations = {(item.metric, item.reporting_year): item for item in report.calculations}
        self.figures: dict[tuple[str, int], Figure] = {}
        for year in self.years:
            for metric in MONEY_LABELS:
                self.figures[metric, year] = self.monetary_figure(self.values.get((metric, year)))
            for metric in CALCULATION_LABELS:
                item = calculations.get((metric, year))
                if item is None:
                    figure = Figure("Unavailable", reason="No calculation supplied for this year.")
                elif item.percentage is None:
                    figure = Figure("Unavailable", reason=item.explanation)
                else:
                    figure = Figure(format_percentage(item.percentage), percentage=item.percentage)
                self.figures[metric, year] = figure
        self.chart = self.revenue_chart()

    @staticmethod
    def monetary_figure(value: FinancialValue | None) -> Figure:
        if value is None:
            return Figure("Unavailable", status="No entry")
        if value.amount is None:
            return Figure(value.status.title(), status=value.status)
        display = format_amount(value.amount, value.currency)
        if value.period != "calendar_year":
            display += "*"
        return Figure(display, amount=value.amount, status=value.status, currency=value.currency)

    @property
    def unavailable(self) -> list[tuple[str, int, str]]:
        return [
            (CALCULATION_LABELS[metric], year, figure.reason)
            for (metric, year), figure in self.figures.items()
            if figure.reason is not None
        ]

    @property
    def source_pages(self) -> list[int]:
        return sorted(
            {evidence.source_page for value in self.values.values() for evidence in value.evidence}
            | {page for warning in self.report.warnings for page in warning.source_pages}
        )

    @property
    def period_note(self) -> str:
        limitations = sorted(
            {
                PERIOD_LABELS[value.period]
                for value in self.values.values()
                if value.amount is not None and value.period != "calendar_year"
            }
        )
        if limitations:
            return "* Amounts with limited comparability: " + ", ".join(limitations).lower() + "."
        return "Calendar-year comparability is required for charts and percentages."

    def revenue_chart(self) -> RevenueChart:
        revenues = [self.values.get(("revenue", year)) for year in self.years]
        eligible = [
            value
            if value and value.amount is not None and value.period == "calendar_year"
            else None
            for value in revenues
        ]
        currencies = {value.currency for value in eligible if value is not None}
        reasons = []
        if any(
            value and value.amount is not None and value.period != "calendar_year"
            for value in revenues
        ):
            reasons.append("unverified or incompatible periods")
        if any(value and value.amount is not None and value.amount < 0 for value in revenues):
            reasons.append("negative revenue")
        if self.report.scope == "unknown":
            reasons.append("unverified statement scope")
        if len(currencies) > 1:
            reasons.append("different revenue currencies")
        if any(value is None or value.amount is None for value in revenues):
            reasons.append("unresolved or absent revenue")
        allowed = len(currencies) == 1 and self.report.scope != "unknown"
        amounts = [
            value.amount if allowed and value is not None and value.amount >= 0 else None
            for value in eligible
        ]
        available = [amount for amount in amounts if amount is not None]
        if not available:
            explanation = ", ".join(reasons) or "eligible revenue unavailable"
            return RevenueChart(
                tuple(amounts), "", f"No revenue chart. {explanation.capitalize()}."
            )
        positive = [amount for amount in available if amount > 0]
        smallest = min(positive, default=Decimal(0))
        scale, unit = Decimal(1), "full currency units"
        if smallest >= MILLION:
            scale, unit = MILLION, "millions"
        elif smallest >= THOUSAND:
            scale, unit = THOUSAND, "thousands"
        note = f"Chart omissions: {', '.join(reasons)}." if reasons else ""
        points = tuple(amount / scale if amount is not None else None for amount in amounts)
        return RevenueChart(points, f"{next(iter(currencies))} {unit}", note)


def publish_reports(report: Report, output_dir: Path) -> tuple[Path, Path]:
    """Stage both files beside the destination, then rename the completed directory."""
    from .presentation import write_presentation
    from .workbook import write_workbook

    if os.path.lexists(output_dir):
        raise FileExistsError(f"Output path already exists: {output_dir}")
    for path in (*reversed(output_dir.parents), output_dir):
        if path.name == ".." and not path.parent.is_dir():
            raise NotADirectoryError(f"Cannot traverse '..' through output path: {path.parent}")
        if path != output_dir and os.path.lexists(path) and not path.is_dir():
            raise NotADirectoryError(f"Output parent must be a directory: {path}")
    output_dir.parent.mkdir(parents=True, exist_ok=True)
    view = ReportView(report)
    with TemporaryDirectory(prefix=".deal-report-", dir=output_dir.parent) as temp:
        staging = Path(temp) / "reports"
        staging.mkdir()
        write_presentation(view, staging / "deal-report.pptx")
        write_workbook(view, staging / "deal-report.xlsx")
        if os.path.lexists(output_dir):
            raise FileExistsError(f"Output path already exists: {output_dir}")
        staging.rename(output_dir)
    return output_dir / "deal-report.pptx", output_dir / "deal-report.xlsx"
