"""The subset of the extractor's JSON contract needed by both reports."""

import json
import re
from decimal import ROUND_HALF_EVEN, Context, Decimal, DecimalException, localcontext
from pathlib import Path
from stat import S_ISREG
from typing import Annotated, Literal

from pydantic import AfterValidator, BaseModel, BeforeValidator, Field, model_validator

MonetaryMetric = Literal["revenue", "ebitda", "ebit", "net_income"]
CalculationMetric = Literal["ebitda_margin", "ebit_margin", "net_profit_margin", "revenue_growth"]
Currency = Literal["EUR", "USD"]
Scope = Literal["consolidated", "standalone", "unknown"]
Period = Literal["calendar_year", "incompatible", "unknown"]
Status = Literal["EXTRACTED", "MISSING", "AMBIGUOUS"]
Year = Annotated[int, Field(strict=True, ge=1900, le=2099)]
Page = Annotated[int, Field(strict=True, ge=1)]
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
MARGIN_OPERANDS: dict[CalculationMetric, MonetaryMetric] = {
    "ebitda_margin": "ebitda",
    "ebit_margin": "ebit",
    "net_profit_margin": "net_income",
}
# The extractor uses 60 significant digits with the standard half-even rounding.
CALCULATION_CONTEXT = Context(prec=60, rounding=ROUND_HALF_EVEN)
WARNING_STATUSES = {
    "CONFLICT": "AMBIGUOUS",
    "YEAR_COLUMN": "AMBIGUOUS",
    "CURRENCY_OR_UNIT": "AMBIGUOUS",
    "NUMERIC_FORMAT": "AMBIGUOUS",
    "NUMERIC_RANGE": "AMBIGUOUS",
    "MISSING": "MISSING",
}


def office_text(value: str) -> str:
    if INVALID_XML.search(value):
        raise ValueError("Text contains a character that Office XML cannot represent.")
    return value


def decimal_input(value: object) -> object:
    if isinstance(value, bool) or not isinstance(value, (str, Decimal, int)):
        raise ValueError("Use a decimal number or a decimal string.")
    return value


def integer_multiplier(value: object) -> object:
    if type(value) is not int:
        raise ValueError("Unit multiplier must be an integer.")
    return value


def monetary_range(value: Decimal) -> Decimal:
    digits = value.as_tuple().digits
    significant = len("".join(map(str, digits)).rstrip("0"))
    if significant > 15 or (
        value != 0 and not Decimal("0.000001") <= value.copy_abs() <= Decimal("1e15")
    ):
        raise ValueError(
            "Use at most 15 significant digits and zero or a magnitude of 1e-6 to 1e15."
        )
    return value


def percentage_range(value: Decimal) -> Decimal:
    if value != 0 and not Decimal("1e-25") <= value.copy_abs() <= Decimal("1e24"):
        raise ValueError("Percentage is outside the supported numeric range.")
    return value


Text = Annotated[str, AfterValidator(office_text)]
Multiplier = Annotated[Literal[1, 1000, 1000000], BeforeValidator(integer_multiplier)]
Number = Annotated[Decimal, BeforeValidator(decimal_input), Field(allow_inf_nan=False)]
Amount = Annotated[Number, AfterValidator(monetary_range)]
Percentage = Annotated[Number, AfterValidator(percentage_range)]


class Evidence(BaseModel):
    source_page: Page
    source_excerpt: Text
    source_context: Text
    row: tuple[Text, ...] = ()
    header: tuple[Text, ...] = ()
    statement_heading: Text | None = None
    table_context: Text = ""
    scope: Scope
    period: Period = "unknown"
    currency: Currency | None = None
    original_units: Text | None = None
    unit_multiplier: Multiplier | None = None
    column: int | None = Field(default=None, ge=1)
    reporting_year: Year | None = None


class FinancialValue(BaseModel):
    metric: MonetaryMetric
    reporting_year: Year
    status: Status
    scope: Scope
    period: Period = "unknown"
    amount: Amount | None = None
    currency: Currency | None = None
    original_amount: Number | None = None
    unit_multiplier: Multiplier | None = None
    evidence: list[Evidence] = Field(default_factory=list)

    @model_validator(mode="after")
    def check_status(self) -> "FinancialValue":
        subject = f"{self.metric} for {self.reporting_year}"
        if self.status == "EXTRACTED":
            if (
                self.amount is None
                or self.currency is None
                or self.original_amount is None
                or self.unit_multiplier is None
            ):
                raise ValueError("EXTRACTED requires amount, currency, original amount and units.")
            if not self.evidence:
                raise ValueError("EXTRACTED requires source evidence.")
            # Dividing the bounded amount by a power of ten is exact and avoids
            # multiplying a potentially out-of-range original amount.
            with localcontext(CALCULATION_CONTEXT):
                if self.original_amount != self.amount / self.unit_multiplier:
                    raise ValueError(f"{subject}: amount must equal original amount × multiplier.")
            if not any(
                source.unit_multiplier in (None, self.unit_multiplier) for source in self.evidence
            ):
                raise ValueError(f"{subject}: unit multiplier disagrees with all source evidence.")
        elif self.amount is not None or self.original_amount is not None:
            raise ValueError("MISSING and AMBIGUOUS values require null amounts.")
        if self.scope == "unknown" and self.evidence and self.status != "AMBIGUOUS":
            raise ValueError(f"{subject}: evidence with unknown scope requires AMBIGUOUS status.")

        supplied_periods = [
            source.period for source in self.evidence if "period" in source.model_fields_set
        ]
        incompatible = "incompatible" in supplied_periods
        all_periods_supplied = bool(self.evidence) and len(supplied_periods) == len(self.evidence)
        if incompatible and "period" not in self.model_fields_set:
            self.period = "incompatible"
        elif (
            (incompatible or all_periods_supplied)
            and incompatible != (self.period == "incompatible")
            or self.period == "calendar_year"
            and "unknown" in supplied_periods
        ):
            raise ValueError(f"{subject}: reporting period disagrees with source evidence.")
        for source in self.evidence:
            if source.scope != self.scope:
                raise ValueError(f"{subject}: scope disagrees with source evidence.")
            if self.status == "EXTRACTED":
                if "currency" in source.model_fields_set and source.currency != self.currency:
                    raise ValueError(f"{subject}: currency disagrees with source evidence.")
                if "unit_multiplier" in source.model_fields_set and source.unit_multiplier is None:
                    raise ValueError(f"{subject}: source evidence has no verified unit multiplier.")
                year = str(self.reporting_year)
                if source.reporting_year not in (None, self.reporting_year) or (
                    source.column is not None
                    and source.header
                    and (
                        source.column >= len(source.header)
                        or source.header[source.column] != year
                        or source.header.count(year) != 1
                    )
                ):
                    raise ValueError(f"{subject}: reporting year disagrees with source evidence.")
        return self


class Calculation(BaseModel):
    metric: CalculationMetric
    reporting_year: Year
    percentage: Percentage | None = None
    explanation: Text | None = None

    @model_validator(mode="after")
    def check_explanation(self) -> "Calculation":
        if self.percentage is None and not (self.explanation or "").strip():
            raise ValueError("An unavailable calculation requires an explanation.")
        if self.percentage is not None and (self.explanation or "").strip():
            raise ValueError("A supplied percentage conflicts with an unavailable explanation.")
        return self


class Warning(BaseModel):
    code: Text
    message: Text
    metric: MonetaryMetric | None = None
    reporting_year: Year | None = None
    source_pages: list[Page] = Field(default_factory=list)


class Report(BaseModel):
    company_name: Text | None
    reporting_years: tuple[Year, ...] = Field(min_length=1, max_length=2)
    currency: Currency | None
    scope: Scope
    financial_values: list[FinancialValue]
    warnings: list[Warning]
    calculations: list[Calculation] = Field(default_factory=list)
    demonstration: bool = False

    def check_percentage(
        self, item: Calculation, values: dict[tuple[MonetaryMetric, int], FinancialValue]
    ) -> None:
        year = item.reporting_year
        subject = f"{item.metric} for {year}"
        growth = item.metric == "revenue_growth"
        revenue = values.get(("revenue", year))
        other = values.get(
            ("revenue", year - 1) if growth else (MARGIN_OPERANDS[item.metric], year)
        )
        if (
            self.scope == "unknown"
            or revenue is None
            or other is None
            or revenue.amount is None
            or other.amount is None
            or revenue.period != "calendar_year"
            or other.period != "calendar_year"
            or revenue.currency != other.currency
        ):
            raise ValueError(
                f"{subject}: supplied percentage requires comparable full-year, "
                "currency and scope inputs. Supply null with an explanation."
            )
        denominator = other.amount if growth else revenue.amount
        if denominator <= 0:
            raise ValueError(
                f"{subject}: supplied percentage requires positive denominator revenue. "
                "Supply null with an explanation."
            )
        with localcontext(CALCULATION_CONTEXT):
            numerator = revenue.amount - other.amount if growth else other.amount
            expected = numerator * 100 / denominator
        if item.percentage != expected:
            raise ValueError(
                f"{subject}: supplied percentage disagrees with the financial amounts. "
                "Regenerate the calculation in Financial Report Extractor."
            )

    @model_validator(mode="after")
    def check_report(self) -> "Report":
        years = set(self.reporting_years)
        if len(years) != len(self.reporting_years):
            raise ValueError("reporting_years contains a duplicate year.")
        self.reporting_years = tuple(sorted(years))
        if self.company_name is not None and not self.company_name.strip():
            self.company_name = None
        for entries in (self.financial_values, self.calculations):
            seen = set()
            for entry in entries:
                key = (entry.metric, entry.reporting_year)
                if entry.reporting_year not in years:
                    raise ValueError(f"{key[0]} for {key[1]} is outside reporting_years.")
                if key in seen:
                    raise ValueError(f"Duplicate entry for {key[0]} in {key[1]}.")
                seen.add(key)
        for value in self.financial_values:
            if value.scope != self.scope:
                raise ValueError(
                    f"{value.metric} for {value.reporting_year} has a different scope."
                )
            if self.currency and value.amount is not None and value.currency != self.currency:
                raise ValueError(
                    f"{value.metric} for {value.reporting_year} has a different currency."
                )
        values = {(value.metric, value.reporting_year): value for value in self.financial_values}
        for warning in self.warnings:
            status = WARNING_STATUSES.get(warning.code)
            if status is None or warning.metric is None or warning.reporting_year is None:
                continue
            value = values.get((warning.metric, warning.reporting_year))
            if value is not None and value.status != status:
                raise ValueError(
                    f"{value.metric} for {value.reporting_year}: {warning.code} warning "
                    f"requires {status} status, got {value.status}."
                )
        for item in self.calculations:
            if item.percentage is not None:
                self.check_percentage(item, values)
        return self


def reject_constant(token: str) -> None:
    raise ValueError(f"{token} is not a finite JSON number.")


def unique_members(pairs: list[tuple[str, object]]) -> dict[str, object]:
    members: dict[str, object] = {}
    for key, value in pairs:
        if key in members:
            raise ValueError(f"Duplicate JSON object key {key!r}.")
        members[key] = value
    return members


def load_report(path: Path) -> Report:
    """Parse JSON decimal literals exactly before adapting the upstream fields."""
    if not S_ISREG(path.stat().st_mode):
        raise ValueError("Input must be a readable regular file.")
    with path.open(encoding="utf-8-sig") as file:
        try:
            data = json.load(
                file,
                parse_float=Decimal,
                parse_constant=reject_constant,
                object_pairs_hook=unique_members,
            )
        except DecimalException as error:
            raise ValueError("JSON number is outside the supported Decimal range.") from error
        except RecursionError as error:
            raise ValueError("JSON nesting is too deep.") from error
    return Report.model_validate(data)
