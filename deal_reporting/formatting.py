"""Shared display formats for monetary values and upstream percentages."""

from decimal import ROUND_CEILING, ROUND_HALF_UP, Decimal

MILLION = Decimal(1_000_000)
THOUSAND = Decimal(1_000)
NAVY = "142B49"
INK = "24364A"
GREY = "536276"
LINE = "D8E0E9"
PALE = "EFF3F7"
WHITE = "FFFFFF"
BLUE = "35648E"
FONT = "Arial"
PERCENT_FORMAT = "0.00%"
SCIENTIFIC_FORMAT = "0.00000E+00"


def scientific(value: Decimal) -> str:
    rounded = value.quantize(Decimal(1).scaleb(value.adjusted() - 5), rounding=ROUND_HALF_UP)
    mantissa, exponent = f"{rounded:.5E}".split("E")
    return f"{mantissa}E{int(exponent):+03d}"


def scientific_amount(amount: Decimal) -> bool:
    magnitude = amount.copy_abs()
    return magnitude >= Decimal("1e10") or (
        0 < magnitude < Decimal("0.001") and amount != amount.quantize(Decimal("0.000001"))
    )


def format_amount(amount: Decimal, currency: str) -> str:
    magnitude = amount.copy_abs()
    if scientific_amount(amount):
        return f"{currency} {scientific(amount)}"
    if magnitude >= MILLION:
        number = (amount / MILLION).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
        return f"{currency} {number:,.1f}m"
    if magnitude >= THOUSAND:
        number = (amount / THOUSAND).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
        return f"{currency} {number:,.1f}k"
    return f"{currency} {amount:,.6f}".rstrip("0").rstrip(".")


def rounded_percentage(percentage: Decimal) -> Decimal:
    result = percentage.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return result if result else Decimal("0.00")


def format_percentage(percentage: Decimal) -> str:
    if scientific_percentage(percentage):
        return f"{scientific(percentage)}%"
    return f"{rounded_percentage(percentage):,.2f}%"


def scientific_percentage(percentage: Decimal) -> bool:
    magnitude = percentage.copy_abs()
    return magnitude >= Decimal("1e6") or 0 < magnitude < Decimal("0.005")


def percentage_cell(percentage: Decimal) -> tuple[Decimal, str]:
    if scientific_percentage(percentage):
        return percentage / 100, SCIENTIFIC_FORMAT + "%"
    return rounded_percentage(percentage) / 100, PERCENT_FORMAT


def money_cell_format(amount: Decimal, currency: str | None) -> str:
    prefix = f'"{currency} "' if currency else ""
    if scientific_amount(amount):
        return prefix + SCIENTIFIC_FORMAT
    fraction = format(amount.normalize() if amount else Decimal(0), "f").partition(".")[2]
    number = "#,##0" + ("." + "0" * len(fraction) if fraction else "")
    return f"{prefix}{number}"


def chart_formats(points: tuple[Decimal | None, ...]) -> tuple[str, str]:
    if any(point and (point >= MILLION or point < Decimal("0.0001")) for point in points):
        return SCIENTIFIC_FORMAT, "0.00E+00"
    return "#,##0.0#####", "#,##0.########"


def chart_axis(points: tuple[Decimal | None, ...]) -> tuple[Decimal, Decimal]:
    """Choose a zero-based upper bound and legible tick increments."""
    largest = max(point for point in points if point is not None)
    if not largest:
        return Decimal(1), Decimal("0.25")
    target = largest / 4
    scale = Decimal(10) ** target.adjusted()
    step = next(
        interval * scale
        for interval in map(Decimal, ("1", "1.5", "2", "2.5", "5", "10"))
        if interval * scale >= target
    )
    ticks = (largest * Decimal("1.15") / step).to_integral_value(rounding=ROUND_CEILING)
    return step * ticks, step


def shorten(text: str, limit: int) -> str:
    flattened = " ".join(text.split())
    return flattened if len(flattened) <= limit else flattened[: limit - 1].rstrip() + "…"
