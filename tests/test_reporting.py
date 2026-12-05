import json
import os
import subprocess
import sys
import xml.etree.ElementTree as ET
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

import pytest
from openpyxl import load_workbook
from pptx import Presentation
from pydantic import ValidationError

from deal_reporting import workbook
from deal_reporting.__main__ import main
from deal_reporting.formatting import format_amount, format_percentage
from deal_reporting.models import Report, load_report
from deal_reporting.reporting import CALCULATION_LABELS, MONEY_LABELS, ReportView, publish_reports

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"
EXPECTED = json.loads(Path(__file__).with_name("expected-results.json").read_text())
NS = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}


@pytest.fixture
def standard():
    return json.loads((EXAMPLES / "standard-report.json").read_text())


def metric(data, name, year):
    return next(
        entry
        for entry in data["financial_values"]
        if (entry["metric"], entry["reporting_year"]) == (name, year)
    )


def cli_args(source, output):
    return ["--input", str(source), "--output-dir", str(output)]


def set_amount(entry, amount):
    entry["amount"] = amount
    entry["original_amount"] = str(Decimal(amount) / entry["unit_multiplier"])


def mark_unavailable(data, metric_names, year):
    for calculation in data["calculations"]:
        if calculation["metric"] in metric_names and calculation["reporting_year"] == year:
            calculation.update(percentage=None, explanation="Unavailable upstream.")


def slide_text(slide):
    return "\n".join(shape.text for shape in slide.shapes if shape.has_text_frame)


def table_for(deck):
    return next(shape.table for shape in deck.slides[1].shapes if shape.has_table)


def chart_xml(path):
    with ZipFile(path) as archive:
        name = next(name for name in archive.namelist() if name.endswith("/charts/chart1.xml"))
        return ET.fromstring(archive.read(name))


def chart_values(tree):
    return {
        point.get("idx"): float(point.findtext("c:v", namespaces=NS))
        for point in tree.findall(".//c:val//c:numCache/c:pt", NS)
    }


def workbook_values(sheet):
    return [cell.value for row in sheet for cell in row if cell.value is not None]


@pytest.mark.parametrize("name", EXPECTED)
def test_cli_examples(tmp_path, name):
    source = EXAMPLES / f"{name}.json"
    expected = EXPECTED[name]
    output = tmp_path / "report"
    result = subprocess.run(
        [sys.executable, "-m", "deal_reporting", *cli_args(source, output)],
        cwd=ROOT,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stderr
    assert expected["company"] in result.stdout
    assert "2024, 2025" in result.stdout
    assert f"Currency: {expected['currency']}" in result.stdout
    assert f"Validation warnings: {len(expected['warnings'])}" in result.stdout
    slides, sheets = output / "deal-report.pptx", output / "deal-report.xlsx"
    assert str(slides) in result.stdout and str(sheets) in result.stdout

    report = load_report(source)
    assert report.reporting_years == (2024, 2025)
    assert all(
        isinstance(value.amount, Decimal)
        for value in report.financial_values
        if value.status == "EXTRACTED"
    )
    deck = Presentation(slides)
    assert len(deck.slides) == 3
    assert deck.slide_width / deck.slide_height == pytest.approx(16 / 9)
    for index, title in enumerate(
        ["Company Overview", "Financial Performance", "Data Quality & Review Notes"],
        1,
    ):
        text = slide_text(deck.slides[index - 1])
        assert title in text and f"{index} / 3" in text
        assert "Fictional demonstration data" in text
    assert expected["company"] in slide_text(deck.slides[0])
    table = table_for(deck)
    assert [cell.text for cell in table.rows[0].cells] == ["Metric", "2024", "2025"]
    chart = next(shape.chart for shape in deck.slides[1].shapes if shape.has_chart)
    assert chart.value_axis.minimum_scale == 0
    assert "millions" in slide_text(deck.slides[1])
    quality_text = slide_text(deck.slides[2])
    for status, count in zip(("Extracted", "Missing", "Ambiguous"), expected["status_counts"]):
        assert f"{count}  {status}" in quality_text

    book = load_workbook(sheets)
    assert book.sheetnames == ["Financial Overview", "Data Quality & Sources"]
    overview, quality = book.worksheets
    assert overview["A2"].value == expected["company"]
    assert overview["B6"].value == "2024" and overview["D6"].value == "2025"
    assert len(overview._charts) == 1
    assert "Fictional demonstration data" in workbook_values(quality)
    for index, (key, label) in enumerate((MONEY_LABELS | CALCULATION_LABELS).items(), 1):
        assert table.cell(index, 0).text == label
        assert overview.cell(index + 6, 1).value == label
        for year_index, value in enumerate(expected[key]):
            cell = overview.cell(index + 6, 2 + year_index * 2)
            assert cell.value == value
            display = value
            if isinstance(value, int):
                display = f"{expected['currency']} {value / 1e6:,.1f}m"
                assert cell.data_type == "n" and "#,##0" in cell.number_format
                assert overview.cell(index + 6, 3 + year_index * 2).value == "EXTRACTED"
            elif isinstance(value, float):
                display = f"{value:.2%}"
                assert cell.data_type == "n" and "0.00%" in cell.number_format
            elif value in {"Missing", "Ambiguous"}:
                assert overview.cell(index + 6, 3 + year_index * 2).value == value.upper()
            assert table.cell(index, year_index + 1).text == display

    detail = workbook_values(quality)
    if not expected["warnings"]:
        assert "No upstream validation warnings." in quality_text
        assert "No upstream validation warnings." in detail
    for warning in report.warnings:
        assert warning.code in quality_text
        if warning.metric is not None:
            assert f"{warning.code} · {MONEY_LABELS[warning.metric]}" in quality_text
        assert warning.code in detail and warning.message in detail
        assert ", ".join(map(str, warning.source_pages)) in detail
    for value in report.financial_values:
        for evidence in value.evidence:
            assert any(
                row[:5]
                == (
                    MONEY_LABELS[value.metric],
                    value.reporting_year,
                    value.status,
                    evidence.source_page,
                    evidence.source_excerpt,
                )
                for row in quality.values
            )
    for item in report.calculations:
        if item.percentage is None:
            assert item.explanation in detail
            assert item.explanation in quality_text

    for path in (slides, sheets):
        tree = chart_xml(path)
        assert tree.find(".//c:dispBlanksAs", NS).get("val") == "gap"
        assert float(tree.find(".//c:valAx/c:scaling/c:min", NS).get("val")) == 0
        assert [node.text for node in tree.findall(".//c:cat//c:pt/c:v", NS)] == ["2024", "2025"]
        assert chart_values(tree) == expected["chart"]
    with ZipFile(slides) as archive:
        embedded = next(name for name in archive.namelist() if name.endswith(".xlsx"))
        source_data = load_workbook(BytesIO(archive.read(embedded))).active
        assert [source_data["B2"].value, source_data["B3"].value] == [
            expected["chart"].get("0"),
            expected["chart"].get("1"),
        ]


@pytest.mark.parametrize(
    ("payload", "message"),
    [
        ("{bad json", "Expecting property name"),
        ("{}", "company_name"),
        ('{"financial_values": [NaN]}', "finite JSON number"),
        ('{"unused":1e9999999999999999999999999}', "supported Decimal range"),
        ("[]", "valid dictionary"),
    ],
)
def test_bad_input(tmp_path, capsys, payload, message):
    source = tmp_path / "broken.json"
    source.write_text(payload)
    output = tmp_path / "out"
    assert main(cli_args(source, output)) == 2
    assert message in capsys.readouterr().err
    assert not output.exists()


@pytest.mark.parametrize("field", ["financial_values", "calculations"])
def test_duplicate_entry(standard, field):
    standard[field].append(standard[field][0])
    with pytest.raises(ValidationError, match="Duplicate entry"):
        Report.model_validate(standard)


@pytest.mark.parametrize("value", ["Infinity", "1e500", "0.0000001", "123456789012345.6", True])
def test_unsupported_numbers(standard, value):
    standard["financial_values"][0]["amount"] = value
    with pytest.raises(ValidationError, match="amount"):
        Report.model_validate(standard)


@pytest.mark.parametrize(
    ("patch", "message"),
    [
        ({"status": "MISSING"}, "require null amounts"),
        ({"status": "AMBIGUOUS"}, "require null amounts"),
        ({"amount": None}, "EXTRACTED requires amount"),
        ({"evidence": []}, "requires source evidence"),
        ({"scope": "standalone"}, "scope disagrees"),
        ({"currency": "USD"}, "currency disagrees"),
        ({"currency": None}, "EXTRACTED requires amount, currency"),
        ({"reporting_year": 2022}, "reporting year disagrees"),
        ({"amount": "53750000"}, "original amount × multiplier"),
        ({"unit_multiplier": True}, "must be an integer"),
        ({"unit_multiplier": 1000.0}, "must be an integer"),
    ],
)
def test_value_contradictions(standard, patch, message):
    standard["financial_values"][0].update(patch)
    with pytest.raises(ValidationError, match=message):
        Report.model_validate(standard)


@pytest.mark.parametrize(
    ("amount", "currency", "result"),
    [
        ("48150000", "EUR", "EUR 48.2m"),
        ("-1500000", "USD", "USD -1.5m"),
        ("1850", "EUR", "EUR 1.9k"),
        ("0.000001", "USD", "USD 0.000001"),
        ("100", "EUR", "EUR 100"),
        ("0", "EUR", "EUR 0"),
    ],
)
def test_money_format(amount, currency, result):
    assert format_amount(Decimal(amount), currency) == result


def test_percentage_rounds_half_up_once():
    assert format_percentage(Decimal("16.804999999999999999999999999999")) == "16.80%"
    assert format_percentage(Decimal("-1.235")) == "-1.24%"
    assert format_percentage(Decimal("-0.001")) == "-1.00000E-03%"


def test_modified_amount_flows_to_both_documents(tmp_path, standard):
    target = metric(standard, "revenue", 2025)
    set_amount(target, 53750000)
    for year in (2024, 2025):
        evidence = metric(standard, "revenue", year)["evidence"][0]
        evidence["row"][1] = "53,750"
        evidence["source_excerpt"] = " | ".join(evidence["row"])
    updated = {
        "ebitda_margin": "15.0697674418604651162790697674418604651162790697674418604651",
        "ebit_margin": "11.5348837209302325581395348837209302325581395348837209302326",
        "net_profit_margin": "7.62790697674418604651162790697674418604651162790697674418605",
        "revenue_growth": "26.4705882352941176470588235294117647058823529411764705882353",
    }
    for calculation in standard["calculations"]:
        if calculation["reporting_year"] == 2025:
            calculation["percentage"] = updated[calculation["metric"]]
    source = tmp_path / "updated.json"
    source.write_text(json.dumps(standard))
    output = tmp_path / "out"
    assert main(cli_args(source, output)) == 0
    deck_path, book_path = output / "deal-report.pptx", output / "deal-report.xlsx"
    deck = Presentation(deck_path)
    assert "EUR 53.8m" in slide_text(deck.slides[0])
    assert table_for(deck).cell(1, 2).text == "EUR 53.8m"
    sheet = load_workbook(book_path).worksheets[0]
    assert sheet["D7"].value == 53750000
    assert sheet["D11"].value == 0.1507
    assert sheet["D14"].value == 0.2647
    assert table_for(deck).cell(8, 2).text == "26.47%"
    for path in (deck_path, book_path):
        assert chart_values(chart_xml(path)) == {"0": 42.5, "1": 53.75}


def test_incompatible_periods_and_negative_revenue(tmp_path, standard):
    prior = metric(standard, "revenue", 2024)
    prior["period"] = prior["evidence"][0]["period"] = "incompatible"
    latest = metric(standard, "revenue", 2025)
    set_amount(latest, "-300")
    mark_unavailable(standard, CALCULATION_LABELS, 2024)
    mark_unavailable(standard, CALCULATION_LABELS, 2025)
    paths = publish_reports(Report.model_validate(standard), tmp_path / "no-comparison")
    deck = Presentation(paths[0])
    assert not any(shape.has_chart for shape in deck.slides[1].shapes)
    assert "negative revenue" in slide_text(deck.slides[1])
    assert "incompatible periods" in slide_text(deck.slides[1])
    assert table_for(deck).cell(1, 2).text == "EUR -300"
    assert table_for(deck).cell(8, 2).text == "Unavailable"
    sheet = load_workbook(paths[1]).worksheets[0]
    assert not sheet._charts
    assert "No revenue chart" in sheet["G6"].value
    assert sheet["B7"].value == 42500000 and sheet["D7"].value == -300
    assert "Incompatible period" in sheet["C7"].value


def test_mixed_currency_report_has_separate_currency_labels(standard):
    standard["currency"] = None
    latest = metric(standard, "revenue", 2025)
    latest["currency"] = latest["evidence"][0]["currency"] = "USD"
    mark_unavailable(standard, CALCULATION_LABELS, 2025)
    view = ReportView(Report.model_validate(standard))
    assert view.figures["revenue", 2024].display.startswith("EUR ")
    assert view.figures["revenue", 2025].display.startswith("USD ")
    assert not view.chart.has_data
    assert "different revenue currencies" in view.chart.note.lower()
    assert view.figures["ebitda_margin", 2025].percentage is None


def test_zero_is_an_eligible_chart_value(standard):
    set_amount(metric(standard, "revenue", 2025), "0")
    mark_unavailable(standard, CALCULATION_LABELS, 2025)
    view = ReportView(Report.model_validate(standard))
    assert view.chart.points == (Decimal("42.5"), Decimal(0))
    assert view.chart.has_data


def test_native_chart_keeps_zero_distinct_from_missing(tmp_path, standard):
    set_amount(metric(standard, "revenue", 2024), "0")
    current = metric(standard, "revenue", 2025)
    current.update(
        status="MISSING", amount=None, original_amount=None, currency=None, unit_multiplier=None
    )
    standard["calculations"] = []
    ppt, xlsx = publish_reports(Report.model_validate(standard), tmp_path / "zero-and-gap")
    for path in (ppt, xlsx):
        assert chart_values(chart_xml(path)) == {"0": 0}
    sheet = load_workbook(xlsx).worksheets[0]
    assert sheet["B7"].value == 0 and sheet["B7"].data_type == "n"
    assert sheet["D7"].value == "Missing" and sheet["D7"].data_type == "s"
    assert sheet["Q2"].value == 0 and sheet["Q3"].value is None


def test_formula_and_long_source_text(tmp_path, standard):
    excerpt = "=SUM(2+2)"
    warning = '+HYPERLINK("https://example.invalid")'
    long_context = "first line\n" + "Long source details. " * 1700 + "final line"
    evidence = standard["financial_values"][0]["evidence"][0]
    evidence.update(source_excerpt=excerpt, source_context=long_context)
    standard["company_name"] = "=1+1"
    standard["warnings"] = [{"code": "#REF!", "message": warning}]
    _, path = publish_reports(Report.model_validate(standard), tmp_path / "text")
    book = load_workbook(path)
    assert book.worksheets[0]["A2"].data_type == "s"
    assert book.worksheets[0]["A2"].value == "=1+1"
    quality = book.worksheets[1]
    matches = {
        cell.value: cell.data_type
        for row in quality
        for cell in row
        if cell.value in {excerpt, warning, "#REF!"}
    }
    assert matches == {excerpt: "s", warning: "s", "#REF!": "s"}
    context_cells = [cell.value for cell in quality["F"] if isinstance(cell.value, str)]
    assert long_context in "".join(context_cells)


def test_existing_paths_are_preserved(tmp_path, capsys):
    source = EXAMPLES / "standard-report.json"
    output = tmp_path / "existing"
    output.mkdir()
    original = output / "deal-report.xlsx"
    original.write_text("original")
    assert main(cli_args(source, output)) == 3
    assert "already exists" in capsys.readouterr().err
    assert list(output.iterdir()) == [original]
    assert original.read_text() == "original"
    symlink = tmp_path / "broken-link"
    symlink.symlink_to(tmp_path / "absent")
    assert main(cli_args(source, symlink)) == 3
    assert symlink.is_symlink()


def test_failed_second_file_never_publishes_partial_pair(tmp_path, monkeypatch, capsys):
    def fail(_view, staging_file):
        assert len(Presentation(staging_file.with_suffix(".pptx")).slides) == 3
        staging_file.write_text("partial")
        raise OSError("simulated write error")

    monkeypatch.setattr(workbook, "write_workbook", fail)
    output = tmp_path / "absent"
    assert main(cli_args(EXAMPLES / "standard-report.json", output)) == 1
    assert "simulated write error" in capsys.readouterr().err
    assert list(tmp_path.iterdir()) == []


def test_one_year_legacy_source_preserves_unknown_period(tmp_path, standard):
    standard.pop("demonstration")
    standard["company_name"] = None
    standard["reporting_years"] = [2025]
    standard["financial_values"] = [metric(standard, "revenue", 2025)]
    standard["financial_values"][0].pop("period")
    standard["calculations"] = []
    paths = publish_reports(Report.model_validate(standard), tmp_path / "legacy")
    deck = Presentation(paths[0])
    table = table_for(deck)
    assert "Company name unavailable" in slide_text(deck.slides[0])
    assert [cell.text for cell in table.rows[0].cells] == ["Metric", "2025"]
    assert table.cell(1, 1).text == "EUR 48.2m*"
    assert table.cell(2, 1).text == "Unavailable"
    assert "unverified period" in slide_text(deck.slides[1])
    overview, quality = load_workbook(paths[1]).worksheets
    assert overview["B7"].value == 48200000
    assert overview["C8"].value == "No entry"
    assert "No value entry supplied." in workbook_values(quality)


def test_warning_summary_preserves_complete_evidence_in_excel(tmp_path, standard):
    standard["warnings"] = [
        {
            "code": f"REVIEW_{index}",
            "message": f"Review disclosure {index}.",
            "source_pages": [index],
        }
        for index in range(1, 7)
    ]
    deck_file, book_file = publish_reports(Report.model_validate(standard), tmp_path / "warnings")
    notes = slide_text(Presentation(deck_file).slides[2])
    assert "Upstream validation warnings (6)" in notes
    assert "Data Quality & Sources" in notes
    detail = workbook_values(load_workbook(book_file).worksheets[1])
    for warning in standard["warnings"]:
        assert warning["code"] in detail and warning["message"] in detail


@pytest.mark.parametrize(
    ("updates", "message"),
    [
        ({"percentage": "1e25"}, "supported numeric range"),
        ({"percentage": None}, "requires an explanation"),
        ({"explanation": "No comparable revenue"}, "conflicts"),
    ],
)
def test_malformed_calculations(standard, updates, message):
    standard["calculations"][0].update(updates)
    with pytest.raises(ValidationError, match=message):
        Report.model_validate(standard)


@pytest.mark.parametrize(
    ("payload", "key"),
    [
        ('{"financial_values":[{"status":"AMBIGUOUS","status":"EXTRACTED"}]}', "status"),
        ('{"financial_values":[{"amount":1,"amount":2}]}', "amount"),
        ('{"currency":"EUR","currency":"USD"}', "currency"),
        ('{"financial_values":[{"period":"incompatible","period":"calendar_year"}]}', "period"),
        ('{"warnings":[{"code":"CONFLICT"}],"warnings":[]}', "warnings"),
    ],
)
def test_duplicate_json_members(tmp_path, capsys, payload, key):
    source = tmp_path / "duplicate.json"
    source.write_text(payload)
    output = tmp_path / "out"
    assert main(cli_args(source, output)) == 2
    assert f"Duplicate JSON object key '{key}'" in capsys.readouterr().err
    assert not output.exists()


@pytest.mark.skipif(not hasattr(os, "mkfifo"), reason="POSIX FIFO")
def test_fifo_input_fails_without_waiting_for_a_writer(tmp_path):
    source = tmp_path / "pipe"
    os.mkfifo(source)
    output = tmp_path / "out"
    result = subprocess.run(
        [sys.executable, "-m", "deal_reporting", *cli_args(source, output)],
        cwd=ROOT,
        capture_output=True,
        text=True,
        timeout=5,
    )
    assert result.returncode == 2
    assert "readable regular file" in result.stderr
    assert "Traceback" not in result.stderr
    assert not output.exists()


@pytest.mark.parametrize(
    ("code", "required"),
    [
        ("YEAR_COLUMN", "AMBIGUOUS"),
        ("CURRENCY_OR_UNIT", "AMBIGUOUS"),
        ("NUMERIC_FORMAT", "AMBIGUOUS"),
        ("NUMERIC_RANGE", "AMBIGUOUS"),
        ("MISSING", "MISSING"),
    ],
)
def test_blocking_extractor_warnings_require_matching_status(standard, code, required):
    standard["warnings"] = [
        {"code": code, "metric": "revenue", "reporting_year": 2025, "message": "Test warning."}
    ]
    with pytest.raises(
        ValidationError, match=f"revenue for 2025: {code} warning requires {required}"
    ):
        Report.model_validate(standard)


def test_conflicting_revenue_cannot_be_published(tmp_path, capsys):
    data = json.loads((EXAMPLES / "ambiguous-report.json").read_text())
    target = metric(data, "revenue", 2025)
    target.update(
        status="EXTRACTED",
        amount="72400000",
        original_amount="72400",
        unit_multiplier=1000,
        currency="EUR",
    )
    source = tmp_path / "contradiction.json"
    source.write_text(json.dumps(data))
    output = tmp_path / "out"
    assert main(cli_args(source, output)) == 2
    assert "revenue for 2025: CONFLICT warning requires AMBIGUOUS" in capsys.readouterr().err
    assert not output.exists()


@pytest.mark.parametrize(
    ("changes", "message"),
    [
        ({"period": "incompatible"}, "reporting period disagrees"),
        ({"period": "unknown"}, "reporting period disagrees"),
        ({"currency": "USD"}, "currency disagrees"),
        ({"currency": None}, "currency disagrees"),
        ({"scope": "standalone"}, "scope disagrees"),
        ({"reporting_year": 2024}, "reporting year disagrees"),
        ({"column": 2}, "reporting year disagrees"),
        ({"unit_multiplier": 1}, "multiplier disagrees"),
        ({"unit_multiplier": None}, "no verified unit multiplier"),
    ],
)
def test_structured_evidence_cannot_contradict_extracted_value(standard, changes, message):
    metric(standard, "revenue", 2025)["evidence"][0].update(changes)
    with pytest.raises(ValidationError, match=f"revenue for 2025: .*{message}"):
        Report.model_validate(standard)


def test_extracted_values_with_unknown_scope_are_rejected(standard):
    standard["scope"] = "unknown"
    for entry in standard["financial_values"]:
        entry["scope"] = "unknown"
        for evidence in entry["evidence"]:
            evidence["scope"] = "unknown"
    with pytest.raises(ValidationError, match="unknown scope requires AMBIGUOUS"):
        Report.model_validate(standard)


def test_duplicate_disclosures_can_use_equivalent_scales(standard):
    revenue = metric(standard, "revenue", 2025)
    revenue["evidence"].append(
        dict(
            revenue["evidence"][0],
            unit_multiplier=1000000,
            original_units="EUR millions",
            header=["EUR millions", "2025", "2024"],
            row=["Revenue", "48.2", "42.5"],
            source_excerpt="Revenue | 48.2 | 42.5",
        )
    )
    for code in ("DUPLICATE", "NEW_EXTRACTOR_WARNING"):
        standard["warnings"].append(
            {"code": code, "metric": "revenue", "reporting_year": 2025, "message": "Review."}
        )
    report = Report.model_validate(standard)
    entry = next(
        v for v in report.financial_values if (v.metric, v.reporting_year) == ("revenue", 2025)
    )
    assert entry.amount == Decimal("48200000")
    assert [ev.unit_multiplier for ev in entry.evidence] == [1000, 1000000]
    assert [warn.code for warn in report.warnings] == ["DUPLICATE", "NEW_EXTRACTOR_WARNING"]


def test_rejected_year_mapping_is_retained_for_unresolved_evidence(standard):
    revenue = metric(standard, "revenue", 2025)
    revenue.update(
        status="AMBIGUOUS", amount=None, original_amount=None, currency=None, unit_multiplier=None
    )
    revenue["evidence"][0]["column"] = 2
    standard["warnings"] = [
        {"code": "YEAR_COLUMN", "metric": "revenue", "reporting_year": 2025, "message": "Review."}
    ]
    mark_unavailable(standard, CALCULATION_LABELS, 2025)
    view = ReportView(Report.model_validate(standard))
    assert view.values["revenue", 2025].evidence[0].column == 2
    assert view.chart.points == (Decimal("42.5"), None)


def test_missing_value_period_with_incompatible_evidence_stays_out_of_chart(standard):
    revenue = metric(standard, "revenue", 2025)
    revenue.pop("period")
    revenue["evidence"][0]["period"] = "incompatible"
    mark_unavailable(standard, CALCULATION_LABELS, 2025)
    view = ReportView(Report.model_validate(standard))
    assert view.values["revenue", 2025].period == "incompatible"
    assert view.chart.points == (Decimal("42.5"), None)
    assert view.figures["revenue", 2025].display == "EUR 48.2m*"


@pytest.mark.parametrize("name", CALCULATION_LABELS)
def test_stale_percentages_are_rejected_by_cli(tmp_path, standard, capsys, name):
    set_amount(metric(standard, "revenue", 2025), "53750000")
    standard["calculations"] = [
        c for c in standard["calculations"] if c["metric"] == name and c["reporting_year"] == 2025
    ]
    source = tmp_path / "stale.json"
    source.write_text(json.dumps(standard))
    output = tmp_path / "out"
    assert main(cli_args(source, output)) == 2
    assert f"{name} for 2025: supplied percentage disagrees" in capsys.readouterr().err
    assert not output.exists()


@pytest.mark.parametrize(
    ("amount", "year", "name"),
    [
        ("0", 2025, "ebitda_margin"),
        ("-1", 2025, "ebit_margin"),
        ("0", 2024, "revenue_growth"),
        ("-1", 2024, "revenue_growth"),
    ],
)
def test_supplied_percentage_requires_positive_denominator(standard, amount, year, name):
    set_amount(metric(standard, "revenue", year), amount)
    standard["calculations"] = [
        c for c in standard["calculations"] if c["metric"] == name and c["reporting_year"] == 2025
    ]
    with pytest.raises(ValidationError, match=f"{name} for 2025: .*positive denominator revenue"):
        Report.model_validate(standard)


def test_growth_can_be_supplied_against_positive_prior_revenue(standard):
    set_amount(metric(standard, "revenue", 2025), "-4250000")
    standard["calculations"] = [
        {"metric": "revenue_growth", "reporting_year": 2025, "percentage": "-110"}
    ]
    view = ReportView(Report.model_validate(standard))
    assert view.figures["revenue_growth", 2025].percentage == Decimal("-110")
    assert view.chart.points == (Decimal("42.5"), None)


def test_supplied_percentage_rejects_incompatible_period(standard):
    prior = metric(standard, "revenue", 2024)
    prior["period"] = prior["evidence"][0]["period"] = "incompatible"
    standard["calculations"] = [
        c for c in standard["calculations"] if c["metric"] == "revenue_growth"
    ]
    with pytest.raises(ValidationError, match="revenue_growth for 2025: .*comparable full-year"):
        Report.model_validate(standard)


def test_null_and_omitted_calculations_stay_unavailable_with_valid_operands(standard):
    standard["calculations"] = [
        {
            "metric": "ebitda_margin",
            "reporting_year": 2025,
            "percentage": None,
            "explanation": "Review pending.",
        }
    ]
    view = ReportView(Report.model_validate(standard))
    assert view.figures["ebitda_margin", 2025].reason == "Review pending."
    assert view.figures["revenue_growth", 2025].reason == "No calculation supplied for this year."


@pytest.mark.parametrize(
    ("income", "exact", "display"),
    [
        ("987.6", "12.345", "12.35%"),
        ("-987.6", "-12.345", "-12.35%"),
    ],
)
def test_percentage_validation_precedes_display_rounding(standard, income, exact, display):
    set_amount(metric(standard, "revenue", 2025), "8000")
    set_amount(metric(standard, "net_income", 2025), income)
    standard["calculations"] = [
        {"metric": "net_profit_margin", "reporting_year": 2025, "percentage": exact}
    ]
    assert (
        ReportView(Report.model_validate(standard)).figures["net_profit_margin", 2025].display
        == display
    )
    standard["calculations"][0]["percentage"] = display.rstrip("%")
    with pytest.raises(ValidationError, match="net_profit_margin for 2025: .*disagrees"):
        Report.model_validate(standard)


def test_extreme_values_stay_numeric_and_readable_in_documents(tmp_path, standard):
    set_amount(metric(standard, "revenue", 2024), "0.00000123456789012345")
    set_amount(metric(standard, "revenue", 2025), "1000000000000000")
    set_amount(metric(standard, "net_income", 2025), "-999999999999999")
    raw_growth = "81000000729000452060908.0780515590380084606256508546773911332"
    standard["calculations"] = [
        {"metric": "revenue_growth", "reporting_year": 2025, "percentage": raw_growth},
        {"metric": "ebitda_margin", "reporting_year": 2025, "percentage": "0.00000081"},
    ]
    ppt, xlsx = publish_reports(Report.model_validate(standard), tmp_path / "extreme")
    table = table_for(Presentation(ppt))
    assert table.cell(1, 1).text == "EUR 1.23457E-06"
    assert table.cell(1, 2).text == "EUR 1.00000E+15"
    assert table.cell(4, 2).text == "EUR -1.00000E+15"
    assert table.cell(8, 2).text == "8.10000E+22%"
    assert table.cell(5, 2).text == "8.10000E-07%"
    sheet = load_workbook(xlsx).worksheets[0]
    assert sheet["D7"].data_type == "n" and sheet["D7"].value == 1e15
    assert sheet["B7"].value == pytest.approx(1.23456789012345e-6, abs=1e-20)
    assert sheet["D14"].data_type == "n" and sheet["D14"].value == pytest.approx(
        8.100000072900045e20
    )
    assert sheet["D14"].comment.text == f"Upstream percentage: {raw_growth}%"
    for path in (ppt, xlsx):
        tree = chart_xml(path)
        assert chart_values(tree) == {"0": 1.23456789012345e-6, "1": 1e15}
        assert tree.find(".//c:valAx/c:numFmt", NS).get("formatCode") == "0.00E+00"


def test_whitespace_company_uses_unavailable_placeholder(standard):
    standard["company_name"] = " \t\n "
    report = Report.model_validate(standard)
    assert report.company_name is None
    assert ReportView(report).company == "Company name unavailable"


def test_unusable_output_ancestors_are_rejected_before_mkdir(tmp_path, capsys):
    source = EXAMPLES / "standard-report.json"
    file = tmp_path / "file"
    file.write_text("unchanged")
    link = tmp_path / "dangling"
    link.symlink_to(tmp_path / "absent")
    for parent in (file, link):
        assert main(cli_args(source, parent / "report")) == 1
        assert "Output parent must be a directory" in capsys.readouterr().err
    assert main(cli_args(source, tmp_path / "new-parent" / "..")) == 1
    assert "Cannot traverse '..' through output path" in capsys.readouterr().err
    assert set(tmp_path.iterdir()) == {file, link}
    assert file.read_text() == "unchanged"


def test_existing_directory_symlink_can_be_an_output_parent(tmp_path):
    dest = tmp_path / "directory"
    dest.mkdir()
    link = tmp_path / "link"
    link.symlink_to(dest, target_is_directory=True)
    assert main(cli_args(EXAMPLES / "standard-report.json", link / "report")) == 0
    assert {p.name for p in (dest / "report").iterdir()} == {"deal-report.pptx", "deal-report.xlsx"}
