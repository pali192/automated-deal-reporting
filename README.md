# Automated Deal Reporting

Corporate finance analysts need a first-pass acquisition target briefing and a workbook for checking the figures against source disclosures. Automated Deal Reporting turns financial JSON into an editable three-slide PowerPoint and a two-sheet Excel companion. The deck summarizes performance and data-quality issues, while the workbook pairs a financial overview with source excerpts, upstream warnings, and calculation notes.

The CLI uses Python 3.12+, argparse, Pydantic, Decimal, python-pptx, and openpyxl. Report generation runs offline after installation.

## Install and run

From the project directory, with Python 3.12 or newer and a POSIX shell such as Bash or Zsh:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install .
python -m deal_reporting --input examples/standard-report.json --output-dir output/standard
```

Each run needs a readable JSON file and a fresh output directory. The CLI stages both documents beside the destination and moves them into place after both saves succeed. It safeguards existing destinations and returns **0** on success, **1** for output or generation errors, **2** for invalid input or arguments, and **3** when the destination already exists. Use `python -m deal_reporting --help` for the CLI options.

## Fictional examples

| Input | What to look for |
| --- | --- |
| [Nordwerk Industrial Systems](examples/standard-report.json) | EUR 48.2m in 2025 revenue, 16.80% EBITDA margin, and 13.41% revenue growth |
| [Harbor Vale Logistics](examples/missing-data-report.json) | USD 51.4m in 2025 revenue, 6.64% growth, missing EBITDA, and USD −1.5m net income |
| [Alderbridge Materials](examples/ambiguous-report.json) | EUR 68m in 2024 revenue, conflicting 2025 revenue, a chart gap, and three upstream warnings |

Open the generated standard [PowerPoint](examples/sample-output/deal-report.pptx) and [Excel workbook](examples/sample-output/deal-report.xlsx). To generate the other two reports:

```bash
python -m deal_reporting --input examples/missing-data-report.json --output-dir output/missing
python -m deal_reporting --input examples/ambiguous-report.json --output-dir output/ambiguous
```

## Input contract

Automated Deal Reporting accepts validated JSON reports from [Financial Report Extractor](https://github.com/pali192/financial-report-extractor), an independent Python CLI that extracts, normalizes, and validates income statement data from supported PDFs. Both CLIs can be installed and run independently. The structured JSON data contract is the only link between them.

Annual Report PDF → Financial Report Extractor → Validated JSON → Automated Deal Reporting → PowerPoint & Excel

The bundled JSON files come from fictional PDFs processed by Financial Report Extractor. The optional `demonstration: true` field labels both outputs as fictional.

| Field | Supported data |
| --- | --- |
| `company_name`, `reporting_years`, `currency`, `scope` | Name or null, one or two distinct years, EUR/USD or null, and consolidated/standalone/unknown scope |
| `financial_values[]` | Revenue, EBITDA, EBIT, and net income keyed by `metric` and `reporting_year`. Entries carry `status`, `scope`, and `period` |
| `financial_values[].evidence[]` | One-based page, excerpt, header, source context, statement heading, table context, and source row and column mapping |
| `calculations[]` | EBITDA, EBIT, and net profit margins and revenue growth. `percentage` is in percentage points, so `16.8` means 16.8%. A null percentage carries an `explanation` |
| `warnings[]` | Upstream warning `code`, `message`, optional metric and year, and `source_pages` |

JSON decoding rejects duplicate object keys at every level. Schema validation checks field types, required fields, supported currencies and years, unique metric/year combinations, and numeric bounds. Monetary values accept finite JSON numbers or decimal strings. Nonzero normalized amounts range from 0.000001 through 10¹⁵ with at most 15 significant digits. Unit multipliers are integers from the set 1, 1000, and 1000000. A blank company name uses the unavailable label.

Contract validation checks that an `EXTRACTED` amount exactly matches the original amount times its multiplier, and reconciles the structured evidence with the reported scope, currency, period, and year where supplied. `MISSING` and `AMBIGUOUS` carry null amounts. Known blocking warnings for a metric and year must agree with the reported status. Unknown codes remain visible. Periods are `calendar_year`, `incompatible`, or `unknown`. An omitted value period is treated as unverified, or as incompatible when the evidence explicitly identifies an incompatible period.

For a supplied margin or growth percentage, the adapter requires comparable full calendar-year operands in the same currency and a known scope. The denominator must be positive. Growth uses the immediately preceding year. The submitted percentage must equal the extractor’s Decimal result at 60 significant digits with half-even rounding, before display rounding. Keep full precision in the input. Null and omitted calculations stay unavailable, and a supplied null keeps its explanation. Invalid supplied percentages are rejected with the affected metric and year.

## Architecture

```mermaid
flowchart LR
    A["Financial Report Extractor JSON"] --> B["Pydantic adapter and Decimal parsing"]
    B --> C["Shared report figures and chart eligibility"]
    C --> D["Editable PowerPoint"]
    C --> E["Excel overview and evidence"]
    D --> F["Staged report directory"]
    E --> F
```

PowerPoint uses compact currency labels and chronological comparison columns. Excel stores monetary figures as numeric cells in full currency units. Ordinary percentages use half-up rounding to two decimal places in both formats. Extreme amounts, percentages, and chart labels can use six significant digits in scientific notation. Excel retains numeric amount and chart data, and stores extreme percentages as numeric fractions to spreadsheet precision. Cell comments retain the supplied percentage when the ordinary display is rounded or the percentage is shown in scientific notation. PDF excerpts and other input strings are written as literal text in Excel. The evidence sheet keeps the original amounts, complete upstream warnings and calculation explanations, and continuation rows for long excerpts.

Charts share a zero baseline and plot eligible non-negative calendar-year revenue with a common currency and known statement scope. Missing and ambiguous amounts stay distinct from zero. The tables retain signed revenue and flag extracted amounts with limited period comparability. The reporter relies on the extractor for PDF interpretation and its financial validation decisions. Review the original disclosures before using the reports in a deal analysis.

## Verification and limits

```bash
python -m pip install -e '.[dev]'
python -m pytest --cov=deal_reporting --cov-branch --cov-report=term-missing
ruff check .
ruff format --check .
```

On macOS with Python 3.14.5, all 88 tests passed with 98.36% statement coverage (780/793) and 95.16% branch coverage (236/248). Both Ruff checks passed. Tests reopen the documents and check numeric cells, source evidence, editable tables, embedded chart data, and chart gaps in Office XML.

Earlier desktop checks rendered all three demonstration pairs and an extreme-value report in Apple Keynote 14.5 and Numbers 14.5 on macOS. Microsoft PowerPoint, Microsoft Excel, and the Python 3.12 runtime remain unverified. These previews are example desktop exports.

- [Standard financial performance slide rendered in Keynote](docs/visual-verification/keynote-financial-performance.png)
- [Conflicting data review slide rendered in Keynote](docs/visual-verification/keynote-data-quality.png)
- [Missing-data workbook overview rendered in Numbers](docs/visual-verification/numbers-missing-data.png)

The reporting contract covers EUR/USD, one statement scope, and up to two reporting years. It supports the extractor’s full calendar-year convention for comparisons. The review slide shows the first three warnings, their metric when supplied, and up to three groups of unavailable calculation reasons. The workbook carries the full entries. Outputs use spreadsheet floating-point precision. On a linear zero-based chart, a small positive value can be visually indistinguishable from the baseline when magnitudes differ sharply. Directory staging covers handled failures in one process. A process interruption or concurrent writer can interfere with publication.

This project was developed with AI assistance.
