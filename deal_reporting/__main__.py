"""Command line entry point."""

import argparse
import sys
from pathlib import Path

from pydantic import ValidationError

from .models import load_report
from .reporting import publish_reports


def main(args: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Generate an offline PowerPoint and Excel deal report."
    )
    parser.add_argument("--input", type=Path, required=True, help="Local validated financial JSON")
    parser.add_argument("--output-dir", type=Path, required=True, help="Fresh report directory")
    options = parser.parse_args(args)
    try:
        report = load_report(options.input)
    except ValidationError as error:
        print(f"Invalid report {options.input}", file=sys.stderr)
        for issue in error.errors(include_input=False, include_context=False, include_url=False):
            location = ".".join(map(str, issue["loc"])) or "report"
            print(f"  {location}: {issue['msg']}", file=sys.stderr)
        return 2
    except (OSError, ValueError) as error:
        print(f"Invalid input {options.input}: {error}", file=sys.stderr)
        return 2

    try:
        paths = publish_reports(report, options.output_dir)
    except FileExistsError as error:
        print(f"Conflicting output path: {error}", file=sys.stderr)
        return 3
    except Exception as error:
        print(f"Report generation failed for {options.output_dir}: {error}", file=sys.stderr)
        return 1

    print(f"Company: {report.company_name or 'Unavailable'}")
    print(f"Reporting years: {', '.join(map(str, report.reporting_years))}")
    print(f"Currency: {report.currency or 'Mixed or unverified'}")
    print(f"Validation warnings: {len(report.warnings)}")
    for path in paths:
        print(f"Generated {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
