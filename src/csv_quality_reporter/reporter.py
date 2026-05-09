"""Validate CSV files and generate an Excel quality report.

The module scans an input directory for ``*.csv`` files, validates basic data
quality rules, and writes a standards-compliant ``.xlsx`` workbook containing a
summary and all findings. Runtime code uses only the Python standard library so
it can run in lightweight Python 3.11 environments.
"""

from __future__ import annotations

import argparse
import csv
import re
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable
from xml.sax.saxutils import escape

SUPPORTED_FORMATS = {"email", "date", "integer", "decimal"}
EMAIL_PATTERN = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
INTEGER_PATTERN = re.compile(r"^[+-]?\d+$")
DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d", "%d-%m-%Y")


@dataclass(frozen=True)
class CsvValidationConfig:
    """Configuration used to validate CSV files.

    Attributes:
        input_dir: Directory containing input CSV files.
        output_dir: Directory where the Excel report is written.
        required_columns: Columns that must exist and contain non-blank values.
        formats: Mapping of column names to expected format names. Supported
            format names are ``email``, ``date``, ``integer``, and ``decimal``.
        report_name: Name of the Excel workbook to create.
    """

    input_dir: Path = Path("input")
    output_dir: Path = Path("output")
    required_columns: tuple[str, ...] = field(default_factory=tuple)
    formats: dict[str, str] = field(default_factory=dict)
    report_name: str = "csv_quality_report.xlsx"

    @property
    def report_path(self) -> Path:
        """Return the full path of the Excel report."""

        return self.output_dir / self.report_name


def generate_report(config: CsvValidationConfig) -> Path:
    """Validate all CSV files from ``config.input_dir`` and write an Excel report.

    Args:
        config: Validation and output settings.

    Returns:
        Path to the generated Excel report.

    Raises:
        ValueError: If an unsupported format type is configured.
    """

    _validate_config(config)
    config.output_dir.mkdir(parents=True, exist_ok=True)

    csv_files = (
        sorted(config.input_dir.glob("*.csv")) if config.input_dir.exists() else []
    )
    findings: list[dict[str, object]] = []
    summaries: list[dict[str, object]] = []

    for csv_file in csv_files:
        file_findings, summary = _validate_csv_file(csv_file, config)
        findings.extend(file_findings)
        summaries.append(summary)

    if not csv_files:
        summaries.append(
            {
                "file": "",
                "status": "warning",
                "rows": 0,
                "columns": 0,
                "findings": 1,
                "message": f"No CSV files found in {config.input_dir}",
            }
        )
        findings.append(
            {
                "file": "",
                "row": "",
                "column": "",
                "rule": "no_csv_files",
                "value": "",
                "message": f"No CSV files found in {config.input_dir}",
            }
        )

    _write_excel_report(config.report_path, summaries, findings)
    return config.report_path


def _validate_config(config: CsvValidationConfig) -> None:
    unsupported = set(config.formats.values()) - SUPPORTED_FORMATS
    if unsupported:
        formatted = ", ".join(sorted(unsupported))
        raise ValueError(f"Unsupported format type(s): {formatted}")


def _validate_csv_file(
    csv_file: Path, config: CsvValidationConfig
) -> tuple[list[dict[str, object]], dict[str, object]]:
    findings: list[dict[str, object]] = []

    try:
        header, rows = _read_csv(csv_file)
    except Exception as exc:  # pragma: no cover - depends on filesystem/CSV edge cases
        findings.append(
            _finding(
                csv_file.name,
                "",
                "",
                "unreadable_csv",
                "",
                f"Could not read CSV file: {exc}",
            )
        )
        return findings, _summary(csv_file.name, 0, 0, len(findings), "error")

    findings.extend(_find_missing_columns(csv_file.name, header, config.required_columns))
    findings.extend(_find_empty_rows(csv_file.name, rows))
    findings.extend(
        _find_missing_required_values(csv_file.name, header, rows, config.required_columns)
    )
    findings.extend(_find_duplicate_rows(csv_file.name, header, rows))
    findings.extend(_find_invalid_formats(csv_file.name, header, rows, config.formats))

    return findings, _summary(
        csv_file.name,
        len(rows),
        len(header),
        len(findings),
        "ok" if not findings else "issues_found",
    )


def _read_csv(csv_file: Path) -> tuple[list[str], list[dict[str, object]]]:
    with csv_file.open(newline="", encoding="utf-8-sig") as file_handle:
        reader = csv.reader(file_handle)
        try:
            raw_header = next(reader)
        except StopIteration:
            return [], []

        header = [_normalize_cell(cell) for cell in raw_header]
        rows: list[dict[str, object]] = []
        for row_number, raw_values in enumerate(reader, start=2):
            normalized_values = [_normalize_cell(cell) for cell in raw_values]
            values_by_column = {
                column: normalized_values[index] if index < len(normalized_values) else ""
                for index, column in enumerate(header)
            }
            rows.append(
                {
                    "row_number": row_number,
                    "values": values_by_column,
                    "raw_values": normalized_values,
                }
            )
        return header, rows


def _find_missing_columns(
    file_name: str, header: list[str], required_columns: Iterable[str]
) -> list[dict[str, object]]:
    return [
        _finding(
            file_name,
            "",
            column,
            "missing_required_column",
            "",
            f"Required column '{column}' is missing",
        )
        for column in required_columns
        if column not in header
    ]


def _find_empty_rows(file_name: str, rows: list[dict[str, object]]) -> list[dict[str, object]]:
    return [
        _finding(
            file_name, row["row_number"], "", "empty_row", "", "Row is completely empty"
        )
        for row in rows
        if _is_empty_raw_row(row)
    ]


def _find_missing_required_values(
    file_name: str,
    header: list[str],
    rows: list[dict[str, object]],
    required_columns: Iterable[str],
) -> list[dict[str, object]]:
    findings: list[dict[str, object]] = []
    for column in required_columns:
        if column not in header:
            continue
        for row in rows:
            values = row["values"]
            if isinstance(values, dict) and values.get(column, "") == "":
                findings.append(
                    _finding(
                        file_name,
                        row["row_number"],
                        column,
                        "missing_required_value",
                        "",
                        f"Required column '{column}' has a blank value",
                    )
                )
    return findings


def _find_duplicate_rows(
    file_name: str, header: list[str], rows: list[dict[str, object]]
) -> list[dict[str, object]]:
    row_keys: dict[tuple[str, ...], list[dict[str, object]]] = {}
    for row in rows:
        if _is_empty_raw_row(row):
            continue
        values = row["values"]
        if not isinstance(values, dict):
            continue
        key = tuple(str(values.get(column, "")) for column in header)
        row_keys.setdefault(key, []).append(row)

    findings: list[dict[str, object]] = []
    for duplicate_rows in row_keys.values():
        if len(duplicate_rows) < 2:
            continue
        for row in duplicate_rows:
            values = row["values"]
            findings.append(
                _finding(
                    file_name,
                    row["row_number"],
                    "",
                    "duplicate_row",
                    _row_value(header, values if isinstance(values, dict) else {}),
                    "Row is duplicated",
                )
            )
    return findings


def _find_invalid_formats(
    file_name: str,
    header: list[str],
    rows: list[dict[str, object]],
    formats: dict[str, str],
) -> list[dict[str, object]]:
    findings: list[dict[str, object]] = []
    for column, expected_format in formats.items():
        if column not in header:
            findings.append(
                _finding(
                    file_name,
                    "",
                    column,
                    "format_column_missing",
                    "",
                    f"Column '{column}' configured for format validation is missing",
                )
            )
            continue

        for row in rows:
            values = row["values"]
            if not isinstance(values, dict):
                continue
            value = str(values.get(column, ""))
            if value == "":
                continue
            if not _is_valid_format(value, expected_format):
                findings.append(
                    _finding(
                        file_name,
                        row["row_number"],
                        column,
                        "invalid_format",
                        value,
                        f"Expected {expected_format} format in column '{column}'",
                    )
                )
    return findings


def _is_valid_format(value: str, expected_format: str) -> bool:
    if expected_format == "email":
        return bool(EMAIL_PATTERN.fullmatch(value))
    if expected_format == "integer":
        return bool(INTEGER_PATTERN.fullmatch(value))
    if expected_format == "decimal":
        try:
            Decimal(value)
        except InvalidOperation:
            return False
        return True
    if expected_format == "date":
        return _is_valid_date(value)
    raise ValueError(f"Unsupported format type: {expected_format}")


def _is_valid_date(value: str) -> bool:
    try:
        datetime.fromisoformat(value)
        return True
    except ValueError:
        pass

    for date_format in DATE_FORMATS:
        try:
            datetime.strptime(value, date_format)
            return True
        except ValueError:
            continue
    return False


def _write_excel_report(
    report_path: Path, summaries: list[dict[str, object]], findings: list[dict[str, object]]
) -> None:
    worksheets = [
        (
            "summary",
            ["file", "status", "rows", "columns", "findings", "message"],
            summaries,
        ),
        (
            "findings",
            ["file", "row", "column", "rule", "value", "message"],
            findings,
        ),
    ]

    with zipfile.ZipFile(report_path, "w", compression=zipfile.ZIP_DEFLATED) as workbook:
        workbook.writestr("[Content_Types].xml", _content_types_xml(len(worksheets)))
        workbook.writestr("_rels/.rels", _root_relationships_xml())
        workbook.writestr("xl/workbook.xml", _workbook_xml([name for name, _, _ in worksheets]))
        workbook.writestr("xl/_rels/workbook.xml.rels", _workbook_relationships_xml(len(worksheets)))
        workbook.writestr("xl/styles.xml", _styles_xml())
        for index, (_, headers, records) in enumerate(worksheets, start=1):
            workbook.writestr(f"xl/worksheets/sheet{index}.xml", _worksheet_xml(headers, records))


def _worksheet_xml(headers: list[str], records: list[dict[str, object]]) -> str:
    rows = [headers]
    rows.extend([[record.get(header, "") for header in headers] for record in records])
    row_xml = []
    for row_index, row in enumerate(rows, start=1):
        cells = []
        for column_index, value in enumerate(row, start=1):
            cell_reference = f"{_excel_column_name(column_index)}{row_index}"
            cells.append(
                f'<c r="{cell_reference}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'
            )
        row_xml.append(f'<row r="{row_index}">{"".join(cells)}</row>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(row_xml)}</sheetData>'
        '</worksheet>'
    )


def _content_types_xml(sheet_count: int) -> str:
    sheet_overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{index}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for index in range(1, sheet_count + 1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f"{sheet_overrides}"
        '</Types>'
    )


def _root_relationships_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '</Relationships>'
    )


def _workbook_xml(sheet_names: list[str]) -> str:
    sheets_xml = "".join(
        f'<sheet name="{escape(sheet_name)}" sheetId="{index}" r:id="rId{index}"/>'
        for index, sheet_name in enumerate(sheet_names, start=1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{sheets_xml}</sheets>'
        '</workbook>'
    )


def _workbook_relationships_xml(sheet_count: int) -> str:
    sheet_relationships = "".join(
        f'<Relationship Id="rId{index}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{index}.xml"/>'
        for index in range(1, sheet_count + 1)
    )
    styles_relationship_id = sheet_count + 1
    return (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{sheet_relationships}"
        f'<Relationship Id="rId{styles_relationship_id}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        '</Relationships>'
    )


def _styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '</styleSheet>'
    )


def _excel_column_name(column_index: int) -> str:
    name = ""
    while column_index:
        column_index, remainder = divmod(column_index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def _summary(
    file_name: str, rows: int, columns: int, findings: int, status: str
) -> dict[str, object]:
    return {
        "file": file_name,
        "status": status,
        "rows": rows,
        "columns": columns,
        "findings": findings,
        "message": "" if findings else "No issues found",
    }


def _finding(
    file_name: str,
    row: int | str | object,
    column: str,
    rule: str,
    value: object,
    message: str,
) -> dict[str, object]:
    return {
        "file": file_name,
        "row": row,
        "column": column,
        "rule": rule,
        "value": value,
        "message": message,
    }


def _normalize_cell(value: object) -> str:
    return "" if value is None else str(value).strip()


def _is_empty_raw_row(row: dict[str, object]) -> bool:
    raw_values = row.get("raw_values", [])
    return isinstance(raw_values, list) and all(str(value) == "" for value in raw_values)


def _row_value(header: list[str], values: dict[str, object]) -> str:
    return " | ".join(f"{column}={values.get(column, '')}" for column in header)


def _parse_required_columns(raw_values: list[str] | None) -> tuple[str, ...]:
    if not raw_values:
        return ()
    columns: list[str] = []
    for raw_value in raw_values:
        columns.extend(_split_csv_argument(raw_value))
    return tuple(dict.fromkeys(columns))


def _parse_format_rules(raw_values: list[str] | None) -> dict[str, str]:
    if not raw_values:
        return {}

    rules: dict[str, str] = {}
    for raw_value in raw_values:
        for rule in _split_csv_argument(raw_value):
            if ":" not in rule:
                raise ValueError(f"Invalid format rule '{rule}'. Use column:type")
            column, expected_format = (part.strip() for part in rule.split(":", 1))
            if not column or not expected_format:
                raise ValueError(f"Invalid format rule '{rule}'. Use column:type")
            rules[column] = expected_format
    return rules


def _split_csv_argument(raw_value: str) -> list[str]:
    return [part.strip() for part in raw_value.split(",") if part.strip()]


def build_parser() -> argparse.ArgumentParser:
    """Create the command-line argument parser."""

    parser = argparse.ArgumentParser(
        description="Validate CSV files from input/ and generate an Excel report in output/."
    )
    parser.add_argument(
        "--input-dir", type=Path, default=Path("input"), help="Directory with CSV files"
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("output"),
        help="Directory for the Excel report",
    )
    parser.add_argument(
        "--required-column",
        action="append",
        dest="required_columns",
        help="Required column. Can be repeated or receive comma-separated values.",
    )
    parser.add_argument(
        "--format",
        action="append",
        dest="formats",
        help="Format rule as column:type. Supported types: email, date, integer, decimal.",
    )
    parser.add_argument(
        "--report-name",
        default="csv_quality_report.xlsx",
        help="Excel report file name to create inside --output-dir.",
    )
    return parser


def main() -> None:
    """Run the command-line interface."""

    parser = build_parser()
    args = parser.parse_args()

    try:
        config = CsvValidationConfig(
            input_dir=args.input_dir,
            output_dir=args.output_dir,
            required_columns=_parse_required_columns(args.required_columns),
            formats=_parse_format_rules(args.formats),
            report_name=args.report_name,
        )
        report_path = generate_report(config)
    except ValueError as exc:
        parser.error(str(exc))

    print(f"Report generated: {report_path}")
