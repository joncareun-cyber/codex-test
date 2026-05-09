from pathlib import Path
import zipfile

import pytest

from csv_quality_reporter import CsvValidationConfig, generate_report


def test_generate_report_detects_required_columns_empty_rows_duplicates_and_formats(tmp_path: Path) -> None:
    input_dir = tmp_path / "input"
    output_dir = tmp_path / "output"
    input_dir.mkdir()

    (input_dir / "people.csv").write_text(
        "id,email,birth_date,amount\n"
        "1,alice@example.com,2024-01-01,10.50\n"
        "2,not-an-email,not-a-date,abc\n"
        ",,,\n"
        "1,alice@example.com,2024-01-01,10.50\n",
        encoding="utf-8",
    )
    (input_dir / "missing.csv").write_text("id,email\n1,bob@example.com\n", encoding="utf-8")

    report_path = generate_report(
        CsvValidationConfig(
            input_dir=input_dir,
            output_dir=output_dir,
            required_columns=("id", "email", "birth_date"),
            formats={"email": "email", "birth_date": "date", "amount": "decimal"},
        )
    )

    assert report_path == output_dir / "csv_quality_report.xlsx"
    assert report_path.exists()

    findings_xml = _read_xlsx_member(report_path, "xl/worksheets/sheet2.xml")
    assert "missing_required_column" in findings_xml
    assert "empty_row" in findings_xml
    assert "missing_required_value" in findings_xml
    assert "duplicate_row" in findings_xml
    assert "invalid_format" in findings_xml
    assert "format_column_missing" in findings_xml


def test_generate_report_creates_warning_when_no_csv_files_exist(tmp_path: Path) -> None:
    input_dir = tmp_path / "input"
    output_dir = tmp_path / "output"
    input_dir.mkdir()

    report_path = generate_report(CsvValidationConfig(input_dir=input_dir, output_dir=output_dir))

    findings_xml = _read_xlsx_member(report_path, "xl/worksheets/sheet2.xml")
    assert "no_csv_files" in findings_xml


def test_generate_report_rejects_unsupported_format(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="Unsupported format"):
        generate_report(
            CsvValidationConfig(
                input_dir=tmp_path / "input",
                output_dir=tmp_path / "output",
                formats={"email": "phone"},
            )
        )


def test_generated_file_is_a_valid_xlsx_container(tmp_path: Path) -> None:
    input_dir = tmp_path / "input"
    output_dir = tmp_path / "output"
    input_dir.mkdir()
    (input_dir / "ok.csv").write_text("id,email\n1,a@example.com\n", encoding="utf-8")

    report_path = generate_report(
        CsvValidationConfig(
            input_dir=input_dir,
            output_dir=output_dir,
            required_columns=("id", "email"),
            formats={"email": "email"},
        )
    )

    with zipfile.ZipFile(report_path) as workbook:
        names = set(workbook.namelist())

    assert "[Content_Types].xml" in names
    assert "xl/workbook.xml" in names
    assert "xl/worksheets/sheet1.xml" in names
    assert "xl/worksheets/sheet2.xml" in names


def _read_xlsx_member(report_path: Path, member: str) -> str:
    with zipfile.ZipFile(report_path) as workbook:
        return workbook.read(member).decode("utf-8")
