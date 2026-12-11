"""Unit tests for safe Excel appending, backup creation, and atomic replacement."""

from pathlib import Path
import openpyxl
import pytest
from app.config import CANONICAL_COLUMNS
from app.models import GSTR1Record
from app.services.excel_writer import (
    check_file_locked,
    create_backup_copy,
    safe_append_records,
)


@pytest.fixture
def sample_records():
    return [
        GSTR1Record(
            gstin="33AAAAK2722N1ZR",
            legal_name="KUNNAMALAI PA CO-OP BANK LTD S-6041",
            financial_year="2026-27",
            tax_period="Jul-Sep",
            description="4A",
            value=21848.26,
            integrated_tax=0.00,
            central_tax=572.25,
            state_ut_tax=572.25,
            source_file="test1.pdf",
        ),
        GSTR1Record(
            gstin="33AAAAK2722N1ZR",
            legal_name="KUNNAMALAI PA CO-OP BANK LTD S-6041",
            financial_year="2026-27",
            tax_period="Jul-Sep",
            description="7",
            value=536224.87,
            integrated_tax=0.00,
            central_tax=9594.69,
            state_ut_tax=9594.69,
            source_file="test1.pdf",
        ),
    ]


def test_append_to_empty_worksheet(tmp_path, sample_records):
    wb_path = tmp_path / "empty_target.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GSTR1_Data"
    wb.save(str(wb_path))
    wb.close()

    success, msg, backup_path = safe_append_records(wb_path, "GSTR1_Data", sample_records)
    assert success is True
    assert backup_path is not None
    assert backup_path.exists()

    # Verify updated workbook
    wb_after = openpyxl.load_workbook(str(wb_path))
    ws_after = wb_after["GSTR1_Data"]

    # Header check (all 9 canonical columns in exact order)
    headers = [ws_after.cell(row=1, column=c).value for c in range(1, 10)]
    assert headers == CANONICAL_COLUMNS

    # Row 2 (record 1 - Table 4A)
    assert ws_after.cell(row=2, column=1).value == "33AAAAK2722N1ZR"
    assert ws_after.cell(row=2, column=2).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert ws_after.cell(row=2, column=3).value == "2026-27"
    assert ws_after.cell(row=2, column=4).value == "Jul-Sep"
    assert ws_after.cell(row=2, column=5).value == "4A"
    assert ws_after.cell(row=2, column=6).value == 21848.26
    assert isinstance(ws_after.cell(row=2, column=6).value, (float, int))
    assert ws_after.cell(row=2, column=6).number_format == "0.00"
    assert ws_after.cell(row=2, column=7).value == 0.00
    assert ws_after.cell(row=2, column=8).value == 572.25
    assert ws_after.cell(row=2, column=9).value == 572.25

    # Row 3 (record 2 - Table 7)
    assert ws_after.cell(row=3, column=1).value == "33AAAAK2722N1ZR"
    assert ws_after.cell(row=3, column=2).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert ws_after.cell(row=3, column=3).value == "2026-27"
    assert ws_after.cell(row=3, column=4).value == "Jul-Sep"
    assert ws_after.cell(row=3, column=5).value == "7"
    assert ws_after.cell(row=3, column=6).value == 536224.87
    assert ws_after.cell(row=3, column=7).value == 0.00
    assert ws_after.cell(row=3, column=8).value == 9594.69
    assert ws_after.cell(row=3, column=9).value == 9594.69

    wb_after.close()


def test_append_preserves_existing_data(tmp_path, sample_records):
    wb_path = tmp_path / "existing_target.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Monthly"

    # Pre-populate row 1 headers and row 2 existing data
    for col_idx, col in enumerate(CANONICAL_COLUMNS, start=1):
        ws.cell(row=1, column=col_idx, value=col)

    ws.cell(row=2, column=1, value="27AAACG0505N1ZY")
    ws.cell(row=2, column=2, value="EXISTING ENTITY")
    ws.cell(row=2, column=3, value="2025-26")
    ws.cell(row=2, column=4, value="Apr-Jun")
    ws.cell(row=2, column=5, value="4A")
    ws.cell(row=2, column=6, value=10000.00)
    ws.cell(row=2, column=7, value=1800.00)
    ws.cell(row=2, column=8, value=0.00)
    ws.cell(row=2, column=9, value=0.00)

    wb.save(str(wb_path))
    wb.close()

    success, msg, backup_path = safe_append_records(wb_path, "Monthly", sample_records)
    assert success is True

    # Reopen and check that row 2 is preserved and rows 3 and 4 are appended
    wb_after = openpyxl.load_workbook(str(wb_path))
    ws_after = wb_after["Monthly"]

    # Row 2 unchanged
    assert ws_after.cell(row=2, column=1).value == "27AAACG0505N1ZY"
    assert ws_after.cell(row=2, column=2).value == "EXISTING ENTITY"
    assert ws_after.cell(row=2, column=6).value == 10000.00

    # Appended records at row 3 and 4
    assert ws_after.cell(row=3, column=1).value == "33AAAAK2722N1ZR"
    assert ws_after.cell(row=3, column=2).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert ws_after.cell(row=3, column=5).value == "4A"
    assert ws_after.cell(row=4, column=2).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert ws_after.cell(row=4, column=5).value == "7"
    assert ws_after.cell(row=4, column=6).value == 536224.87

    wb_after.close()


def test_append_with_unrelated_columns_and_reordering(tmp_path, sample_records):
    wb_path = tmp_path / "complex_target.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GST"

    # Custom columns including unrelated columns and reordering:
    headers = [
        "ID", "Central Tax", "Legal name", "State/UT Tax", "GSTIN",
        "Financial year", "Note", "Description", "Value (₹)", "Integrated Tax", "Tax period"
    ]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)

    # Existing row 2
    ws.cell(row=2, column=1, value="ROW_001")
    ws.cell(row=2, column=7, value="Important note")

    wb.save(str(wb_path))
    wb.close()

    success, msg, _ = safe_append_records(wb_path, "GST", sample_records)
    assert success is True

    wb_after = openpyxl.load_workbook(str(wb_path))
    ws_after = wb_after["GST"]

    # Check appended row 3:
    assert ws_after.cell(row=3, column=1).value is None  # ID remains empty
    assert ws_after.cell(row=3, column=2).value == 572.25  # Central Tax
    assert ws_after.cell(row=3, column=3).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"  # Legal name
    assert ws_after.cell(row=3, column=4).value == 572.25  # State/UT Tax
    assert ws_after.cell(row=3, column=5).value == "33AAAAK2722N1ZR"  # GSTIN
    assert ws_after.cell(row=3, column=6).value == "2026-27"  # Financial year
    assert ws_after.cell(row=3, column=7).value is None  # Note column remains empty
    assert ws_after.cell(row=3, column=8).value == "4A"  # Description
    assert ws_after.cell(row=3, column=9).value == 21848.26  # Value
    assert ws_after.cell(row=3, column=10).value == 0.00  # Integrated Tax
    assert ws_after.cell(row=3, column=11).value == "Jul-Sep"  # Tax period

    wb_after.close()


def test_unrecognized_headers_rejects_without_mapping(tmp_path, sample_records):
    wb_path = tmp_path / "unrecognized.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.cell(row=1, column=1, value="Arbitrary Column A")
    ws.cell(row=1, column=2, value="Arbitrary Column B")
    ws.cell(row=2, column=1, value="Data 1")
    wb.save(str(wb_path))
    wb.close()

    success, msg, backup_path = safe_append_records(wb_path, ws.title, sample_records)
    assert success is False
    assert "missing or ambiguous headers" in msg.lower() or "manual column mapping" in msg.lower()


def test_temp_files_cleaned_up(tmp_path, sample_records):
    wb_path = tmp_path / "cleanup_test.xlsx"
    wb = openpyxl.Workbook()
    wb.save(str(wb_path))
    wb.close()

    success, _, _ = safe_append_records(wb_path, wb.active.title, sample_records)
    assert success is True

    # No leftover temporary files starting with .tmp_ in folder
    temp_files = list(tmp_path.glob(".tmp_*"))
    assert len(temp_files) == 0
