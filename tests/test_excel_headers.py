"""Unit tests for Excel header discovery and column mapping scenarios."""

from pathlib import Path
import openpyxl
import pytest
from app.config import CANONICAL_COLUMNS
from app.services.excel_reader import (
    discover_headers,
    inspect_workbook,
    is_sheet_empty,
    normalize_header_string,
)


def test_normalize_header_string():
    assert normalize_header_string("GSTIN") == "gstin"
    assert normalize_header_string("Value (₹)") == "value"
    assert normalize_header_string("Integrated Tax (₹)") == "integratedtax"
    assert normalize_header_string("Central Tax") == "centraltax"
    assert normalize_header_string("State/UT Tax") == "stateuttax"
    assert normalize_header_string("Description") == "description"


def test_inspect_workbook_validation(tmp_path):
    # Reject non-xlsx
    xls_file = tmp_path / "test.xls"
    xls_file.write_text("dummy")
    with pytest.raises(ValueError, match="Only modern .xlsx"):
        inspect_workbook(xls_file)

    # Valid xlsx
    wb_file = tmp_path / "valid.xlsx"
    wb = openpyxl.Workbook()
    wb.create_sheet("July2026")
    wb.save(str(wb_file))
    wb.close()

    info = inspect_workbook(wb_file)
    assert "July2026" in info["sheet_names"]


def test_empty_worksheet(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    assert is_sheet_empty(ws) is True

    is_empty, header_row, mapping, unmapped = discover_headers(ws)
    assert is_empty is True
    assert header_row is None
    assert mapping == {}
    assert len(unmapped) == len(CANONICAL_COLUMNS)


def test_recognized_canonical_headers_row_1(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    # Write canonical headers
    for col_idx, col in enumerate(CANONICAL_COLUMNS, start=1):
        ws.cell(row=1, column=col_idx, value=col)

    is_empty, header_row, mapping, unmapped = discover_headers(ws)
    assert is_empty is False
    assert header_row == 1
    assert unmapped == []
    assert len(mapping) == len(CANONICAL_COLUMNS)
    assert mapping["GSTIN"] == 1
    assert mapping["Legal name"] == 2
    assert mapping["Financial year"] == 3
    assert mapping["Tax period"] == 4
    assert mapping["Description"] == 5
    assert mapping["Value"] == 6


def test_headers_in_row_3_with_aliases(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    # Put title in row 1
    ws.cell(row=1, column=1, value="Monthly GST Compilation")

    # Put aliased headers in row 3
    aliased_headers = [
        "GSTIN Number",
        "Legal Name of Registered Person",
        "Financial Year",
        "Return Period",
        "Section",
        "Value (₹)",
        "Integrated Tax (₹)",
        "Central Tax (₹)",
        "State/UT Tax (₹)",
    ]
    for col_idx, h in enumerate(aliased_headers, start=1):
        ws.cell(row=3, column=col_idx, value=h)

    is_empty, header_row, mapping, unmapped = discover_headers(ws)
    assert is_empty is False
    assert header_row == 3
    assert unmapped == []
    assert mapping["GSTIN"] == 1
    assert mapping["Legal name"] == 2
    assert mapping["Financial year"] == 3
    assert mapping["Tax period"] == 4
    assert mapping["Description"] == 5
    assert mapping["Value"] == 6


def test_reordered_and_additional_columns(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    # Put unrelated column in col 1, reordered headers in subsequent columns
    ws.cell(row=1, column=1, value="Serial No")
    ws.cell(row=1, column=2, value="Central Tax")
    ws.cell(row=1, column=3, value="State/UT Tax")
    ws.cell(row=1, column=4, value="GSTIN")
    ws.cell(row=1, column=5, value="Remarks")
    ws.cell(row=1, column=6, value="Description")
    ws.cell(row=1, column=7, value="Value (₹)")
    ws.cell(row=1, column=8, value="Integrated Tax")
    ws.cell(row=1, column=9, value="Legal name")
    ws.cell(row=1, column=10, value="Financial year")
    ws.cell(row=1, column=11, value="Tax period")

    is_empty, header_row, mapping, unmapped = discover_headers(ws)
    assert is_empty is False
    assert header_row == 1
    assert unmapped == []
    assert mapping["Central Tax"] == 2
    assert mapping["State/UT Tax"] == 3
    assert mapping["GSTIN"] == 4
    assert mapping["Description"] == 6
    assert mapping["Value"] == 7
    assert mapping["Integrated Tax"] == 8
    assert mapping["Legal name"] == 9
    assert mapping["Financial year"] == 10
    assert mapping["Tax period"] == 11


def test_missing_headers_in_non_empty_sheet():
    wb = openpyxl.Workbook()
    ws = wb.active
    # Data without GST headers
    ws.cell(row=1, column=1, value="Customer Name")
    ws.cell(row=1, column=2, value="Phone")
    ws.cell(row=2, column=1, value="Alice")
    ws.cell(row=2, column=2, value="9876543210")

    is_empty, header_row, mapping, unmapped = discover_headers(ws)
    assert is_empty is False
    assert header_row is None
    assert len(unmapped) == len(CANONICAL_COLUMNS)
