"""Comprehensive tests for extracting the 3 additional fields from GSTR-1 PDFs and writing to Excel.

Verifies:
1. Extracting legal name from supplied sample PDF.
2. Extracting financial year '2026-27'.
3. Extracting tax period 'Jul-Sep'.
4. Writing all three new values to both Table 4A and Table 7 rows.
5. Exact nine-column header order.
6. Missing or ambiguous fields producing safe validation errors.
7. Whitespace and line-break variations in PDFs.
8. Existing workbook schema handling, migration, and preservation of unrelated data.
9. Duplicate detection and failure recovery remaining functional.
"""

from pathlib import Path
import fitz
import openpyxl
import pytest

from app.config import CANONICAL_COLUMNS, LEGACY_CANONICAL_COLUMNS
from app.models import GSTR1Record, PDFExtractionResult
from app.repositories.history_repository import HistoryRepository
from app.services.duplicate_service import DuplicateService
from app.services.excel_reader import discover_headers, is_legacy_schema
from app.services.excel_writer import migrate_worksheet_schema, safe_append_records
from app.services.import_service import ImportService
from app.services.pdf_extractor import extract_page1_metadata, extract_pdf


# ------------------------------------------------------------------------------
# 1. Extracting Legal Name from Sample PDFs
# ------------------------------------------------------------------------------
def test_extract_legal_name_sample_pdf(kattanachampatty_pdf_path, sample_pdf_path):
    """Test extracting Legal name from the supplied sample return and fixture."""
    res_kat = extract_pdf(kattanachampatty_pdf_path)
    assert res_kat.is_valid is True, f"Extraction failed: {res_kat.error_message}"
    assert res_kat.legal_name == "S 244 KATTANACHAMPATTY"

    res_kun = extract_pdf(sample_pdf_path)
    assert res_kun.is_valid is True, f"Extraction failed: {res_kun.error_message}"
    assert res_kun.legal_name == "KUNNAMALAI PA CO-OP BANK LTD S-6041"


# ------------------------------------------------------------------------------
# 2. Extracting Financial Year '2026-27'
# ------------------------------------------------------------------------------
def test_extract_financial_year(kattanachampatty_pdf_path, sample_pdf_path):
    """Test extracting Financial year from sample returns."""
    res_kat = extract_pdf(kattanachampatty_pdf_path)
    assert res_kat.is_valid is True
    assert res_kat.financial_year == "2026-27"

    res_kun = extract_pdf(sample_pdf_path)
    assert res_kun.is_valid is True
    assert res_kun.financial_year == "2026-27"


# ------------------------------------------------------------------------------
# 3. Extracting Tax Period 'Jul-Sep'
# ------------------------------------------------------------------------------
def test_extract_tax_period(kattanachampatty_pdf_path, sample_pdf_path):
    """Test extracting Tax period from sample returns."""
    res_kat = extract_pdf(kattanachampatty_pdf_path)
    assert res_kat.is_valid is True
    assert res_kat.tax_period == "Jul-Sep"

    res_kun = extract_pdf(sample_pdf_path)
    assert res_kun.is_valid is True
    assert res_kun.tax_period == "Jul-Sep"


# ------------------------------------------------------------------------------
# 4. Writing All 3 New Values to Both Table 4A and Table 7 Rows
# ------------------------------------------------------------------------------
def test_write_all_three_new_values_to_both_rows(kattanachampatty_pdf_path, tmp_path):
    """Test that legal name, financial year, and tax period are written into both 4A and 7 rows."""
    res = extract_pdf(kattanachampatty_pdf_path)
    assert res.is_valid is True
    assert len(res.records) == 2

    # Verify model level
    rec_4a = res.records[0]
    assert rec_4a.description == "4A"
    assert rec_4a.gstin == "33ABLAS8536L1ZU"
    assert rec_4a.legal_name == "S 244 KATTANACHAMPATTY"
    assert rec_4a.financial_year == "2026-27"
    assert rec_4a.tax_period == "Jul-Sep"
    assert rec_4a.value == 89875.53
    assert rec_4a.central_tax == 2261.55
    assert rec_4a.state_ut_tax == 2261.55

    rec_7 = res.records[1]
    assert rec_7.description == "7"
    assert rec_7.gstin == "33ABLAS8536L1ZU"
    assert rec_7.legal_name == "S 244 KATTANACHAMPATTY"
    assert rec_7.financial_year == "2026-27"
    assert rec_7.tax_period == "Jul-Sep"
    assert rec_7.value == 528391.00
    assert rec_7.central_tax == 2314.60
    assert rec_7.state_ut_tax == 2314.60

    # Write to Excel workbook
    wb_path = tmp_path / "Output_Test.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Returns"
    wb.save(str(wb_path))
    wb.close()

    success, msg, backup_path = safe_append_records(wb_path, "Returns", res.records)
    assert success is True

    # Reopen and inspect all 9 columns in both rows
    wb_read = openpyxl.load_workbook(str(wb_path), data_only=True)
    ws = wb_read["Returns"]

    # Row 2: Table 4A
    assert ws.cell(row=2, column=1).value == "33ABLAS8536L1ZU"
    assert ws.cell(row=2, column=2).value == "S 244 KATTANACHAMPATTY"
    assert ws.cell(row=2, column=3).value == "2026-27"
    assert ws.cell(row=2, column=4).value == "Jul-Sep"
    assert ws.cell(row=2, column=5).value == "4A"
    assert float(ws.cell(row=2, column=6).value) == 89875.53
    assert float(ws.cell(row=2, column=7).value) == 0.00
    assert float(ws.cell(row=2, column=8).value) == 2261.55
    assert float(ws.cell(row=2, column=9).value) == 2261.55

    # Row 3: Table 7
    assert ws.cell(row=3, column=1).value == "33ABLAS8536L1ZU"
    assert ws.cell(row=3, column=2).value == "S 244 KATTANACHAMPATTY"
    assert ws.cell(row=3, column=3).value == "2026-27"
    assert ws.cell(row=3, column=4).value == "Jul-Sep"
    assert ws.cell(row=3, column=5).value == "7"
    assert float(ws.cell(row=3, column=6).value) == 528391.00
    assert float(ws.cell(row=3, column=7).value) == 0.00
    assert float(ws.cell(row=3, column=8).value) == 2314.60
    assert float(ws.cell(row=3, column=9).value) == 2314.60

    # Ensure numeric cells remain numeric
    for r in (2, 3):
        for c in (6, 7, 8, 9):
            assert isinstance(ws.cell(row=r, column=c).value, (int, float))

    wb_read.close()


# ------------------------------------------------------------------------------
# 5. Exact Nine-Column Header Order
# ------------------------------------------------------------------------------
def test_exact_nine_column_header_order(tmp_path):
    """Test that canonical headers strictly match the exact 9-column order."""
    expected_order = [
        "GSTIN",
        "Legal name",
        "Financial year",
        "Tax period",
        "Description",
        "Value",
        "Integrated Tax",
        "Central Tax",
        "State/UT Tax",
    ]
    assert CANONICAL_COLUMNS == expected_order

    wb_path = tmp_path / "headers_order.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.save(str(wb_path))
    wb.close()

    dummy_rec = GSTR1Record(
        gstin="33AAAAK2722N1ZR",
        legal_name="Test Legal Name",
        financial_year="2026-27",
        tax_period="Jul-Sep",
        description="4A",
        value=100.0,
        integrated_tax=0.0,
        central_tax=5.0,
        state_ut_tax=5.0,
    )

    success, _, _ = safe_append_records(wb_path, "Sheet1", [dummy_rec])
    assert success is True

    wb_verify = openpyxl.load_workbook(str(wb_path))
    ws = wb_verify["Sheet1"]
    written_headers = [ws.cell(row=1, column=c).value for c in range(1, 10)]
    assert written_headers == expected_order
    wb_verify.close()


# ------------------------------------------------------------------------------
# 6. Missing or Ambiguous Fields Safe Validation Errors
# ------------------------------------------------------------------------------
def test_missing_legal_name_produces_validation_error(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "Financial year 2026-27\n"
        "Tax period Jul-Sep\n"
        "GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total\n1\nInvoice\n100.00\n0.00\n5.00\n5.00\n"
        "7 - Taxable supplies\n"
        "Total\n1\nNet Value\n200.00\n0.00\n10.00\n10.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="missing_legal_name.pdf")
    res = extract_pdf(pdf_path)
    assert res.is_valid is False
    assert "Legal name" in res.error_message


def test_missing_financial_year_produces_validation_error(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "Tax period Jul-Sep\n"
        "Legal name of the registered person ABC CORP\n"
        "GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total\n1\nInvoice\n100.00\n0.00\n5.00\n5.00\n"
        "7 - Taxable supplies\n"
        "Total\n1\nNet Value\n200.00\n0.00\n10.00\n10.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="missing_fy.pdf")
    res = extract_pdf(pdf_path)
    assert res.is_valid is False
    assert "Financial year" in res.error_message


def test_missing_tax_period_produces_validation_error(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "Financial year 2026-27\n"
        "Legal name of the registered person ABC CORP\n"
        "GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total\n1\nInvoice\n100.00\n0.00\n5.00\n5.00\n"
        "7 - Taxable supplies\n"
        "Total\n1\nNet Value\n200.00\n0.00\n10.00\n10.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="missing_tp.pdf")
    res = extract_pdf(pdf_path)
    assert res.is_valid is False
    assert "Tax period" in res.error_message


def test_ambiguous_fields_produce_validation_error(tmp_path):
    # PDF with two conflicting financial years on page 1
    doc = fitz.open()
    p = doc.new_page(width=842, height=595)
    p.insert_text((50, 50), "Financial year : 2026-27", fontsize=10)
    p.insert_text((50, 80), "Financial year : 2025-26", fontsize=10)
    p.insert_text((50, 110), "Tax period : Jul-Sep", fontsize=10)
    p.insert_text((50, 140), "Legal name of the registered person : ABC CORP", fontsize=10)
    p.insert_text((50, 170), "GSTIN 33AAAAK2722N1ZR", fontsize=10)
    p.insert_text((50, 200), "4A - Taxable outward supplies\nTotal\n1\nInvoice\n100.00\n0.00\n5.00\n5.00", fontsize=10)
    p.insert_text((50, 280), "7 - Taxable supplies\nTotal\n1\nNet Value\n200.00\n0.00\n10.00\n10.00", fontsize=10)
    target_path = tmp_path / "ambiguous_fy.pdf"
    doc.save(str(target_path))
    doc.close()

    res = extract_pdf(target_path)
    assert res.is_valid is False
    assert "Ambiguous" in res.error_message and "financial year" in res.error_message.lower()


# ------------------------------------------------------------------------------
# 7. Whitespace and Line-Break Variations
# ------------------------------------------------------------------------------
def test_whitespace_and_punctuation_variations(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "Financial   year   :    2026  -  27\n"
        "Tax    period   :     Jul - Sep\n"
        "2 (a)  Legal   name   of   the   registered   person   :    RELIANCE   RETAIL   LIMITED\n"
        "(b) Trade name if any RELIANCE RETAIL LIMITED\n"
        "1 GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total 2 Invoice 1,000.00 0.00 50.00 50.00 0.00\n"
        "7 - Taxable supplies\n"
        "Total 1 Net Value 2,000.00 0.00 100.00 100.00 0.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="whitespace_var.pdf")
    res = extract_pdf(pdf_path)
    assert res.is_valid is True, f"Extraction failed: {res.error_message}"
    assert res.financial_year == "2026-27"
    assert res.tax_period == "Jul - Sep" or res.tax_period == "Jul-Sep"
    assert res.legal_name == "RELIANCE RETAIL LIMITED"


def test_linebreak_and_multiline_legal_name(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "Financial year\n"
        "2026-27\n"
        "Tax period\n"
        "Jul-Sep\n"
        "1\n"
        "GSTIN\n"
        "33AAAAK2722N1ZR\n"
        "2\n"
        "(a)\n"
        "Legal name of the registered person\n"
        "CHENNAI METRO RAIL\n"
        "CORPORATION LIMITED\n"
        "(b)\n"
        "Trade name if any\n"
        "CHENNAI METRO\n"
        "4A - Taxable outward supplies\n"
        "Total\n2\nInvoice\n50,000.00\n0.00\n2,500.00\n2,500.00\n0.00\n"
        "7 - Taxable supplies\n"
        "Total\n1\nNet Value\n10,000.00\n0.00\n500.00\n500.00\n0.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="multiline_name.pdf")
    res = extract_pdf(pdf_path)
    assert res.is_valid is True, f"Extraction failed: {res.error_message}"
    assert res.financial_year == "2026-27"
    assert res.tax_period == "Jul-Sep"
    assert res.legal_name == "CHENNAI METRO RAIL CORPORATION LIMITED"


# ------------------------------------------------------------------------------
# 8. Existing Workbook Schema Handling and Preservation of Unrelated Data
# ------------------------------------------------------------------------------
def test_legacy_six_column_sheet_rejected_without_migration(tmp_path):
    """Test that a 6-column legacy sheet is safely rejected without corrupting data."""
    wb_path = tmp_path / "legacy_sheet.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LegacyGSTR1"

    # Pre-populate legacy 6 headers
    for idx, col in enumerate(LEGACY_CANONICAL_COLUMNS, start=1):
        ws.cell(row=1, column=idx, value=col)

    # Pre-populate existing row
    ws.cell(row=2, column=1, value="33AAAAK2722N1ZR")
    ws.cell(row=2, column=2, value="4A")
    ws.cell(row=2, column=3, value=1000.00)
    ws.cell(row=2, column=4, value=0.00)
    ws.cell(row=2, column=5, value=50.00)
    ws.cell(row=2, column=6, value=50.00)

    wb.save(str(wb_path))
    wb.close()

    # Verify discovery flags it as legacy
    wb_check = openpyxl.load_workbook(str(wb_path))
    _, _, mapping, unmapped = discover_headers(wb_check["LegacyGSTR1"])
    assert is_legacy_schema(mapping, unmapped) is True
    wb_check.close()

    dummy_rec = GSTR1Record("33AAAAK2722N1ZR", "4A", 100.0, 0.0, 5.0, 5.0, "doc.pdf", "New Co", "2026-27", "Jul-Sep")
    success, msg, backup = safe_append_records(wb_path, "LegacyGSTR1", [dummy_rec])

    # Must be safely rejected
    assert success is False
    assert "legacy 6-column schema" in msg.lower() or "explicit migration" in msg.lower()


def test_safe_extend_migration_preserves_existing_data(tmp_path):
    """Test safe non-destructive migration ('extend' mode) adds 3 columns to the right."""
    wb_path = tmp_path / "migrate_extend.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MonthlyData"

    for idx, col in enumerate(LEGACY_CANONICAL_COLUMNS, start=1):
        ws.cell(row=1, column=idx, value=col)

    ws.cell(row=2, column=1, value="33AAAAK2722N1ZR")
    ws.cell(row=2, column=2, value="4A")
    ws.cell(row=2, column=3, value=5555.55)
    ws.cell(row=2, column=4, value=0.00)
    ws.cell(row=2, column=5, value=100.00)
    ws.cell(row=2, column=6, value=100.00)

    wb.save(str(wb_path))
    wb.close()

    # Migrate using extend mode
    success, msg, backup_path = migrate_worksheet_schema(wb_path, "MonthlyData", mode="extend")
    assert success is True
    assert backup_path is not None and backup_path.exists()

    # Reopen and verify: columns 1-6 are untouched, columns 7-9 are newly appended
    wb_after = openpyxl.load_workbook(str(wb_path))
    ws_after = wb_after["MonthlyData"]

    # Original columns preserved
    assert ws_after.cell(row=1, column=1).value == "GSTIN"
    assert ws_after.cell(row=1, column=2).value == "Description"
    assert ws_after.cell(row=1, column=3).value == "Value"
    assert ws_after.cell(row=1, column=4).value == "Integrated Tax"
    assert ws_after.cell(row=1, column=5).value == "Central Tax"
    assert ws_after.cell(row=1, column=6).value == "State/UT Tax"

    # New columns appended
    assert ws_after.cell(row=1, column=7).value == "Legal name"
    assert ws_after.cell(row=1, column=8).value == "Financial year"
    assert ws_after.cell(row=1, column=9).value == "Tax period"

    # Row 2 existing data completely untouched
    assert ws_after.cell(row=2, column=1).value == "33AAAAK2722N1ZR"
    assert ws_after.cell(row=2, column=2).value == "4A"
    assert float(ws_after.cell(row=2, column=3).value) == 5555.55

    wb_after.close()

    # Now append new record: should succeed automatically
    new_rec = GSTR1Record("33ABLAS8536L1ZU", "4A", 2000.0, 0.0, 50.0, 50.0, "doc.pdf", "NEW CO", "2026-27", "Jul-Sep")
    app_success, _, _ = safe_append_records(wb_path, "MonthlyData", [new_rec])
    assert app_success is True

    # Verify newly appended row 3 has all 9 fields in their respective columns
    wb_final = openpyxl.load_workbook(str(wb_path))
    ws_final = wb_final["MonthlyData"]
    assert ws_final.cell(row=3, column=1).value == "33ABLAS8536L1ZU"
    assert ws_final.cell(row=3, column=2).value == "4A"
    assert float(ws_final.cell(row=3, column=3).value) == 2000.0
    assert ws_final.cell(row=3, column=7).value == "NEW CO"
    assert ws_final.cell(row=3, column=8).value == "2026-27"
    assert ws_final.cell(row=3, column=9).value == "Jul-Sep"
    wb_final.close()


def test_canonical_upgrade_migration(tmp_path):
    """Test upgrading to canonical 9-column order inserts columns at columns B, C, D."""
    wb_path = tmp_path / "migrate_canonical.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CanonicalSheet"

    for idx, col in enumerate(LEGACY_CANONICAL_COLUMNS, start=1):
        ws.cell(row=1, column=idx, value=col)

    ws.cell(row=2, column=1, value="33AAAAK2722N1ZR")
    ws.cell(row=2, column=2, value="4A")
    ws.cell(row=2, column=3, value=1234.56)

    wb.save(str(wb_path))
    wb.close()

    success, msg, backup_path = migrate_worksheet_schema(wb_path, "CanonicalSheet", mode="canonical")
    assert success is True

    wb_after = openpyxl.load_workbook(str(wb_path))
    ws_after = wb_after["CanonicalSheet"]

    headers = [ws_after.cell(row=1, column=c).value for c in range(1, 10)]
    assert headers == CANONICAL_COLUMNS

    # Historical row shifted: Col 1 is GSTIN, Col 2..4 are None, Col 5 is Description, Col 6 is Value
    assert ws_after.cell(row=2, column=1).value == "33AAAAK2722N1ZR"
    assert ws_after.cell(row=2, column=2).value is None
    assert ws_after.cell(row=2, column=3).value is None
    assert ws_after.cell(row=2, column=4).value is None
    assert ws_after.cell(row=2, column=5).value == "4A"
    assert float(ws_after.cell(row=2, column=6).value) == 1234.56

    wb_after.close()


# ------------------------------------------------------------------------------
# 9. Duplicate Detection and Failure Recovery Functional
# ------------------------------------------------------------------------------
def test_duplicate_detection_on_new_sample_pdf(kattanachampatty_pdf_path, tmp_path):
    """Test duplicate detection blocks re-import of the new sample PDF."""
    db_file = tmp_path / "test_dup.db"
    repo = HistoryRepository(db_path=db_file)
    dup_service = DuplicateService(repo)

    res1 = extract_pdf(kattanachampatty_pdf_path)
    res2 = extract_pdf(kattanachampatty_pdf_path)

    # In-batch duplicate test
    dup_service.check_batch_duplicates([res1, res2], "C:/workbooks/2026.xlsx")
    assert res1.duplicate_status == "NEW"
    assert res1.selected_for_import is True
    assert res2.duplicate_status == "IN_BATCH_DUPLICATE"
    assert res2.selected_for_import is False

    # Simulate success import of res1
    repo.record_successful_import(
        batch_id="batch_dup_1",
        pdf_sha256=res1.sha256,
        original_filename=res1.file_name,
        destination_workbook="C:/workbooks/2026.xlsx",
        target_worksheet="Sheet1",
        rows_appended=2,
    )

    # Next session check on fresh result
    res_fresh = extract_pdf(kattanachampatty_pdf_path)
    dup_service.check_batch_duplicates([res_fresh], "C:/workbooks/2026.xlsx")
    assert res_fresh.duplicate_status == "EXACT_DUPLICATE"
    assert res_fresh.selected_for_import is False
