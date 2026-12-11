"""Comprehensive End-to-End Acceptance Test on reference sample fixture."""

from pathlib import Path
import openpyxl
import pytest
from app.config import CANONICAL_COLUMNS
from app.repositories.history_repository import HistoryRepository
from app.services.import_service import ImportService
from app.services.pdf_extractor import extract_pdf


def test_full_acceptance_workflow_sample_pdf(sample_pdf_path, tmp_path):
    # 1. Extraction assertion
    result = extract_pdf(sample_pdf_path)
    assert result.is_valid is True, f"Extraction failed: {result.error_message}"
    assert result.gstin == "33AAAAK2722N1ZR"
    assert result.legal_name == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert result.financial_year == "2026-27"
    assert result.tax_period == "Jul-Sep"
    assert len(result.records) == 2

    rec1 = result.records[0]
    assert rec1.gstin == "33AAAAK2722N1ZR"
    assert rec1.legal_name == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert rec1.financial_year == "2026-27"
    assert rec1.tax_period == "Jul-Sep"
    assert rec1.description == "4A"
    assert rec1.value == 21848.26
    assert rec1.integrated_tax == 0.00
    assert rec1.central_tax == 572.25
    assert rec1.state_ut_tax == 572.25

    rec2 = result.records[1]
    assert rec2.gstin == "33AAAAK2722N1ZR"
    assert rec2.legal_name == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert rec2.financial_year == "2026-27"
    assert rec2.tax_period == "Jul-Sep"
    assert rec2.description == "7"
    assert rec2.value == 536224.87
    assert rec2.integrated_tax == 0.00
    assert rec2.central_tax == 9594.69
    assert rec2.state_ut_tax == 9594.69

    # 2. Setup isolated temporary destination workbook with prior existing data
    dest_wb_path = tmp_path / "Monthly_Compilation_Sept2026.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GSTR1_Consolidated"

    # Pre-populate canonical headers
    for idx, col in enumerate(CANONICAL_COLUMNS, start=1):
        ws.cell(row=1, column=idx, value=col)

    # Pre-populate an existing historical record
    ws.cell(row=2, column=1, value="33ABCDE1234F1Z5")
    ws.cell(row=2, column=2, value="PREVIOUS TAXPAYER")
    ws.cell(row=2, column=3, value="2025-26")
    ws.cell(row=2, column=4, value="Apr-Jun")
    ws.cell(row=2, column=5, value="4A")
    ws.cell(row=2, column=6, value=50000.00)
    ws.cell(row=2, column=7, value=0.00)
    ws.cell(row=2, column=8, value=2500.00)
    ws.cell(row=2, column=9, value=2500.00)

    wb.save(str(dest_wb_path))
    wb.close()

    # 3. Setup import service with isolated database
    db_path = tmp_path / "acceptance_history.db"
    repo = HistoryRepository(db_path=db_path)
    service = ImportService(history_repo=repo)

    # Initial duplicate check: should be NEW
    service.check_duplicates([result], dest_wb_path)
    assert result.duplicate_status == "NEW"
    assert result.selected_for_import is True

    # 4. Execute import
    batch_res = service.execute_import(
        destination_workbook=dest_wb_path,
        target_worksheet="GSTR1_Consolidated",
        results=[result],
    )

    assert batch_res.success is True
    assert batch_res.rows_written == 2
    assert batch_res.backup_path is not None
    assert batch_res.backup_path.exists()

    # 5. Reopen Excel workbook and verify all rows
    wb_verify = openpyxl.load_workbook(str(dest_wb_path), data_only=True)
    ws_verify = wb_verify["GSTR1_Consolidated"]

    # Verify prior existing record at row 2 is completely unchanged
    assert ws_verify.cell(row=2, column=1).value == "33ABCDE1234F1Z5"
    assert ws_verify.cell(row=2, column=2).value == "PREVIOUS TAXPAYER"
    assert ws_verify.cell(row=2, column=3).value == "2025-26"
    assert ws_verify.cell(row=2, column=4).value == "Apr-Jun"
    assert ws_verify.cell(row=2, column=5).value == "4A"
    assert float(ws_verify.cell(row=2, column=6).value) == 50000.00
    assert float(ws_verify.cell(row=2, column=7).value) == 0.00
    assert float(ws_verify.cell(row=2, column=8).value) == 2500.00
    assert float(ws_verify.cell(row=2, column=9).value) == 2500.00

    # Verify Record 1 at row 3 (Table 4A)
    assert ws_verify.cell(row=3, column=1).value == "33AAAAK2722N1ZR"
    assert ws_verify.cell(row=3, column=2).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert ws_verify.cell(row=3, column=3).value == "2026-27"
    assert ws_verify.cell(row=3, column=4).value == "Jul-Sep"
    assert ws_verify.cell(row=3, column=5).value == "4A"
    assert float(ws_verify.cell(row=3, column=6).value) == 21848.26
    assert float(ws_verify.cell(row=3, column=7).value) == 0.00
    assert float(ws_verify.cell(row=3, column=8).value) == 572.25
    assert float(ws_verify.cell(row=3, column=9).value) == 572.25

    # Verify Record 2 at row 4 (Table 7)
    assert ws_verify.cell(row=4, column=1).value == "33AAAAK2722N1ZR"
    assert ws_verify.cell(row=4, column=2).value == "KUNNAMALAI PA CO-OP BANK LTD S-6041"
    assert ws_verify.cell(row=4, column=3).value == "2026-27"
    assert ws_verify.cell(row=4, column=4).value == "Jul-Sep"
    assert ws_verify.cell(row=4, column=5).value == "7"
    assert float(ws_verify.cell(row=4, column=6).value) == 536224.87
    assert float(ws_verify.cell(row=4, column=7).value) == 0.00
    assert float(ws_verify.cell(row=4, column=8).value) == 9594.69
    assert float(ws_verify.cell(row=4, column=9).value) == 9594.69

    wb_verify.close()

    # 6. Verify duplicate protection blocks accidental re-import
    second_run_result = extract_pdf(sample_pdf_path)
    service.check_duplicates([second_run_result], dest_wb_path)

    assert second_run_result.duplicate_status == "EXACT_DUPLICATE"
    assert second_run_result.selected_for_import is False

    # Attempting import should write 0 rows
    second_batch_res = service.execute_import(
        destination_workbook=dest_wb_path,
        target_worksheet="GSTR1_Consolidated",
        results=[second_run_result],
    )
    assert second_batch_res.rows_written == 0
