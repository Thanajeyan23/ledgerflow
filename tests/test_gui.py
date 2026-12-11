"""Automated test verifying GUI widget lifecycle and destination verification."""

from pathlib import Path
import openpyxl
import pytest
from app.gui.main_window import MainWindow
from app.models import GSTR1Record, PDFExtractionResult
from app.services.excel_reader import discover_headers


def test_main_window_lifecycle():
    app = MainWindow()
    app.update()

    assert app.title().startswith("LedgerFlow")
    assert app.destination_workbook_path is None
    assert app.selected_pdf_paths == []

    # Test preview frame update
    res = PDFExtractionResult(
        file_path=Path("sample.pdf"),
        file_name="sample.pdf",
        sha256="test_hash",
        records=[
            GSTR1Record("33AAAAK2722N1ZR", "4A", 100.0, 0.0, 5.0, 5.0),
            GSTR1Record("33AAAAK2722N1ZR", "7", 200.0, 0.0, 10.0, 10.0),
        ],
        gstin="33AAAAK2722N1ZR",
        is_valid=True,
    )
    app.extraction_results = [res]
    app.preview_frame.update_data([res])
    app.update()

    # Verify rows in treeview
    items = app.preview_frame.tree.get_children()
    assert len(items) == 2  # 2 records for 1 valid file

    app.destroy()


def test_destination_sheet_inspection_flow(tmp_path):
    """Test the destination inspection step in confirm and import flow."""
    dest_wb_path = tmp_path / "New Microsoft Excel Worksheet.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.save(str(dest_wb_path))
    wb.close()

    app = MainWindow()
    app.destination_workbook_path = dest_wb_path
    app.selected_worksheet = "Sheet1"

    # Simulate destination inspection logic from MainWindow
    wb_inspect = openpyxl.load_workbook(str(app.destination_workbook_path), read_only=True)
    sheet = wb_inspect[app.selected_worksheet]
    is_empty, header_row, mapping, unmapped = discover_headers(sheet)
    wb_inspect.close()

    assert is_empty is True
    assert header_row is None

    app.destroy()
