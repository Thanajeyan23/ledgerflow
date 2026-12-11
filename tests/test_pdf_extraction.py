"""Tests for PDF extraction and parsing rules."""

from pathlib import Path
import pytest
from app.services.pdf_extractor import extract_pdf, parse_indian_amount


def test_parse_indian_amount():
    assert parse_indian_amount("5,36,224.87") == 536224.87
    assert parse_indian_amount("21,848.26") == 21848.26
    assert parse_indian_amount("0.00") == 0.0
    assert parse_indian_amount("0") == 0.0
    assert parse_indian_amount("-0.00") == 0.0
    assert parse_indian_amount("₹ 1,500.50") == 1500.50
    assert parse_indian_amount("Rs. 25,000.00") == 25000.00

    with pytest.raises(ValueError):
        parse_indian_amount("invalid_amount")

    with pytest.raises(ValueError):
        parse_indian_amount("")


def test_sample_pdf_acceptance_extraction(sample_pdf_path):
    """End-to-end acceptance test for the reference GSTR-1 sample PDF."""
    result = extract_pdf(sample_pdf_path)

    assert result.is_valid is True
    assert result.error_message is None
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


def test_scanned_pdf_without_ocr_layer(create_synthetic_pdf):
    # PDF with empty pages
    pdf_path = create_synthetic_pdf([""], filename="scanned.pdf")
    result = extract_pdf(pdf_path)
    assert result.is_valid is False
    assert "Scanned PDF" in result.error_message or "missing" in result.error_message.lower()


def test_empty_pdf(tmp_path):
    # Zero-byte file
    empty_file = tmp_path / "empty.pdf"
    empty_file.write_bytes(b"")
    result = extract_pdf(empty_file)
    assert result.is_valid is False
    assert "Failed to open PDF document" in result.error_message


def test_corrupted_pdf(tmp_path):
    corrupt_file = tmp_path / "corrupt.pdf"
    corrupt_file.write_bytes(b"%PDF-1.4 header but totally corrupted garbage bytes")
    result = extract_pdf(corrupt_file)
    assert result.is_valid is False
    assert "Failed to open PDF document" in result.error_message


def test_missing_gstin(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "4A - Taxable outward supplies\n"
        "Total\n2\nInvoice\n1000.00\n0.00\n50.00\n50.00\n"
        "7 - Taxable supplies\n"
        "Total\n1\nNet Value\n2000.00\n0.00\n100.00\n100.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="no_gstin.pdf")
    result = extract_pdf(pdf_path)
    assert result.is_valid is False
    assert "GSTIN could not be located" in result.error_message


def test_missing_section_7(create_synthetic_pdf):
    content = (
        "GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total\n2\nInvoice\n1000.00\n0.00\n50.00\n50.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="missing_sec7.pdf")
    result = extract_pdf(pdf_path)
    assert result.is_valid is False
    assert "Section 7" in result.error_message


def test_ambiguous_multiple_totals(create_synthetic_pdf):
    content = (
        "GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total\n2\nInvoice\n1000.00\n0.00\n50.00\n50.00\n"
        "Total\n3\nInvoice\n2000.00\n0.00\n100.00\n100.00\n"
        "7 - Taxable supplies\n"
        "Total\n1\nNet Value\n3000.00\n0.00\n150.00\n150.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="ambiguous_totals.pdf")
    result = extract_pdf(pdf_path)
    assert result.is_valid is False
    assert "Ambiguous multiple 'Total' rows" in result.error_message


def test_valid_pdf_with_zeros(create_synthetic_pdf):
    content = (
        "FORM GSTR-1\n"
        "Financial year 2026-27\n"
        "Tax period Jul-Sep\n"
        "Legal name of the registered person Zero Corp Enterprises\n"
        "GSTIN 33AAAAK2722N1ZR\n"
        "4A - Taxable outward supplies\n"
        "Total\n0\nInvoice\n0.00\n0.00\n0.00\n0.00\n"
        "7 - Taxable supplies\n"
        "Total\n0\nNet Value\n0.00\n0.00\n0.00\n0.00\n"
    )
    pdf_path = create_synthetic_pdf([content], filename="zeros.pdf")
    result = extract_pdf(pdf_path)
    assert result.is_valid is True
    assert result.legal_name == "Zero Corp Enterprises"
    assert result.financial_year == "2026-27"
    assert result.tax_period == "Jul-Sep"
    assert len(result.records) == 2
    assert result.records[0].legal_name == "Zero Corp Enterprises"
    assert result.records[0].financial_year == "2026-27"
    assert result.records[0].tax_period == "Jul-Sep"
    assert result.records[0].value == 0.0
    assert result.records[0].integrated_tax == 0.0
    assert result.records[0].central_tax == 0.0
    assert result.records[0].state_ut_tax == 0.0
    assert result.records[1].value == 0.0
