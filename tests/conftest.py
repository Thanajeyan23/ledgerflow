"""Shared fixtures and test helpers for GST PDF-to-Excel tests."""

from pathlib import Path
import fitz
import pytest

FIXTURES_DIR = Path(__file__).parent / "fixtures"
SAMPLE_PDF_PATH = FIXTURES_DIR / "KUNNAMALAI-GSTR1_33AAAAK2722N1ZR_092026.pdf"
KATTANACHAMPATTY_PDF_PATH = FIXTURES_DIR / "KATTANACHAMPATTY GSTR1_33ABLAS8536L1ZU_092026.pdf"


@pytest.fixture
def sample_pdf_path() -> Path:
    if not SAMPLE_PDF_PATH.is_file():
        pytest.skip(f"Local sample PDF fixture not present: {SAMPLE_PDF_PATH.name}")
    return SAMPLE_PDF_PATH


@pytest.fixture
def kattanachampatty_pdf_path() -> Path:
    if not KATTANACHAMPATTY_PDF_PATH.is_file():
        pytest.skip(f"Local sample PDF fixture not present: {KATTANACHAMPATTY_PDF_PATH.name}")
    return KATTANACHAMPATTY_PDF_PATH


@pytest.fixture
def create_synthetic_pdf(tmp_path):
    """Factory fixture to generate synthetic PDFs for negative and edge testing."""
    def _create(
        pages_content: list,
        filename: str = "synthetic.pdf",
    ) -> Path:
        target_path = tmp_path / filename
        doc = fitz.open()
        for page_text in pages_content:
            page = doc.new_page(width=595, height=842)
            if page_text:
                page.insert_text((50, 50), page_text, fontsize=10)
        doc.save(str(target_path))
        doc.close()
        return target_path

    return _create
