"""Data models for GST PDF-to-Excel automation."""

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


@dataclass
class GSTR1Record:
    """Represents one of the two extracted summary rows from a GSTR-1 return."""
    gstin: str
    description: str  # Must be '4A' or '7'
    value: float
    integrated_tax: float
    central_tax: float
    state_ut_tax: float
    source_file: str = ""
    legal_name: str = ""
    financial_year: str = ""
    tax_period: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "GSTIN": self.gstin,
            "Legal name": self.legal_name,
            "Financial year": self.financial_year,
            "Tax period": self.tax_period,
            "Description": self.description,
            "Value": self.value,
            "Integrated Tax": self.integrated_tax,
            "Central Tax": self.central_tax,
            "State/UT Tax": self.state_ut_tax,
            "Source File": self.source_file,
        }

    def get_field_value(self, canonical_name: str) -> Any:
        mapping = {
            "GSTIN": self.gstin,
            "Legal name": self.legal_name,
            "Financial year": self.financial_year,
            "Tax period": self.tax_period,
            "Description": self.description,
            "Value": self.value,
            "Integrated Tax": self.integrated_tax,
            "Central Tax": self.central_tax,
            "State/UT Tax": self.state_ut_tax,
        }
        return mapping.get(canonical_name)


@dataclass
class PDFExtractionResult:
    """Holds parsing results and validation state for an individual PDF file."""
    file_path: Path
    file_name: str
    sha256: str = ""
    records: List[GSTR1Record] = field(default_factory=list)
    gstin: Optional[str] = None
    legal_name: Optional[str] = None
    financial_year: Optional[str] = None
    tax_period: Optional[str] = None
    is_valid: bool = False
    error_message: Optional[str] = None
    duplicate_status: str = "NEW"  # NEW, EXACT_DUPLICATE, CROSS_WORKBOOK_DUPLICATE, IN_BATCH_DUPLICATE
    selected_for_import: bool = True

    @property
    def status_display(self) -> str:
        if not self.is_valid:
            return f"Validation Error: {self.error_message}"
        if self.duplicate_status == "EXACT_DUPLICATE":
            return "Duplicate (Already imported to target workbook)"
        if self.duplicate_status == "CROSS_WORKBOOK_DUPLICATE":
            return "Warning: Imported previously into different workbook"
        if self.duplicate_status == "IN_BATCH_DUPLICATE":
            return "Duplicate: Repeated file within current batch"
        return "Valid"


@dataclass
class HistoryRecord:
    """Database representation of an imported PDF record."""
    id: Optional[int]
    batch_id: str
    pdf_sha256: str
    original_filename: str
    destination_workbook: str  # Normalized path
    target_worksheet: str
    import_timestamp: str
    rows_appended: int
    status: str  # SUCCESS, FAILED, PENDING
    error_message: Optional[str] = None


@dataclass
class ImportBatchResult:
    """Summary report after executing an Excel import operation."""
    batch_id: str
    destination_path: Path
    worksheet_name: str
    total_files: int
    valid_files: int
    imported_files: List[str] = field(default_factory=list)
    duplicate_files: List[str] = field(default_factory=list)
    failed_files: List[Tuple[str, str]] = field(default_factory=list)  # (filename, reason)
    rows_written: int = 0
    backup_path: Optional[Path] = None
    timestamp: datetime = field(default_factory=datetime.now)
    success: bool = False
    error_message: Optional[str] = None
