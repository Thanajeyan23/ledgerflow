"""Excel workbook inspection and header discovery service."""

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, Union

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from app.config import CANONICAL_COLUMNS, HEADER_ALIASES, LEGACY_CANONICAL_COLUMNS
from app.utils.logging_config import get_logger

logger = get_logger("excel_reader")


def normalize_header_string(raw_header: Any) -> str:
    """Normalize header string for controlled alias matching.
    
    Converts to string, lowercases, removes whitespace, currency symbols, and brackets.
    """
    if raw_header is None:
        return ""
    text = str(raw_header).strip().lower()
    # Remove currency symbols and terms
    text = re.sub(r"[₹\$\(\)\[\]\{\}\.,_\-\/\\:]", "", text)
    text = re.sub(r"\b(inr|rs|rupees)\b", "", text)
    text = re.sub(r"\s+", "", text)
    return text


def inspect_workbook(file_path: Union[str, Path]) -> Dict[str, Any]:
    """Inspect an Excel workbook for validity, extension, and worksheet names.
    
    Raises ValueError for unsupported formats (.xls, .xlsm, etc.) or corruption.
    """
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(f"Workbook not found: {path}")

    ext = path.suffix.lower()
    if ext != ".xlsx":
        if ext in (".xls", ".xlsm", ".xlsb"):
            raise ValueError(f"Unsupported Excel format '{ext}'. Only modern .xlsx workbooks are supported.")
        raise ValueError(f"Invalid file extension '{ext}'. Please select a .xlsx Excel file.")

    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=False)
        sheet_names = wb.sheetnames
        wb.close()
    except Exception as exc:
        raise ValueError(f"Corrupted or unreadable Excel workbook: {exc}") from exc

    return {
        "file_path": path,
        "sheet_names": sheet_names,
    }


def is_sheet_empty(sheet: Worksheet) -> bool:
    """Determine whether a worksheet has any non-empty cells."""
    for row in sheet.iter_rows(values_only=True):
        if any(cell is not None and str(cell).strip() != "" for cell in row):
            return False
    return True


def discover_headers(
    sheet: Worksheet, max_rows_to_scan: int = 10
) -> Tuple[bool, Optional[int], Dict[str, int], List[str]]:
    """Scan the initial rows of a worksheet to locate canonical headers via controlled aliases.
    
    Returns:
        is_empty: bool (True if sheet has no content)
        header_row: Optional[int] (1-based row index where headers were identified)
        mapping: Dict[str, int] (canonical name -> 1-based column index)
        unmapped_columns: List[str] (canonical column names not found in the header row)
    """
    if is_sheet_empty(sheet):
        return True, None, {}, list(CANONICAL_COLUMNS)

    # Inverted alias lookup: normalized alias -> canonical column name
    alias_to_canonical: Dict[str, str] = {}
    for canonical, aliases in HEADER_ALIASES.items():
        # also include normalized canonical name
        alias_to_canonical[normalize_header_string(canonical)] = canonical
        for a in aliases:
            alias_to_canonical[normalize_header_string(a)] = canonical

    best_row: Optional[int] = None
    best_mapping: Dict[str, int] = {}
    best_unmapped: List[str] = list(CANONICAL_COLUMNS)
    max_matched_count = 0

    scan_limit = min(max_rows_to_scan, sheet.max_row or 1)

    for row_idx in range(1, scan_limit + 1):
        row_cells = [sheet.cell(row=row_idx, column=col_idx).value for col_idx in range(1, (sheet.max_column or 1) + 1)]
        current_mapping: Dict[str, int] = {}
        matched_canonical: Set[str] = set()

        for col_idx, cell_value in enumerate(row_cells, start=1):
            if cell_value is None:
                continue
            normalized = normalize_header_string(cell_value)
            if not normalized:
                continue

            if normalized in alias_to_canonical:
                canonical_name = alias_to_canonical[normalized]
                # Avoid collision if two columns map to same canonical name
                if canonical_name not in matched_canonical:
                    current_mapping[canonical_name] = col_idx
                    matched_canonical.add(canonical_name)

        if len(matched_canonical) > max_matched_count:
            max_matched_count = len(matched_canonical)
            best_row = row_idx
            best_mapping = current_mapping
            best_unmapped = [col for col in CANONICAL_COLUMNS if col not in matched_canonical]

        # If all 6 canonical columns are found in this row, we can stop immediately
        if max_matched_count == len(CANONICAL_COLUMNS):
            break

    # If at least 3 canonical columns (or all) were matched, consider it the recognized header row
    if max_matched_count >= 3:
        return False, best_row, best_mapping, best_unmapped

    # Non-empty sheet without recognizable headers
    return False, None, {}, list(CANONICAL_COLUMNS)


def is_legacy_schema(mapping: Dict[str, int], unmapped: List[str]) -> bool:
    """Check if the discovered headers match the legacy 6-column schema.
    
    A worksheet is considered legacy if all 6 legacy canonical columns are mapped,
    and all 3 new canonical columns ('Legal name', 'Financial year', 'Tax period') are unmapped.
    """
    has_all_legacy = all(col in mapping for col in LEGACY_CANONICAL_COLUMNS)
    missing_only_new = set(unmapped) == {"Legal name", "Financial year", "Tax period"}
    return has_all_legacy and missing_only_new
