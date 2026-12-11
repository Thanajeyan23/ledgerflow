"""Safe Excel workbook appending with backups, format styling, and verification."""

import os
import shutil
import uuid
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.worksheet import Worksheet

from app.config import CANONICAL_COLUMNS
from app.models import GSTR1Record
from app.services.excel_reader import discover_headers, is_legacy_schema, is_sheet_empty
from app.utils.logging_config import get_logger

logger = get_logger("excel_writer")


def check_file_locked(file_path: Path) -> Tuple[bool, Optional[str]]:
    """Check if the target Excel file is currently locked by another application."""
    if not file_path.exists():
        return False, None
    try:
        # Try exclusive write access
        with open(file_path, "r+b"):
            pass
        return False, None
    except PermissionError:
        return True, (
            f"The workbook '{file_path.name}' is currently open or locked by Excel. "
            "Please close Microsoft Excel and try again."
        )
    except Exception as exc:
        return True, f"Cannot access workbook '{file_path.name}': {exc}"


def create_backup_copy(file_path: Path) -> Path:
    """Create a timestamped backup of the workbook in the same directory."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_filename = f"{file_path.stem}_backup_{timestamp}{file_path.suffix}"
    backup_path = file_path.parent / backup_filename
    shutil.copy2(file_path, backup_path)
    logger.info("Created workbook backup at %s", backup_path)
    return backup_path


def apply_standard_header_styles(sheet: Worksheet, header_row: int = 1) -> None:
    """Style standard headers for an initially empty sheet."""
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for col_idx, col_name in enumerate(CANONICAL_COLUMNS, start=1):
        cell = sheet.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

        # Adjust column widths sensibly
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        if col_name == "Legal name":
            sheet.column_dimensions[col_letter].width = 32
        elif col_name in ("Integrated Tax", "Central Tax", "State/UT Tax"):
            sheet.column_dimensions[col_letter].width = 18
        elif col_name == "GSTIN":
            sheet.column_dimensions[col_letter].width = 20
        else:
            sheet.column_dimensions[col_letter].width = max(len(col_name) + 5, 16)


def get_last_data_row(sheet: Worksheet) -> int:
    """Find the highest populated row in the sheet."""
    max_row = sheet.max_row or 0
    while max_row > 0:
        row_values = [sheet.cell(row=max_row, column=c).value for c in range(1, (sheet.max_column or 1) + 1)]
        if any(v is not None and str(v).strip() != "" for v in row_values):
            return max_row
        max_row -= 1
    return 0


def verify_written_records(
    temp_path: Path,
    sheet_name: str,
    start_row: int,
    records: List[GSTR1Record],
    column_mapping: Dict[str, int],
) -> Tuple[bool, Optional[str]]:
    """Reopen the written temporary workbook and verify all appended cells."""
    wb = None
    try:
        wb = openpyxl.load_workbook(str(temp_path), read_only=True, data_only=True)
        if sheet_name not in wb.sheetnames:
            return False, f"Target worksheet '{sheet_name}' not found in saved workbook"

        sheet = wb[sheet_name]
        for i, record in enumerate(records):
            current_row = start_row + i
            for col_name in CANONICAL_COLUMNS:
                col_idx = column_mapping[col_name]
                actual_val = sheet.cell(row=current_row, column=col_idx).value
                expected_val = record.get_field_value(col_name)

                if col_name in ("Value", "Integrated Tax", "Central Tax", "State/UT Tax"):
                    # Must be float or int and approximately match
                    if actual_val is None or not isinstance(actual_val, (int, float)):
                        return False, (
                            f"Verification failed at row {current_row}, column '{col_name}': "
                            f"expected numeric {expected_val}, got {type(actual_val).__name__} ({actual_val})"
                        )
                    if abs(float(actual_val) - float(expected_val)) > 1e-4:
                        return False, (
                            f"Verification failed at row {current_row}, column '{col_name}': "
                            f"expected {expected_val}, got {actual_val}"
                        )
                else:
                    actual_str = "" if actual_val is None else str(actual_val).strip()
                    expected_str = "" if expected_val is None else str(expected_val).strip()
                    if actual_str != expected_str:
                        return False, (
                            f"Verification failed at row {current_row}, column '{col_name}': "
                            f"expected '{expected_val}', got '{actual_val}'"
                        )
        return True, None
    except Exception as exc:
        return False, f"Verification failed while checking saved workbook: {exc}"
    finally:
        if wb:
            wb.close()


def safe_append_records(
    workbook_path: Union[str, Path],
    sheet_name: str,
    records: List[GSTR1Record],
    explicit_mapping: Optional[Dict[str, int]] = None,
    explicit_header_row: Optional[int] = None,
) -> Tuple[bool, str, Optional[Path]]:
    """Safely append GSTR-1 records to the specified Excel worksheet.
    
    Execution sequence:
    1. Validates file lock and worksheet existence.
    2. Resolves header mapping (empty sheet, recognized headers, or explicit mapping).
    3. Creates timestamped backup of the original workbook.
    4. Modifies workbook in memory and writes to a temporary file.
    5. Reopens temporary file and verifies all appended rows and cell values.
    6. Atomically replaces original workbook with verified temporary file.
    7. Cleans up temporary file.
    
    Returns:
        (success: bool, message: str, backup_path: Optional[Path])
    """
    path = Path(workbook_path)
    if not path.is_file():
        return False, f"Workbook not found: {path}", None

    if not records:
        return True, "No records to append.", None

    # Step 1: Check file locks
    is_locked, lock_err = check_file_locked(path)
    if is_locked:
        return False, lock_err or "File is locked", None

    # Step 2: Open workbook and determine mapping
    try:
        wb = openpyxl.load_workbook(str(path))
    except Exception as exc:
        return False, f"Failed to load workbook: {exc}", None

    try:
        if sheet_name not in wb.sheetnames:
            return False, f"Worksheet '{sheet_name}' not found in workbook", None

        sheet = wb[sheet_name]
        is_empty = is_sheet_empty(sheet)
        final_mapping: Dict[str, int] = {}
        header_row = 1

        if is_empty:
            # Scenario B: Empty worksheet -> create canonical headers
            apply_standard_header_styles(sheet, header_row=1)
            for idx, col_name in enumerate(CANONICAL_COLUMNS, start=1):
                final_mapping[col_name] = idx
            start_data_row = 2
        else:
            if explicit_mapping:
                # Used when user mapped headers via dialog
                final_mapping = explicit_mapping
                header_row = explicit_header_row or 1
            else:
                # Scenario A: Discover headers
                empty, discovered_row, mapping, unmapped = discover_headers(sheet)
                if discovered_row is not None and not unmapped:
                    final_mapping = mapping
                    header_row = discovered_row
                elif is_legacy_schema(mapping, unmapped):
                    return False, (
                        f"Worksheet '{sheet_name}' uses legacy 6-column schema without 'Legal name', 'Financial year', 'Tax period'. "
                        "Explicit migration or column mapping is required."
                    ), None
                else:
                    return False, (
                        f"Worksheet '{sheet_name}' has existing data but missing or ambiguous headers: {unmapped}. "
                        "Manual column mapping is required."
                    ), None

            last_row = get_last_data_row(sheet)
            start_data_row = max(last_row + 1, header_row + 1)

        # Validate that all 9 canonical columns are mapped
        missing_cols = [c for c in CANONICAL_COLUMNS if c not in final_mapping]
        if missing_cols:
            return False, f"Cannot write to Excel: unmapped required columns: {missing_cols}", None

        # Step 3: Write records into worksheet
        currency_number_format = "0.00"
        align_right = Alignment(horizontal="right")
        align_center = Alignment(horizontal="center")
        align_left = Alignment(horizontal="left")

        for i, rec in enumerate(records):
            current_row = start_data_row + i
            for col_name in CANONICAL_COLUMNS:
                col_idx = final_mapping[col_name]
                val = rec.get_field_value(col_name)
                cell = sheet.cell(row=current_row, column=col_idx, value=val)

                if col_name in ("Value", "Integrated Tax", "Central Tax", "State/UT Tax"):
                    cell.number_format = currency_number_format
                    cell.alignment = align_right
                elif col_name in ("Description", "Financial year", "Tax period", "GSTIN"):
                    cell.alignment = align_center
                elif col_name == "Legal name":
                    cell.alignment = align_left

        # Step 4: Create backup of original workbook BEFORE writing temporary replacement
        backup_path = create_backup_copy(path)

        # Step 5: Save to temporary file in the destination directory
        temp_filename = f".tmp_{path.stem}_{uuid.uuid4().hex[:8]}.xlsx"
        temp_path = path.parent / temp_filename
        wb.save(str(temp_path))
        wb.close()
        wb = None

        # Step 6: Verify saved temporary workbook
        verified, verify_err = verify_written_records(
            temp_path=temp_path,
            sheet_name=sheet_name,
            start_row=start_data_row,
            records=records,
            column_mapping=final_mapping,
        )

        if not verified:
            # Clean up temp file and fail
            if temp_path.exists():
                temp_path.unlink()
            return False, f"Save verification failed: {verify_err}", backup_path

        # Step 7: Atomic file replacement
        try:
            os.replace(str(temp_path), str(path))
        except PermissionError:
            # Check if file was locked right as we attempted replacement
            return False, (
                f"Permission error replacing '{path.name}'. The file may have been opened in Excel "
                "during the import process. The backup file is preserved at: " + str(backup_path)
            ), backup_path
        except Exception as exc:
            return False, f"Failed to replace workbook atomically: {exc}", backup_path

        logger.info(
            "Successfully appended %d records to %s [%s] starting at row %d",
            len(records),
            path.name,
            sheet_name,
            start_data_row,
        )
        return True, f"Successfully appended {len(records)} records.", backup_path

    except Exception as exc:
        logger.exception("Failed during safe append to %s", path.name)
        return False, f"Excel write error: {exc}", None
    finally:
        if wb is not None:
            wb.close()


def migrate_worksheet_schema(
    workbook_path: Union[str, Path],
    sheet_name: str,
    mode: str = "extend",  # "extend" or "canonical"
) -> Tuple[bool, str, Optional[Path]]:
    """Explicitly migrate an existing worksheet using legacy 6-column schema to 9 columns.
    
    Modes:
    - 'extend': (Safe Non-Destructive Extension, Recommended)
      Appends the 3 missing columns ('Legal name', 'Financial year', 'Tax period') to the right
      of existing columns in the table (e.g. columns G, H, I).
      Guarantees zero column deletion or shifting; existing data rows are untouched.
    - 'canonical': (Upgrade to Canonical 9-Column Order)
      Inserts the 3 new columns at columns 2, 3, 4 (B, C, D) to align with canonical order.
      Historical rows receive blank values for the 3 new columns.
    
    Returns:
        (success: bool, message: str, backup_path: Optional[Path])
    """
    path = Path(workbook_path)
    if not path.is_file():
        return False, f"Workbook not found: {path}", None

    is_locked, lock_err = check_file_locked(path)
    if is_locked:
        return False, lock_err or "File is locked", None

    wb = None
    try:
        wb = openpyxl.load_workbook(str(path))
        if sheet_name not in wb.sheetnames:
            return False, f"Worksheet '{sheet_name}' not found in workbook", None

        sheet = wb[sheet_name]
        is_empty, header_row, mapping, unmapped = discover_headers(sheet)

        if is_empty:
            apply_standard_header_styles(sheet, header_row=1)
        else:
            if header_row is None:
                header_row = 1

            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
            header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            thin_border = Border(
                left=Side(style="thin", color="D9D9D9"),
                right=Side(style="thin", color="D9D9D9"),
                top=Side(style="thin", color="D9D9D9"),
                bottom=Side(style="thin", color="D9D9D9"),
            )

            new_cols = ["Legal name", "Financial year", "Tax period"]

            if mode == "extend":
                # Find current max column in use
                current_max_col = sheet.max_column or 6
                # Place new headers at current_max_col + 1, + 2, + 3
                for offset, col_name in enumerate(new_cols, start=1):
                    target_col = current_max_col + offset
                    cell = sheet.cell(row=header_row, column=target_col, value=col_name)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = header_align
                    cell.border = thin_border
                    col_letter = openpyxl.utils.get_column_letter(target_col)
                    sheet.column_dimensions[col_letter].width = 32 if col_name == "Legal name" else 18

            elif mode == "canonical":
                # In canonical mode, insert 3 columns starting at column 2 (B, C, D)
                sheet.insert_cols(idx=2, amount=3)
                for offset, col_name in enumerate(new_cols):
                    target_col = 2 + offset
                    cell = sheet.cell(row=header_row, column=target_col, value=col_name)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = header_align
                    cell.border = thin_border
                    col_letter = openpyxl.utils.get_column_letter(target_col)
                    sheet.column_dimensions[col_letter].width = 32 if col_name == "Legal name" else 18
            else:
                return False, f"Unknown migration mode '{mode}'", None

        # Backup original workbook
        backup_path = create_backup_copy(path)

        # Save to temporary workbook
        temp_filename = f".tmp_{path.stem}_{uuid.uuid4().hex[:8]}.xlsx"
        temp_path = path.parent / temp_filename
        wb.save(str(temp_path))
        wb.close()
        wb = None

        # Verify new headers exist in temporary file
        wb_check = openpyxl.load_workbook(str(temp_path), read_only=True)
        sheet_check = wb_check[sheet_name]
        _, _, verify_mapping, verify_unmapped = discover_headers(sheet_check)
        wb_check.close()

        if verify_unmapped:
            if temp_path.exists():
                temp_path.unlink()
            return False, f"Migration verification failed: columns {verify_unmapped} still unmapped", backup_path

        # Atomic replacement
        os.replace(str(temp_path), str(path))
        logger.info("Successfully migrated worksheet '%s' in %s using mode '%s'", sheet_name, path.name, mode)
        return True, f"Successfully migrated worksheet '{sheet_name}' ({mode} mode).", backup_path

    except Exception as exc:
        logger.exception("Error migrating worksheet %s in %s", sheet_name, path.name)
        return False, f"Migration failed: {exc}", None
    finally:
        if wb:
            wb.close()
