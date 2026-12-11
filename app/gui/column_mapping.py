"""Modal dialog for interactive Excel column mapping when headers cannot be auto-detected."""

import tkinter as tk
from tkinter import messagebox, ttk
from typing import Dict, List, Optional, Tuple

import openpyxl

from app.config import CANONICAL_COLUMNS


class ColumnMappingDialog(tk.Toplevel):
    """Allows user to select header row and assign canonical GST fields to Excel columns."""

    def __init__(
        self,
        parent: tk.Tk,
        workbook_path: str,
        worksheet_name: str,
    ):
        super().__init__(parent)
        self.title("Manual Column Mapping - LedgerFlow")
        self.geometry("680x680")
        self.minsize(580, 560)
        self.transient(parent)
        self.grab_set()

        self.workbook_path = workbook_path
        self.worksheet_name = worksheet_name

        self.confirmed = False
        self.mapping_result: Dict[str, int] = {}
        self.header_row_result: int = 1

        self.columns_data: List[Tuple[int, str]] = []  # (1-based index, col_letter_or_preview)

        self._read_sheet_structure()
        self._build_ui()

    def _read_sheet_structure(self) -> None:
        wb = None
        try:
            wb = openpyxl.load_workbook(self.workbook_path, read_only=True)
            sheet = wb[self.worksheet_name]
            max_cols = min(sheet.max_column or 1, 30)

            # Read first row for default column preview
            first_row_vals = [
                sheet.cell(row=1, column=c).value for c in range(1, max_cols + 1)
            ]
            self.columns_data = []
            for c in range(1, max_cols + 1):
                col_letter = openpyxl.utils.get_column_letter(c)
                preview_val = str(first_row_vals[c - 1]) if first_row_vals[c - 1] is not None else "(empty)"
                if len(preview_val) > 20:
                    preview_val = preview_val[:17] + "..."
                self.columns_data.append((c, f"Col {col_letter} ({c}) - {preview_val}"))
        except Exception as exc:
            messagebox.showerror("Error Reading Sheet", f"Failed to inspect worksheet structure:\n{exc}", parent=self)
        finally:
            if wb:
                wb.close()

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding="15 15 15 15")
        container.pack(fill=tk.BOTH, expand=True)

        header_label = ttk.Label(
            container,
            text=f"Map Columns for Worksheet: {self.worksheet_name}",
            font=("Segoe UI", 12, "bold"),
        )
        header_label.pack(anchor=tk.W, pady=(0, 5))

        desc_label = ttk.Label(
            container,
            text=(
                "The application detected existing data but could not recognize standard header names. "
                "Please specify the header row and map the required fields to the corresponding columns."
            ),
            wraplength=580,
            justify=tk.LEFT,
        )
        desc_label.pack(anchor=tk.W, pady=(0, 15))

        # Header row selection
        row_frame = ttk.Frame(container)
        row_frame.pack(fill=tk.X, pady=(0, 15))
        ttk.Label(row_frame, text="Header Row Index:").pack(side=tk.LEFT, padx=(0, 10))
        self.header_row_spin = ttk.Spinbox(row_frame, from_=1, to=20, width=5)
        self.header_row_spin.set("1")
        self.header_row_spin.pack(side=tk.LEFT)

        # Mapping form
        form_frame = ttk.LabelFrame(container, text="Required Field Mapping", padding="10 10 10 10")
        form_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        col_options = ["(Select Column)"] + [display for _, display in self.columns_data]
        self.combos: Dict[str, ttk.Combobox] = {}

        for idx, col_name in enumerate(CANONICAL_COLUMNS):
            row_f = ttk.Frame(form_frame)
            row_f.pack(fill=tk.X, pady=4)

            lbl = ttk.Label(row_f, text=f"{col_name}:", width=18, anchor=tk.W)
            lbl.pack(side=tk.LEFT, padx=(0, 10))

            cb = ttk.Combobox(row_f, values=col_options, state="readonly", width=40)
            cb.current(0)
            cb.pack(side=tk.LEFT, fill=tk.X, expand=True)
            self.combos[col_name] = cb

        # Buttons
        btn_frame = ttk.Frame(container)
        btn_frame.pack(fill=tk.X)

        cancel_btn = ttk.Button(btn_frame, text="Cancel", command=self._on_cancel)
        cancel_btn.pack(side=tk.RIGHT, padx=(10, 0))

        confirm_btn = ttk.Button(btn_frame, text="Save Mapping & Continue", command=self._on_save)
        confirm_btn.pack(side=tk.RIGHT)

    def _on_save(self) -> None:
        try:
            h_row = int(self.header_row_spin.get())
            if h_row < 1:
                raise ValueError
            self.header_row_result = h_row
        except ValueError:
            messagebox.showwarning("Invalid Row", "Please enter a valid positive integer for header row.", parent=self)
            return

        selected_mapping: Dict[str, int] = {}
        used_cols = set()

        for col_name in CANONICAL_COLUMNS:
            cb = self.combos[col_name]
            sel_idx = cb.current()
            if sel_idx <= 0:
                messagebox.showwarning(
                    "Missing Mapping",
                    f"Please map the required field '{col_name}' to a column.",
                    parent=self,
                )
                return

            # Option index 1 corresponds to self.columns_data[0]
            col_1_based = self.columns_data[sel_idx - 1][0]
            if col_1_based in used_cols:
                messagebox.showwarning(
                    "Duplicate Column Mapping",
                    f"Multiple fields are mapped to the same column index ({col_1_based}). "
                    "Each field must map to a distinct column.",
                    parent=self,
                )
                return

            used_cols.add(col_1_based)
            selected_mapping[col_name] = col_1_based

        self.mapping_result = selected_mapping
        self.confirmed = True
        self.destroy()

    def _on_cancel(self) -> None:
        self.confirmed = False
        self.destroy()
