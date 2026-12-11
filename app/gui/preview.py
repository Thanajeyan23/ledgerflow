"""Preview table widget displaying extracted GSTR-1 records and status badges."""

import tkinter as tk
from tkinter import ttk
from typing import Callable, List, Optional

from app.models import PDFExtractionResult


class RecordsPreviewFrame(ttk.LabelFrame):
    """Interactive preview table showing extracted records, validation flags, and selection checkboxes."""

    def __init__(self, parent: tk.Widget, on_selection_toggle: Optional[Callable[[], None]] = None):
        super().__init__(parent, text="Extracted Financial Records Preview", padding="8 8 8 8")
        self.on_selection_toggle = on_selection_toggle
        self.results: List[PDFExtractionResult] = []
        self._build_ui()

    def _build_ui(self) -> None:
        # Header / Stats Bar
        self.stats_label = ttk.Label(
            self,
            text="Selected PDFs: 0 | Valid: 0 | Validation Errors: 0 | Duplicates: 0 | Records to Write: 0",
            font=("Segoe UI", 9, "bold"),
            foreground="#1F497D",
        )
        self.stats_label.pack(anchor=tk.W, pady=(0, 6))

        # Treeview with Scrollbars
        tree_container = ttk.Frame(self)
        tree_container.pack(fill=tk.BOTH, expand=True)

        columns = (
            "import",
            "filename",
            "status",
            "gstin",
            "legal_name",
            "fin_year",
            "tax_period",
            "desc",
            "value",
            "igst",
            "cgst",
            "sgst",
        )

        self.tree = ttk.Treeview(
            tree_container,
            columns=columns,
            show="headings",
            selectmode="extended",
            height=12,
        )

        # Configure columns
        self.tree.heading("import", text="Import?")
        self.tree.heading("filename", text="Source PDF")
        self.tree.heading("status", text="Status / Diagnostic")
        self.tree.heading("gstin", text="GSTIN")
        self.tree.heading("legal_name", text="Legal name")
        self.tree.heading("fin_year", text="Financial year")
        self.tree.heading("tax_period", text="Tax period")
        self.tree.heading("desc", text="Description")
        self.tree.heading("value", text="Value (₹)")
        self.tree.heading("igst", text="Integrated Tax (₹)")
        self.tree.heading("cgst", text="Central Tax (₹)")
        self.tree.heading("sgst", text="State/UT Tax (₹)")

        self.tree.column("import", width=60, anchor=tk.CENTER)
        self.tree.column("filename", width=160, anchor=tk.W)
        self.tree.column("status", width=190, anchor=tk.W)
        self.tree.column("gstin", width=130, anchor=tk.CENTER)
        self.tree.column("legal_name", width=220, anchor=tk.W)
        self.tree.column("fin_year", width=100, anchor=tk.CENTER)
        self.tree.column("tax_period", width=90, anchor=tk.CENTER)
        self.tree.column("desc", width=80, anchor=tk.CENTER)
        self.tree.column("value", width=110, anchor=tk.E)
        self.tree.column("igst", width=110, anchor=tk.E)
        self.tree.column("cgst", width=110, anchor=tk.E)
        self.tree.column("sgst", width=110, anchor=tk.E)

        # Scrollbars
        v_scroll = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        # Style tags
        self.tree.tag_configure("valid", foreground="#006600")
        self.tree.tag_configure("error", foreground="#CC0000")
        self.tree.tag_configure("duplicate", foreground="#B8860B")
        self.tree.tag_configure("deselected", foreground="#888888")

        # Double click to toggle inclusion
        self.tree.bind("<Double-1>", self._on_double_click)

        # Bottom help
        help_label = ttk.Label(
            self,
            text="Tip: Double-click any row to toggle its inclusion (Import? YES / NO).",
            font=("Segoe UI", 8, "italic"),
            foreground="#555555",
        )
        help_label.pack(anchor=tk.W, pady=(4, 0))

    def update_data(self, results: List[PDFExtractionResult]) -> None:
        """Render the latest extraction results."""
        self.results = results
        self.tree.delete(*self.tree.get_children())

        valid_count = 0
        error_count = 0
        dup_count = 0
        records_to_write = 0

        for res in results:
            if not res.is_valid:
                error_count += 1
                import_mark = "NO"
                tag = "error"
                self.tree.insert(
                    "",
                    tk.END,
                    values=(
                        import_mark,
                        res.file_name,
                        f"ERROR: {res.error_message}",
                        res.gstin or "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                        "-",
                    ),
                    tags=(tag,),
                )
            else:
                valid_count += 1
                is_dup = res.duplicate_status in ("EXACT_DUPLICATE", "IN_BATCH_DUPLICATE")
                if is_dup:
                    dup_count += 1

                import_mark = "YES" if res.selected_for_import else "NO"
                if res.selected_for_import:
                    records_to_write += len(res.records)
                    tag = "duplicate" if is_dup else "valid"
                else:
                    tag = "deselected"

                status_text = res.status_display

                # Insert two records for valid file
                for idx, rec in enumerate(res.records):
                    file_label = res.file_name if idx == 0 else ""
                    status_label = status_text if idx == 0 else ""
                    self.tree.insert(
                        "",
                        tk.END,
                        values=(
                            import_mark,
                            file_label,
                            status_label,
                            rec.gstin,
                            rec.legal_name,
                            rec.financial_year,
                            rec.tax_period,
                            rec.description,
                            f"{rec.value:,.2f}",
                            f"{rec.integrated_tax:,.2f}",
                            f"{rec.central_tax:,.2f}",
                            f"{rec.state_ut_tax:,.2f}",
                        ),
                        tags=(tag,),
                    )

        # Update stats
        self.stats_label.config(
            text=(
                f"Selected PDFs: {len(results)} | Valid: {valid_count} | "
                f"Validation Errors: {error_count} | Duplicates: {dup_count} | "
                f"Records to Write: {records_to_write}"
            )
        )

    def _on_double_click(self, event) -> None:
        item = self.tree.identify_row(event.y)
        if not item:
            return
        row_vals = self.tree.item(item, "values")
        if not row_vals:
            return

        # Find corresponding file in self.results
        filename = row_vals[1]
        if not filename:
            # might have clicked the 2nd row of the record, look above
            prev_item = self.tree.prev(item)
            if prev_item:
                prev_vals = self.tree.item(prev_item, "values")
                filename = prev_vals[1]

        target_res = next((r for r in self.results if r.file_name == filename), None)
        if target_res and target_res.is_valid:
            target_res.selected_for_import = not target_res.selected_for_import
            self.update_data(self.results)
            if self.on_selection_toggle:
                self.on_selection_toggle()
