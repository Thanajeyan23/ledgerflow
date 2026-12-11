"""Main application window for GST PDF-to-Excel desktop automation."""

import os
import subprocess
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional

import openpyxl

from app.config import APP_TITLE, APP_VERSION
from app.gui.column_mapping import ColumnMappingDialog
from app.gui.legacy_migration import LegacyMigrationDialog
from app.gui.preview import RecordsPreviewFrame
from app.models import ImportBatchResult, PDFExtractionResult
from app.repositories.history_repository import HistoryRepository
from app.services.excel_reader import discover_headers, inspect_workbook, is_legacy_schema
from app.services.excel_writer import migrate_worksheet_schema
from app.services.import_service import ImportService
from app.services.recovery_service import RecoveryService
from app.utils.logging_config import get_logger
from app.utils.path_utils import get_logs_dir

logger = get_logger("main_window")


class MainWindow(tk.Tk):
    """Native Windows desktop interface for GSTR-1 PDF to Excel automation."""

    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} (v{APP_VERSION})")
        self.geometry("1100x780")
        self.minsize(950, 680)

        # Service initialization
        self.history_repo = HistoryRepository()
        self.import_service = ImportService(history_repo=self.history_repo)
        self.recovery_service = RecoveryService(history_repo=self.history_repo)

        # Application state
        self.selected_pdf_paths: List[Path] = []
        self.destination_workbook_path: Optional[Path] = None
        self.selected_worksheet: Optional[str] = None
        self.extraction_results: List[PDFExtractionResult] = []
        self.is_processing: bool = False

        self._configure_styles()
        self._build_ui()
        self._check_startup_recovery()

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("vista")  # Native Windows look & feel
        except Exception:
            pass

        style.configure("Header.TLabel", font=("Segoe UI", 13, "bold"), foreground="#1F497D")
        style.configure("Subheader.TLabel", font=("Segoe UI", 9), foreground="#555555")
        style.configure("Accent.TButton", font=("Segoe UI", 9, "bold"))
        style.configure("Status.TLabel", font=("Segoe UI", 9))

    def _build_ui(self) -> None:
        main_container = ttk.Frame(self, padding="12 12 12 12")
        main_container.pack(fill=tk.BOTH, expand=True)

        # Top Bar: Title & Log Viewer
        top_bar = ttk.Frame(main_container)
        top_bar.pack(fill=tk.X, pady=(0, 10))

        title_frame = ttk.Frame(top_bar)
        title_frame.pack(side=tk.LEFT)
        ttk.Label(title_frame, text=APP_TITLE, style="Header.TLabel").pack(anchor=tk.W)
        ttk.Label(
            title_frame,
            text="Extract B2B (4A) and B2C (7) returns from GSTR-1 PDFs and append safely to Excel",
            style="Subheader.TLabel",
        ).pack(anchor=tk.W)

        log_btn = ttk.Button(top_bar, text="View Application Logs", command=self._open_logs_directory)
        log_btn.pack(side=tk.RIGHT)

        # Paned or Two-section layout
        config_frame = ttk.Frame(main_container)
        config_frame.pack(fill=tk.X, pady=(0, 10))

        # --- Section 1: Destination Selection ---
        dest_group = ttk.LabelFrame(config_frame, text="1. Destination Excel Workbook (.xlsx)", padding="10 8 10 8")
        dest_group.pack(fill=tk.X, pady=(0, 8))

        dest_row1 = ttk.Frame(dest_group)
        dest_row1.pack(fill=tk.X, pady=(0, 5))

        self.dest_entry = ttk.Entry(dest_row1)
        self.dest_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        self.dest_entry.config(state="readonly")

        browse_dest_btn = ttk.Button(dest_row1, text="Browse Workbook...", command=self._browse_destination_workbook)
        browse_dest_btn.pack(side=tk.LEFT)

        dest_row2 = ttk.Frame(dest_group)
        dest_row2.pack(fill=tk.X)

        ttk.Label(dest_row2, text="Target Worksheet:").pack(side=tk.LEFT, padx=(0, 8))
        self.sheet_combo = ttk.Combobox(dest_row2, state="readonly", width=30)
        self.sheet_combo.pack(side=tk.LEFT, padx=(0, 15))
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_worksheet_changed)

        self.dest_status_label = ttk.Label(dest_row2, text="No workbook selected", style="Status.TLabel", foreground="#666666")
        self.dest_status_label.pack(side=tk.LEFT)

        # --- Section 2: PDF Selection ---
        pdf_group = ttk.LabelFrame(config_frame, text="2. Source GSTR-1 PDF Returns", padding="10 8 10 8")
        pdf_group.pack(fill=tk.X, pady=(0, 8))

        btn_bar = ttk.Frame(pdf_group)
        btn_bar.pack(fill=tk.X, pady=(0, 5))

        add_pdf_btn = ttk.Button(btn_bar, text="Select PDFs...", command=self._browse_pdfs)
        add_pdf_btn.pack(side=tk.LEFT, padx=(0, 6))

        remove_pdf_btn = ttk.Button(btn_bar, text="Remove Selected", command=self._remove_selected_pdfs)
        remove_pdf_btn.pack(side=tk.LEFT, padx=(0, 6))

        clear_pdf_btn = ttk.Button(btn_bar, text="Clear All", command=self._clear_all_pdfs)
        clear_pdf_btn.pack(side=tk.LEFT)

        self.pdf_count_label = ttk.Label(btn_bar, text="0 PDFs selected", font=("Segoe UI", 9, "bold"))
        self.pdf_count_label.pack(side=tk.RIGHT)

        # PDF list box
        list_container = ttk.Frame(pdf_group)
        list_container.pack(fill=tk.X)

        self.pdf_listbox = tk.Listbox(list_container, height=4, selectmode=tk.EXTENDED)
        pdf_scroll = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.pdf_listbox.yview)
        self.pdf_listbox.configure(yscrollcommand=pdf_scroll.set)

        self.pdf_listbox.pack(side=tk.LEFT, fill=tk.X, expand=True)
        pdf_scroll.pack(side=tk.LEFT, fill=tk.Y)

        # --- Section 3: Process & Progress Controls ---
        action_bar = ttk.Frame(main_container)
        action_bar.pack(fill=tk.X, pady=(0, 8))

        self.extract_btn = ttk.Button(
            action_bar,
            text="Extract & Validate PDFs",
            style="Accent.TButton",
            command=self._start_batch_extraction,
        )
        self.extract_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.progress_bar = ttk.Progressbar(action_bar, mode="determinate")
        self.progress_bar.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        self.status_msg_label = ttk.Label(action_bar, text="Ready", width=35, anchor=tk.W)
        self.status_msg_label.pack(side=tk.LEFT)

        # --- Section 4: Records Preview Component ---
        self.preview_frame = RecordsPreviewFrame(main_container, on_selection_toggle=self._on_preview_toggled)
        self.preview_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # --- Section 5: Commit Action Bar ---
        bottom_bar = ttk.Frame(main_container)
        bottom_bar.pack(fill=tk.X)

        self.commit_btn = ttk.Button(
            bottom_bar,
            text="Confirm and Append to Excel",
            style="Accent.TButton",
            command=self._confirm_and_commit_import,
            state="disabled",
        )
        self.commit_btn.pack(side=tk.RIGHT)

        self.commit_summary_label = ttk.Label(
            bottom_bar,
            text="Extract and review records before appending.",
            font=("Segoe UI", 9, "italic"),
        )
        self.commit_summary_label.pack(side=tk.RIGHT, padx=(0, 15))

    def _check_startup_recovery(self) -> None:
        """Check for in-flight transactions from prior crashes on startup."""
        unresolved = self.recovery_service.check_and_reconcile_crashes()
        if unresolved:
            msg = (
                f"Attention: Detected {len(unresolved)} incomplete transaction(s) from a previous session.\n\n"
                f"Batch ID: {unresolved[0]['batch_id']}\n"
                f"Destination: {unresolved[0]['destination_workbook']}\n\n"
                "A timestamped backup was saved prior to writing. Please review your destination workbook."
            )
            messagebox.showwarning("Incomplete Transaction Detected", msg, parent=self)

    def _open_logs_directory(self) -> None:
        """Open the Windows folder containing diagnostic logs."""
        logs_dir = get_logs_dir()
        try:
            if os.name == "nt":
                os.startfile(str(logs_dir))
            else:
                subprocess.Popen(["xdg-open", str(logs_dir)])
        except Exception as exc:
            messagebox.showinfo("Logs Directory", f"Logs are stored at:\n{logs_dir}\n\n(Error opening folder: {exc})", parent=self)

    def _browse_destination_workbook(self) -> None:
        """Prompt user to select a destination .xlsx Excel workbook."""
        file_path = filedialog.askopenfilename(
            title="Select Destination Excel Workbook (.xlsx)",
            filetypes=[("Excel Workbooks (*.xlsx)", "*.xlsx")],
            parent=self,
        )
        if not file_path:
            return

        path = Path(file_path)
        try:
            info = inspect_workbook(path)
            self.destination_workbook_path = path
            self.dest_entry.config(state="normal")
            self.dest_entry.delete(0, tk.END)
            self.dest_entry.insert(0, str(path))
            self.dest_entry.config(state="readonly")

            # Update sheet dropdown
            sheet_names = info["sheet_names"]
            self.sheet_combo["values"] = sheet_names
            if sheet_names:
                self.sheet_combo.current(0)
                self.selected_worksheet = sheet_names[0]
                self.dest_status_label.config(
                    text=f"Selected '{self.selected_worksheet}' ({len(sheet_names)} sheets)",
                    foreground="#006600",
                )

            # Re-evaluate duplicates if extraction was already done
            if self.extraction_results:
                self.import_service.check_duplicates(self.extraction_results, self.destination_workbook_path)
                self.preview_frame.update_data(self.extraction_results)
                self._update_commit_button_state()

        except Exception as exc:
            messagebox.showerror("Invalid Workbook", f"Could not inspect workbook:\n{exc}", parent=self)

    def _on_worksheet_changed(self, event=None) -> None:
        self.selected_worksheet = self.sheet_combo.get()
        self.dest_status_label.config(text=f"Selected '{self.selected_worksheet}'", foreground="#006600")

    def _browse_pdfs(self) -> None:
        """Add multiple GSTR-1 PDF returns to the batch."""
        files = filedialog.askopenfilenames(
            title="Select GSTR-1 PDF Files",
            filetypes=[("PDF Documents (*.pdf)", "*.pdf")],
            parent=self,
        )
        if not files:
            return

        added_count = 0
        existing_str_paths = {str(p) for p in self.selected_pdf_paths}

        for f in files:
            p = Path(f)
            if str(p) not in existing_str_paths:
                self.selected_pdf_paths.append(p)
                self.pdf_listbox.insert(tk.END, f"{p.name} ({p.parent})")
                existing_str_paths.add(str(p))
                added_count += 1

        self.pdf_count_label.config(text=f"{len(self.selected_pdf_paths)} PDFs selected")
        if added_count > 0:
            self.commit_btn.config(state="disabled")

    def _remove_selected_pdfs(self) -> None:
        selected_indices = list(self.pdf_listbox.curselection())
        if not selected_indices:
            return

        for idx in reversed(selected_indices):
            del self.selected_pdf_paths[idx]
            self.pdf_listbox.delete(idx)

        self.pdf_count_label.config(text=f"{len(self.selected_pdf_paths)} PDFs selected")
        self.commit_btn.config(state="disabled")

    def _clear_all_pdfs(self) -> None:
        self.selected_pdf_paths.clear()
        self.pdf_listbox.delete(0, tk.END)
        self.extraction_results.clear()
        self.preview_frame.update_data([])
        self.pdf_count_label.config(text="0 PDFs selected")
        self.commit_btn.config(state="disabled")

    def _start_batch_extraction(self) -> None:
        if not self.selected_pdf_paths:
            messagebox.showwarning("No PDFs", "Please select at least one GSTR-1 PDF file.", parent=self)
            return

        if self.is_processing:
            return

        self.is_processing = True
        self.extract_btn.config(state="disabled")
        self.commit_btn.config(state="disabled")
        self.progress_bar["maximum"] = len(self.selected_pdf_paths)
        self.progress_bar["value"] = 0

        # Background worker thread
        threading.Thread(target=self._worker_batch_extraction, daemon=True).start()

    def _worker_batch_extraction(self) -> None:
        try:
            def on_progress(idx: int, total: int, msg: str):
                self.after(0, self._update_extraction_progress, idx, total, msg)

            results = self.import_service.extract_batch(self.selected_pdf_paths, on_progress)

            # If destination workbook is chosen, evaluate duplicates
            if self.destination_workbook_path:
                self.import_service.check_duplicates(results, self.destination_workbook_path)

            self.after(0, self._on_extraction_complete, results)
        except Exception as exc:
            logger.exception("Error during batch extraction thread")
            self.after(0, self._on_extraction_error, str(exc))

    def _update_extraction_progress(self, idx: int, total: int, msg: str) -> None:
        self.progress_bar["value"] = idx
        self.status_msg_label.config(text=f"{idx}/{total}: {msg[:25]}")

    def _on_extraction_complete(self, results: List[PDFExtractionResult]) -> None:
        self.is_processing = False
        self.extract_btn.config(state="normal")
        self.extraction_results = results
        self.preview_frame.update_data(results)

        valid_count = sum(1 for r in results if r.is_valid)
        err_count = len(results) - valid_count
        self.status_msg_label.config(text=f"Extraction done ({valid_count} valid, {err_count} errors)")
        self._update_commit_button_state()

    def _on_extraction_error(self, err_msg: str) -> None:
        self.is_processing = False
        self.extract_btn.config(state="normal")
        self.status_msg_label.config(text="Extraction failed")
        messagebox.showerror("Extraction Error", f"An error occurred during extraction:\n{err_msg}", parent=self)

    def _on_preview_toggled(self) -> None:
        self._update_commit_button_state()

    def _update_commit_button_state(self) -> None:
        to_import = [r for r in self.extraction_results if r.is_valid and r.selected_for_import]
        records_count = sum(len(r.records) for r in to_import)

        if to_import and self.destination_workbook_path and self.selected_worksheet:
            self.commit_btn.config(state="normal")
            self.commit_summary_label.config(
                text=f"Ready to append {records_count} record(s) from {len(to_import)} PDF(s) to '{self.selected_worksheet}'."
            )
        else:
            self.commit_btn.config(state="disabled")
            if not self.destination_workbook_path:
                self.commit_summary_label.config(text="Please select destination workbook above.")
            elif not to_import:
                self.commit_summary_label.config(text="No valid records selected for import.")

    def _confirm_and_commit_import(self) -> None:
        if not self.destination_workbook_path or not self.selected_worksheet:
            messagebox.showwarning("Missing Destination", "Please select a destination Excel workbook and worksheet.", parent=self)
            return

        to_import = [r for r in self.extraction_results if r.is_valid and r.selected_for_import]
        if not to_import:
            messagebox.showwarning("No Records", "No valid records are selected for import.", parent=self)
            return

        records_count = sum(len(r.records) for r in to_import)

        # Confirm dialog
        confirm = messagebox.askyesno(
            "Confirm Excel Import",
            f"You are about to append {records_count} financial record(s) from {len(to_import)} PDF(s) "
            f"into worksheet '{self.selected_worksheet}' in:\n{self.destination_workbook_path.name}\n\n"
            "An automatic timestamped backup will be created prior to writing.\n\n"
            "Do you want to proceed?",
            parent=self,
        )
        if not confirm:
            return

        # Check headers before writing
        explicit_mapping = None
        explicit_header_row = None

        try:
            wb = openpyxl.load_workbook(str(self.destination_workbook_path), read_only=True)
            sheet = wb[self.selected_worksheet]
            is_empty, header_row, mapping, unmapped = discover_headers(sheet)
            wb.close()

            if not is_empty and (header_row is None or unmapped):
                if is_legacy_schema(mapping, unmapped):
                    # Legacy 6-column sheet detected -> offer safe migration choices
                    mig_dlg = LegacyMigrationDialog(self, worksheet_name=self.selected_worksheet)
                    self.wait_window(mig_dlg)
                    if not mig_dlg.confirmed or not mig_dlg.action:
                        return

                    if mig_dlg.action in ("extend", "canonical"):
                        mig_success, mig_msg, mig_backup = migrate_worksheet_schema(
                            workbook_path=self.destination_workbook_path,
                            sheet_name=self.selected_worksheet,
                            mode=mig_dlg.action,
                        )
                        if not mig_success:
                            messagebox.showerror("Migration Failed", f"Could not migrate worksheet schema:\n{mig_msg}", parent=self)
                            return
                        messagebox.showinfo("Worksheet Migrated", f"{mig_msg}\n\nBackup created at:\n{mig_backup}", parent=self)
                    elif mig_dlg.action == "manual":
                        dlg = ColumnMappingDialog(
                            self,
                            workbook_path=str(self.destination_workbook_path),
                            worksheet_name=self.selected_worksheet,
                        )
                        self.wait_window(dlg)
                        if not dlg.confirmed:
                            return
                        explicit_mapping = dlg.mapping_result
                        explicit_header_row = dlg.header_row_result
                else:
                    # Scenario C: Trigger mapping dialog for unrecognized headers
                    dlg = ColumnMappingDialog(
                        self,
                        workbook_path=str(self.destination_workbook_path),
                        worksheet_name=self.selected_worksheet,
                    )
                    self.wait_window(dlg)
                    if not dlg.confirmed:
                        return
                    explicit_mapping = dlg.mapping_result
                    explicit_header_row = dlg.header_row_result

        except Exception as exc:
            messagebox.showerror("Error Inspecting Destination", f"Could not verify destination sheet:\n{exc}", parent=self)
            return

        # Start commit in background thread
        self.is_processing = True
        self.commit_btn.config(state="disabled")
        self.extract_btn.config(state="disabled")
        self.status_msg_label.config(text="Writing to Excel & verifying...")

        threading.Thread(
            target=self._worker_execute_import,
            args=(explicit_mapping, explicit_header_row),
            daemon=True,
        ).start()

    def _worker_execute_import(self, explicit_mapping, explicit_header_row) -> None:
        try:
            batch_result = self.import_service.execute_import(
                destination_workbook=self.destination_workbook_path,
                target_worksheet=self.selected_worksheet,
                results=self.extraction_results,
                explicit_mapping=explicit_mapping,
                explicit_header_row=explicit_header_row,
            )
            self.after(0, self._on_import_finished, batch_result)
        except Exception as exc:
            logger.exception("Error executing import thread")
            self.after(0, self._on_import_failed, str(exc))

    def _on_import_finished(self, batch_result: ImportBatchResult) -> None:
        self.is_processing = False
        self.extract_btn.config(state="normal")
        self.status_msg_label.config(text="Import finished.")

        # Re-check duplicates to refresh preview
        if self.destination_workbook_path:
            self.import_service.check_duplicates(self.extraction_results, self.destination_workbook_path)
            self.preview_frame.update_data(self.extraction_results)
            self._update_commit_button_state()

        if batch_result.success:
            backup_str = str(batch_result.backup_path) if batch_result.backup_path else "None"
            msg = (
                "=== IMPORT COMPLETED SUCCESSFULLY ===\n\n"
                f"• Rows Written: {batch_result.rows_written}\n"
                f"• Files Imported: {len(batch_result.imported_files)}\n"
                f"• Duplicates Skipped: {len(batch_result.duplicate_files)}\n"
                f"• Target Workbook: {batch_result.destination_path.name}\n"
                f"• Target Worksheet: {batch_result.worksheet_name}\n"
                f"• Backup Created At: {backup_str}\n"
            )
            if batch_result.failed_files:
                msg += f"\nValidation Failures ({len(batch_result.failed_files)}):\n"
                for fn, reason in batch_result.failed_files[:5]:
                    msg += f"  - {fn}: {reason}\n"

            messagebox.showinfo("Import Successful", msg, parent=self)
        else:
            messagebox.showerror(
                "Import Failed",
                f"The import operation could not be completed:\n\n{batch_result.error_message}\n\n"
                f"Original workbook was preserved untouched.",
                parent=self,
            )

    def _on_import_failed(self, err_msg: str) -> None:
        self.is_processing = False
        self.extract_btn.config(state="normal")
        self.status_msg_label.config(text="Import error")
        messagebox.showerror("Import Error", f"Import failed with unexpected error:\n{err_msg}", parent=self)
