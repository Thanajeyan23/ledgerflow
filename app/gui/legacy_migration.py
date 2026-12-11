"""Modal dialog for explicit migration of legacy 6-column worksheets to the 9-column schema."""

import tkinter as tk
from tkinter import ttk
from typing import Optional


class LegacyMigrationDialog(tk.Toplevel):
    """Allows user to explicitly choose a migration path for legacy 6-column worksheets."""

    def __init__(
        self,
        parent: tk.Tk,
        worksheet_name: str,
    ):
        super().__init__(parent)
        self.title("Legacy Schema Migration - LedgerFlow")
        self.geometry("640x480")
        self.minsize(560, 420)
        self.transient(parent)
        self.grab_set()

        self.worksheet_name = worksheet_name
        self.action: Optional[str] = None  # 'extend', 'canonical', 'manual', or None
        self.confirmed = False

        self._build_ui()

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding="15 15 15 15")
        container.pack(fill=tk.BOTH, expand=True)

        header_label = ttk.Label(
            container,
            text=f"Legacy Schema Detected: '{self.worksheet_name}'",
            font=("Segoe UI", 12, "bold"),
            foreground="#1F497D",
        )
        header_label.pack(anchor=tk.W, pady=(0, 5))

        desc_label = ttk.Label(
            container,
            text=(
                f"The worksheet '{self.worksheet_name}' uses the previous 6-column format (GSTIN, Description, Value, "
                "Integrated Tax, Central Tax, State/UT Tax).\n\n"
                "The application now requires 9 columns including 'Legal name', 'Financial year', and 'Tax period'. "
                "To prevent corrupting existing data, automatic reinterpretation is blocked. "
                "Please choose how you would like to proceed:"
            ),
            wraplength=600,
            justify=tk.LEFT,
        )
        desc_label.pack(anchor=tk.W, pady=(0, 15))

        # Radio options frame
        options_frame = ttk.LabelFrame(container, text="Migration Options", padding="12 12 12 12")
        options_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        self.choice_var = tk.StringVar(value="extend")

        # Option 1: Extend
        rb1 = ttk.Radiobutton(
            options_frame,
            text="1. Safe Non-Destructive Extension (Recommended)",
            variable=self.choice_var,
            value="extend",
        )
        rb1.pack(anchor=tk.W, pady=(0, 2))
        ttk.Label(
            options_frame,
            text=(
                "    Safely appends the 3 new columns (Legal name, Financial year, Tax period) to the right "
                "of existing columns. Existing data and column positions remain 100% untouched. "
                "An automatic backup is created."
            ),
            wraplength=570,
            justify=tk.LEFT,
            foreground="#444444",
        ).pack(anchor=tk.W, pady=(0, 10))

        # Option 2: Canonical
        rb2 = ttk.Radiobutton(
            options_frame,
            text="2. Upgrade to Standard 9-Column Order",
            variable=self.choice_var,
            value="canonical",
        )
        rb2.pack(anchor=tk.W, pady=(0, 2))
        ttk.Label(
            options_frame,
            text=(
                "    Inserts the 3 new columns at columns B, C, D to match the standard canonical order: "
                "GSTIN | Legal name | Financial year | Tax period | Description | Value | ... "
                "Existing financial rows receive empty values for the new fields. An automatic backup is created."
            ),
            wraplength=570,
            justify=tk.LEFT,
            foreground="#444444",
        ).pack(anchor=tk.W, pady=(0, 10))

        # Option 3: Manual Mapping
        rb3 = ttk.Radiobutton(
            options_frame,
            text="3. Manual Column Mapping",
            variable=self.choice_var,
            value="manual",
        )
        rb3.pack(anchor=tk.W, pady=(0, 2))
        ttk.Label(
            options_frame,
            text="    Open the custom column mapping dialog to manually select column assignments.",
            wraplength=570,
            justify=tk.LEFT,
            foreground="#444444",
        ).pack(anchor=tk.W)

        # Buttons
        btn_frame = ttk.Frame(container)
        btn_frame.pack(fill=tk.X)

        cancel_btn = ttk.Button(btn_frame, text="Cancel", command=self._on_cancel)
        cancel_btn.pack(side=tk.RIGHT, padx=(10, 0))

        proceed_btn = ttk.Button(btn_frame, text="Apply Choice & Continue", command=self._on_proceed)
        proceed_btn.pack(side=tk.RIGHT)

    def _on_proceed(self) -> None:
        self.action = self.choice_var.get()
        self.confirmed = True
        self.destroy()

    def _on_cancel(self) -> None:
        self.action = None
        self.confirmed = False
        self.destroy()
