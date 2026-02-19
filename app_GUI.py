# app_GUI.py
import threading
import traceback
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd

# Import your business logic (core.py must be in the same folder)
import core  # contains sheetAnalysis, append_month_to_master_simple, update_all_from_source, SHEET_COUNTRY_MAP


# -------- Utility: Validate month format --------
def is_valid_month_label(label: str) -> bool:
    label = label.strip()
    for fmt in ("%b %Y", "%B %Y"):  # "Mar 2026" or "March 2026"
        try:
            datetime.strptime(label, fmt)
            return True
        except ValueError:
            continue
    return False


class UpdaterGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("George's Updater")
        self.geometry("700x450")
        self.resizable(False, False)

        # Variables
        self.master_path_var = tk.StringVar()
        self.source_path_var = tk.StringVar()
        self.month_var = tk.StringVar(value="Mar 2026")
        self.fy_col_var = tk.StringVar(value="FY26")

        # Build UI
        self._build_form()
        self._build_log()
        self._build_actions()

    def _build_form(self):
        pad = {'padx': 10, 'pady': 6}
        frm = ttk.Frame(self)
        frm.pack(fill="x", **pad)

        # Master file
        ttk.Label(frm, text="Master file (.xlsx):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.master_path_var, width=60).grid(row=0, column=1, sticky="we", padx=(6, 6))
        ttk.Button(frm, text="Browse...", command=self._pick_master).grid(row=0, column=2)

        # Source file
        ttk.Label(frm, text="Source file (.xlsx):").grid(row=1, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.source_path_var, width=60).grid(row=1, column=1, sticky="we", padx=(6, 6))
        ttk.Button(frm, text="Browse...", command=self._pick_source).grid(row=1, column=2)

        # Month + FY column
        ttk.Label(frm, text="Month label (e.g., Mar 2026):").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.month_var, width=20).grid(row=2, column=1, sticky="w", padx=(6, 6))

        

        # Sheet-country mapping (read-only info)
        mapping_text = ", ".join([f"{s}:{c}" for s, c in core.SHEET_COUNTRY_MAP.items()])
        ttk.Label(frm, text=f"Sheet→Country: {mapping_text}").grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))

        frm.columnconfigure(1, weight=1)

    def _build_log(self):
        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, padx=10, pady=(0, 6))
        ttk.Label(frm, text="Log:").pack(anchor="w")
        self.log_text = tk.Text(frm, height=14, wrap="word", state="disabled")
        self.log_text.pack(fill="both", expand=True)
        self._log("Ready.")

    def _build_actions(self):
        frm = ttk.Frame(self)
        frm.pack(fill="x", padx=10, pady=(0, 10))

        self.run_btn = ttk.Button(frm, text="Run Update", command=self._on_run)
        self.run_btn.pack(side="left")

        ttk.Button(frm, text="Quit", command=self.destroy).pack(side="right")

    # ----- Logging -----
    def _log(self, msg: str):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    # ----- File pickers -----
    def _pick_master(self):
        path = filedialog.askopenfilename(
            title="Select Master.xlsx",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xltx *.xltm"), ("All files", "*.*")]
        )
        if path:
            self.master_path_var.set(path)

    def _pick_source(self):
        path = filedialog.askopenfilename(
            title="Select Source.xlsx",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xltx *.xltm"), ("All files", "*.*")]
        )
        if path:
            self.source_path_var.set(path)

    # ----- Run -----
    def _on_run(self):
        master_path = self.master_path_var.get().strip()
        source_path = self.source_path_var.get().strip()
        month_label = self.month_var.get().strip()
        fy_col = self.fy_col_var.get().strip() or "FY26"

        # Validation
        if not master_path:
            messagebox.showwarning("Missing", "Please select the Master file.")
            return
        if not source_path:
            messagebox.showwarning("Missing", "Please select the Source file.")
            return
        if not is_valid_month_label(month_label):
            messagebox.showwarning("Invalid Month", "Please enter a valid month label, e.g., 'Mar 2026' or 'March 2026'.")
            return

        # Disable run button while processing
        self.run_btn.config(state="disabled")
        self._log(f"Starting update → Master: {master_path}, Source: {source_path}, Month: {month_label}, FY: {fy_col}")

        # Run in background thread to keep UI responsive
        t = threading.Thread(target=self._run_update, args=(master_path, source_path, month_label, fy_col), daemon=True)
        t.start()

    def _run_update(self, master_path, source_path, month_label, fy_col):
        try:
            # Probe that master is readable and expected sheets exist
            with pd.ExcelFile(master_path, engine="openpyxl") as xls:
                missing = [s for s in core.SHEET_COUNTRY_MAP.keys() if s not in xls.sheet_names]
                if missing:
                    self._log(f"ERROR: Missing expected sheets in Master: {missing}")
                    self._enable_run()
                    messagebox.showerror("Missing Sheets", f"Master is missing sheets: {missing}")
                    return

            self._log("Updating sheets...")
            results = core.update_all_from_source(
                output_path=master_path,
                file_path=source_path,
                month_label=month_label,
                sheet_country_map=core.SHEET_COUNTRY_MAP,
                fy_col=fy_col
            )

            # Summarize
            for sheet, df in results.items():
                ncols = df.shape[1]
                self._log(f" ✓ {sheet} updated (columns: {ncols})")

            self._log("Done. Saved changes to Master.")
            messagebox.showinfo("Success", "Update completed successfully.")

        except Exception as e:
            self._log("ERROR occurred:")
            self._log(str(e))
            self._log(traceback.format_exc())
            messagebox.showerror("Error", f"An error occurred:\n{e}")
        finally:
            self._enable_run()

    def _enable_run(self):
        self.run_btn.config(state="normal")


if __name__ == "__main__":
    # Helpful debug prints if you need them:
    # print("Creating UpdaterGUI()...")
    app = UpdaterGUI()
    # print("Entering mainloop()...")
    app.mainloop()