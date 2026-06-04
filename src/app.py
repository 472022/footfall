"""
Footfall Report Generator - Main Application
Automates generation of Daily Footfall, Category/Shop-wise Footfall, and Last Swipe reports.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
import json
import shutil
from datetime import datetime
from pathlib import Path

from report_generator import ReportGenerator
from utils import load_config, save_config, get_app_data_dir

# ── App config ────────────────────────────────────────────────────────────────
APP_TITLE = "Footfall Report Generator"
APP_VERSION = "1.0.0"
CONFIG_FILE = get_app_data_dir() / "config.json"
CATEGORY_STORE = get_app_data_dir() / "category_mapping.xlsx"


class FootfallApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.geometry("780x620")
        self.resizable(False, False)
        self.configure(bg="#f0f4f8")

        self.config_data = load_config(CONFIG_FILE)
        self._raw_path = tk.StringVar(value=self.config_data.get("last_raw", ""))
        self._swipe_path = tk.StringVar(value=self.config_data.get("last_swipe", ""))
        self._output_dir = tk.StringVar(value=self.config_data.get("output_dir", str(Path.home() / "FootfallReports")))
        self._category_status = tk.StringVar()
        self._status_text = tk.StringVar(value="Ready — upload files and click Generate Reports.")
        self._progress = tk.DoubleVar(value=0.0)

        self._update_category_status()
        self._build_ui()

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg="#1a3c5e", height=64)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📊  Footfall Report Generator",
                 font=("Segoe UI", 16, "bold"), fg="white", bg="#1a3c5e",
                 pady=16).pack(side="left", padx=20)

        # Main frame
        main = tk.Frame(self, bg="#f0f4f8")
        main.pack(fill="both", expand=True, padx=24, pady=20)

        # ── Section 1: File Uploads ──────────────────────────────────────────
        self._section(main, "📁  File Upload", 0)

        self._file_row(main, row=1,
                       label="Raw Data File  (.xls / .xlsx)",
                       var=self._raw_path,
                       command=self._browse_raw,
                       tooltip="SAP attendance export — used for Daily & Category/Shop reports")

        self._file_row(main, row=2,
                       label="Last Swipe Raw File  (.xls / .xlsx)",
                       var=self._swipe_path,
                       command=self._browse_swipe,
                       tooltip="High Absentism raw export — used for Last Swipe report")

        # ── Section 2: Category Mapping ──────────────────────────────────────
        self._section(main, "🗂️  Category Mapping File", 3)

        cat_frame = tk.Frame(main, bg="#f0f4f8")
        cat_frame.grid(row=4, column=0, columnspan=3, sticky="ew", pady=4)

        tk.Label(cat_frame, textvariable=self._category_status,
                 bg="#f0f4f8", font=("Segoe UI", 9), fg="#4a5568",
                 wraplength=460, justify="left").pack(side="left")

        tk.Button(cat_frame, text="Upload / Update Category File",
                  command=self._browse_category,
                  bg="#2d6a4f", fg="white", font=("Segoe UI", 9, "bold"),
                  relief="flat", padx=14, pady=6, cursor="hand2"
                  ).pack(side="right")

        # ── Section 3: Output Directory ──────────────────────────────────────
        self._section(main, "📂  Output Directory", 5)
        self._file_row(main, row=6,
                       label="Save Reports To",
                       var=self._output_dir,
                       command=self._browse_output,
                       is_dir=True,
                       tooltip="All generated reports will be saved here")

        # ── Section 4: Generate ──────────────────────────────────────────────
        self._section(main, "🚀  Generate Reports", 7)

        gen_frame = tk.Frame(main, bg="#f0f4f8")
        gen_frame.grid(row=8, column=0, columnspan=3, sticky="ew", pady=8)

        self._gen_btn = tk.Button(gen_frame,
                                  text="⚡  Generate All Reports",
                                  command=self._on_generate,
                                  bg="#1a3c5e", fg="white",
                                  font=("Segoe UI", 12, "bold"),
                                  relief="flat", padx=28, pady=12,
                                  cursor="hand2")
        self._gen_btn.pack(side="left")

        tk.Button(gen_frame, text="Open Output Folder",
                  command=self._open_output,
                  bg="#718096", fg="white", font=("Segoe UI", 9),
                  relief="flat", padx=14, pady=6, cursor="hand2"
                  ).pack(side="left", padx=(12, 0))

        # Progress bar
        self._pbar = ttk.Progressbar(main, variable=self._progress,
                                     maximum=100, length=730, mode="determinate")
        self._pbar.grid(row=9, column=0, columnspan=3, sticky="ew", pady=(8, 4))

        # Status
        status_frame = tk.Frame(main, bg="#e2e8f0", relief="flat", bd=1)
        status_frame.grid(row=10, column=0, columnspan=3, sticky="ew", pady=(0, 4))
        tk.Label(status_frame, textvariable=self._status_text,
                 bg="#e2e8f0", font=("Segoe UI", 9), fg="#2d3748",
                 wraplength=720, justify="left", pady=8, padx=10).pack(anchor="w")

        # Log box
        self._section(main, "📋  Activity Log", 11)
        log_frame = tk.Frame(main, bg="#f0f4f8")
        log_frame.grid(row=12, column=0, columnspan=3, sticky="ew")

        self._log = tk.Text(log_frame, height=8, width=88,
                            font=("Consolas", 8), bg="#1e1e2e", fg="#cdd6f4",
                            relief="flat", state="disabled",
                            insertbackground="white")
        sb = ttk.Scrollbar(log_frame, command=self._log.yview)
        self._log.configure(yscrollcommand=sb.set)
        self._log.pack(side="left", fill="both")
        sb.pack(side="right", fill="y")

        # Column config
        main.columnconfigure(1, weight=1)

    def _section(self, parent, text, row):
        frm = tk.Frame(parent, bg="#cbd5e1", height=1)
        frm.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(12, 2))
        tk.Label(parent, text=text, bg="#f0f4f8",
                 font=("Segoe UI", 10, "bold"), fg="#1a3c5e"
                 ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(12, 2))

    def _file_row(self, parent, row, label, var, command, tooltip="", is_dir=False):
        tk.Label(parent, text=label, bg="#f0f4f8",
                 font=("Segoe UI", 9), fg="#4a5568", width=30, anchor="w"
                 ).grid(row=row, column=0, sticky="w", pady=3)

        entry = tk.Entry(parent, textvariable=var, font=("Segoe UI", 9),
                         width=52, relief="flat", bg="white",
                         highlightthickness=1, highlightbackground="#cbd5e1")
        entry.grid(row=row, column=1, sticky="ew", padx=6, pady=3)

        tk.Button(parent, text="Browse…", command=command,
                  bg="#4a90d9", fg="white", font=("Segoe UI", 9),
                  relief="flat", padx=10, pady=4, cursor="hand2"
                  ).grid(row=row, column=2, padx=(0, 0), pady=3)

    # ── Browse helpers ────────────────────────────────────────────────────────

    def _browse_raw(self):
        p = filedialog.askopenfilename(
            title="Select Raw Data File",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")])
        if p:
            self._raw_path.set(p)
            self._save_config()

    def _browse_swipe(self):
        p = filedialog.askopenfilename(
            title="Select Last Swipe Raw File",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")])
        if p:
            self._swipe_path.set(p)
            self._save_config()

    def _browse_category(self):
        p = filedialog.askopenfilename(
            title="Select Category Mapping File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")])
        if p:
            os.makedirs(CATEGORY_STORE.parent, exist_ok=True)
            shutil.copy2(p, CATEGORY_STORE)
            self._update_category_status()
            self._log_msg(f"✅ Category mapping updated from: {p}")
            messagebox.showinfo("Category Updated", "Category mapping file stored successfully.")

    def _browse_output(self):
        d = filedialog.askdirectory(title="Select Output Directory")
        if d:
            self._output_dir.set(d)
            self._save_config()

    def _update_category_status(self):
        if CATEGORY_STORE.exists():
            mtime = datetime.fromtimestamp(CATEGORY_STORE.stat().st_mtime).strftime("%d %b %Y %H:%M")
            self._category_status.set(f"✅ Category file stored — last updated: {mtime}")
        else:
            self._category_status.set("⚠️  No category mapping file found — please upload one before generating reports.")

    # ── Generate ──────────────────────────────────────────────────────────────

    def _on_generate(self):
        errors = []
        raw = self._raw_path.get().strip()
        swipe = self._swipe_path.get().strip()
        out = self._output_dir.get().strip()

        if not raw or not os.path.exists(raw):
            errors.append("• Raw Data File is missing or not found.")
        if not swipe or not os.path.exists(swipe):
            errors.append("• Last Swipe Raw File is missing or not found.")
        if not CATEGORY_STORE.exists():
            errors.append("• Category Mapping File has not been uploaded.")
        if not out:
            errors.append("• Output Directory is not set.")

        if errors:
            messagebox.showerror("Validation Error",
                                 "Please fix the following issues:\n\n" + "\n".join(errors))
            return

        os.makedirs(out, exist_ok=True)
        self._gen_btn.config(state="disabled", text="⏳  Generating…")
        self._progress.set(0)
        self._set_status("⏳ Processing — please wait…")
        self._log_msg("=" * 60)
        self._log_msg(f"Starting report generation at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

        thread = threading.Thread(target=self._run_generation,
                                  args=(raw, swipe, str(CATEGORY_STORE), out),
                                  daemon=True)
        thread.start()

    def _run_generation(self, raw_path, swipe_path, cat_path, out_dir):
        try:
            gen = ReportGenerator(raw_path, swipe_path, cat_path, out_dir,
                                  progress_callback=self._update_progress,
                                  log_callback=self._log_msg)
            results = gen.generate_all()

            self.after(0, lambda: self._on_success(results))
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            self.after(0, lambda: self._on_error(str(e), tb))

    def _on_success(self, results):
        self._progress.set(100)
        self._set_status("✅ All reports generated successfully!")
        self._gen_btn.config(state="normal", text="⚡  Generate All Reports")
        self._log_msg("")
        self._log_msg("✅ DONE — Reports saved:")
        for name, path in results.items():
            self._log_msg(f"   📄 {name}: {path}")
        self._save_config()

        msg = "Reports generated successfully!\n\n" + "\n".join(
            f"• {n}" for n in results.keys())
        if messagebox.askyesno("Success", msg + "\n\nOpen output folder?"):
            self._open_output()

    def _on_error(self, err, tb):
        self._progress.set(0)
        self._set_status(f"❌ Error: {err}")
        self._gen_btn.config(state="normal", text="⚡  Generate All Reports")
        self._log_msg(f"❌ ERROR: {err}")
        self._log_msg(tb)
        messagebox.showerror("Error", f"Report generation failed:\n\n{err}\n\nCheck the activity log for details.")

    def _update_progress(self, value, message=""):
        self.after(0, lambda: self._progress.set(value))
        if message:
            self.after(0, lambda: self._set_status(message))

    def _set_status(self, text):
        self._status_text.set(text)

    def _log_msg(self, msg):
        def _write():
            self._log.configure(state="normal")
            ts = datetime.now().strftime("%H:%M:%S")
            self._log.insert("end", f"[{ts}] {msg}\n")
            self._log.see("end")
            self._log.configure(state="disabled")
        self.after(0, _write)

    def _open_output(self):
        out = self._output_dir.get().strip()
        if out and os.path.isdir(out):
            import subprocess, sys
            if sys.platform == "win32":
                os.startfile(out)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", out])
            else:
                subprocess.Popen(["xdg-open", out])

    def _save_config(self):
        save_config(CONFIG_FILE, {
            "last_raw": self._raw_path.get(),
            "last_swipe": self._swipe_path.get(),
            "output_dir": self._output_dir.get(),
        })


def main():
    app = FootfallApp()
    app.mainloop()


if __name__ == "__main__":
    main()
