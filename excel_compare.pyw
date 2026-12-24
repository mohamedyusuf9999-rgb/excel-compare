"""Excel Compare: highlights changed cells. Double-click to run (no console).

Built with the help of Claude Sonnet 5.6.
"""
import math
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

EXTENSIONS = {".xlsx", ".xlsm"}
GREEN = "45FF66"
HIGHLIGHT = PatternFill("solid", start_color=GREEN, end_color=GREEN)


def same_value(a, b, ignore_case, ignore_spaces):
    a = "" if a is None else a
    b = "" if b is None else b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        if a == b:
            return True
        # Tolerance is for decimals only, so long IDs and codes compare exactly.
        if float(a).is_integer() and float(b).is_integer():
            return False
        return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-12)
    a, b = str(a), str(b)
    if ignore_spaces:
        a, b = a.strip(), b.strip()
    if ignore_case:
        a, b = a.casefold(), b.casefold()
    return a == b


def open_book(path):
    """Return (editable workbook, values-only workbook)."""
    keep_vba = path.suffix.lower() == ".xlsm"
    return load_workbook(path, keep_vba=keep_vba), load_workbook(path, data_only=True)


def read_cell(sheet, values_sheet, row, col):
    value = values_sheet.cell(row, col).value
    if value is None:  # formula with no saved result: compare the formula itself
        raw = sheet.cell(row, col).value
        value = getattr(raw, "text", raw)
    return value


def compare_files(original, modified, out_dir, ignore_case, ignore_spaces, log):
    """Save a highlighted copy of `modified`. Returns True if anything differs."""
    old, old_values = open_book(original)
    new, new_values = open_book(modified)
    old_names = [ws.title for ws in old.worksheets]
    new_names = [ws.title for ws in new.worksheets]
    differs = False

    for name in new_names:
        if name not in old_names:
            new[name].sheet_properties.tabColor = GREEN
            log(f"   [{name}] new sheet")
            differs = True
            continue
        a, b = old[name], new[name]
        rows = max(a.max_row, b.max_row)
        cols = max(a.max_column, b.max_column)
        changed = 0
        for r in range(1, rows + 1):
            for c in range(1, cols + 1):
                before = read_cell(a, old_values[name], r, c)
                after = read_cell(b, new_values[name], r, c)
                if not same_value(before, after, ignore_case, ignore_spaces):
                    b.cell(r, c).fill = HIGHLIGHT
                    changed += 1
        if changed:
            log(f"   [{name}] {changed} changed cell(s)")
            differs = True

    for name in old_names:
        if name not in new_names:
            log(f"   [{name}] sheet was removed")
            differs = True

    if not differs:
        log("   No differences")
        return False
    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / f"{modified.stem}_compared{modified.suffix}"
    new.save(target)
    log(f"   Saved: {target.name}")
    return True


def excel_files(folder):
    return {p.name.casefold(): p for p in folder.iterdir()
            if p.is_file() and p.suffix.lower() in EXTENSIONS
            and not p.name.startswith("~$")}


def find_pairs(original, modified, log):
    old, new = excel_files(original), excel_files(modified)
    for key in sorted(old.keys() - new.keys()):
        log(f"Only in original folder: {old[key].name}")
    for key in sorted(new.keys() - old.keys()):
        log(f"Only in modified folder: {new[key].name}")
    for folder in (original, modified):
        for p in folder.glob("*.xls"):
            if p.suffix.lower() == ".xls":
                log(f"Skipped (save as .xlsx first): {p.name}")
    return [(old[k], new[k]) for k in sorted(old.keys() & new.keys())]


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel Compare")
        self.geometry("760x580")
        self.minsize(640, 500)
        self.messages = queue.Queue()
        self.out_dir = None
        self.mode = tk.StringVar(value="files")
        self.original, self.modified, self.output = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.ignore_case = tk.BooleanVar(value=True)
        self.ignore_spaces = tk.BooleanVar(value=True)
        self.build_ui()
        self.poll()

    def build_ui(self):
        ttk.Style(self).configure(".", font=("Segoe UI", 10))
        tk.Label(self, text="Excel Compare", bg="#14532D", fg="white", anchor="w",
                 padx=16, pady=12, font=("Segoe UI", 17, "bold")).pack(fill="x")
        tk.Frame(self, bg="#" + GREEN, height=4).pack(fill="x")

        body = ttk.Frame(self, padding=16)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)

        modes = ttk.Frame(body)
        modes.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        for text, value in (("Compare two files", "files"), ("Compare two folders", "folders")):
            ttk.Radiobutton(modes, text=text, value=value, variable=self.mode,
                            command=self.clear_paths).pack(side="left", padx=(0, 20))

        fields = (("Original", self.original), ("Modified", self.modified),
                  ("Save results to", self.output))
        for row, (text, var) in enumerate(fields, start=1):
            ttk.Label(body, text=text).grid(row=row, column=0, sticky="w", padx=(0, 10), pady=4)
            ttk.Entry(body, textvariable=var).grid(row=row, column=1, sticky="ew", pady=4)
            ttk.Button(body, text="Browse", command=lambda v=var: self.browse(v)).grid(
                row=row, column=2, padx=(8, 0), pady=4)

        ttk.Label(body, foreground="gray", text="Leave “Save results to” empty to create a "
                  "Comparison_Results folder next to the modified data.").grid(
            row=4, column=1, columnspan=2, sticky="w")

        options = ttk.Frame(body)
        options.grid(row=5, column=0, columnspan=3, sticky="w", pady=10)
        ttk.Checkbutton(options, text="Ignore letter case",
                        variable=self.ignore_case).pack(side="left", padx=(0, 20))
        ttk.Checkbutton(options, text="Ignore spaces at start and end",
                        variable=self.ignore_spaces).pack(side="left")

        buttons = ttk.Frame(body)
        buttons.grid(row=6, column=0, columnspan=3, sticky="w")
        self.compare_button = ttk.Button(buttons, text="Compare", command=self.start)
        self.compare_button.pack(side="left", padx=(0, 8))
        self.open_button = ttk.Button(buttons, text="Open results folder",
                                      command=lambda: os.startfile(self.out_dir))
        self.open_button.pack(side="left")
        self.open_button.state(["disabled"])

        self.progress = ttk.Progressbar(body)
        self.progress.grid(row=7, column=0, columnspan=3, sticky="ew", pady=10)

        log_frame = ttk.Frame(body)
        log_frame.grid(row=8, column=0, columnspan=3, sticky="nsew")
        body.rowconfigure(8, weight=1)
        self.box = tk.Text(log_frame, height=8, wrap="word", state="disabled",
                           font=("Segoe UI", 10))
        scroll = ttk.Scrollbar(log_frame, command=self.box.yview)
        self.box.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.box.pack(side="left", fill="both", expand=True)

    def clear_paths(self):
        self.original.set("")
        self.modified.set("")
        self.output.set("")

    def browse(self, var):
        if var is self.output or self.mode.get() == "folders":
            path = filedialog.askdirectory()
        else:
            path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if path:
            var.set(path)

    def log(self, text):
        self.messages.put(("log", text))  # safe to call from the worker thread

    def start(self):
        first = self.original.get().strip().strip('"')
        second = self.modified.get().strip().strip('"')
        folders = self.mode.get() == "folders"
        a, b = Path(first), Path(second)
        exists = Path.is_dir if folders else Path.is_file
        if not (first and second and exists(a) and exists(b)):
            kind = "folders" if folders else "files"
            messagebox.showwarning("Excel Compare", f"Choose valid original and modified {kind}.")
            return
        if not folders and any(p.suffix.lower() not in EXTENSIONS for p in (a, b)):
            messagebox.showwarning("Excel Compare", "Only .xlsx and .xlsm files are supported.")
            return

        default = (b if folders else b.parent) / "Comparison_Results"
        self.out_dir = Path(self.output.get().strip() or default)
        self.box.configure(state="normal")
        self.box.delete("1.0", "end")
        self.box.configure(state="disabled")

        try:
            pairs = find_pairs(a, b, self.log) if folders else [(a, b)]
        except OSError as error:
            messagebox.showerror("Excel Compare", str(error))
            return
        if not pairs:
            self.log("No files with matching names were found.")
            return

        self.compare_button.state(["disabled"])
        self.open_button.state(["disabled"])
        self.progress.configure(maximum=len(pairs), value=0)
        options = (self.ignore_case.get(), self.ignore_spaces.get())
        threading.Thread(target=self.run_job, args=(pairs, self.out_dir, options),
                         daemon=True).start()

    def run_job(self, pairs, out_dir, options):
        different = failed = 0
        for number, (a, b) in enumerate(pairs, start=1):
            self.log(b.name)
            try:
                different += compare_files(a, b, out_dir, *options, self.log)
            except PermissionError:
                failed += 1
                self.log("   Failed: access denied. Close the file in Excel and try again.")
            except Exception as error:
                failed += 1
                self.log(f"   Failed: {error}")
            self.messages.put(("progress", number))
        self.messages.put(("done", f"\nDone. Compared: {len(pairs)}, "
                                   f"different: {different}, failed: {failed}"))

    def poll(self):
        while not self.messages.empty():
            kind, value = self.messages.get()
            if kind == "progress":
                self.progress["value"] = value
                continue
            self.box.configure(state="normal")
            self.box.insert("end", value + "\n")
            self.box.see("end")
            self.box.configure(state="disabled")
            if kind == "done":
                self.compare_button.state(["!disabled"])
                if self.out_dir.exists():
                    self.open_button.state(["!disabled"])
        self.after(100, self.poll)


if __name__ == "__main__":
    try:  # sharp text on high-DPI Windows screens
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()
