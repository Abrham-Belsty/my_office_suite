"""
Tkinter fallback Spreadsheet application.
"""

import csv
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False


class SpreadsheetApp(tk.Tk):
    DEFAULT_FONT = ("Segoe UI", 11)

    def __init__(self):
        super().__init__()
        self.title("Python Spreadsheet")
        self.geometry("1000x700")
        self.current_file = None
        self.selected_cell = (0, 0)
        self.rows = 12
        self.cols = 8
        self.cells = {}
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview", font=self.DEFAULT_FONT)
        self.create_widgets()

    def create_widgets(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="New", command=self.new_spreadsheet)
        file_menu.add_command(label="Open...", command=self.open_file)
        file_menu.add_command(label="Save", command=self.save_file)
        file_menu.add_command(label="Save As...", command=self.save_as_file)
        file_menu.add_separator()
        file_menu.add_command(label="Export as Excel...", command=self.export_to_excel)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.destroy)
        menubar.add_cascade(label="File", menu=file_menu)
        self.config(menu=menubar)

        top = ttk.Frame(self)
        top.pack(fill="x", padx=10, pady=10)
        ttk.Label(top, text="fx:").pack(side="left")
        self.formula_var = tk.StringVar()
        self.formula_bar = ttk.Entry(top, textvariable=self.formula_var, width=60)
        self.formula_bar.pack(side="left", padx=(5, 0))
        self.formula_bar.bind("<Return>", self.apply_formula)

        grid_frame = tk.Frame(self)
        grid_frame.pack(fill="both", expand=True, padx=10, pady=10)

        for c in range(self.cols):
            label = tk.Label(grid_frame, text=chr(65 + c), borderwidth=1, relief="raised", width=12)
            label.grid(row=0, column=c + 1, sticky="nsew")

        for r in range(self.rows):
            label = tk.Label(grid_frame, text=str(r + 1), borderwidth=1, relief="raised", width=4)
            label.grid(row=r + 1, column=0, sticky="nsew")
            for c in range(self.cols):
                entry = tk.Entry(grid_frame, width=12)
                entry.grid(row=r + 1, column=c + 1, sticky="nsew")
                entry.bind("<FocusIn>", lambda e, rr=r, cc=c: self.on_cell_selected(rr, cc))
                entry.bind("<Return>", self.on_cell_return)
                self.cells[(r, c)] = entry

        for c in range(self.cols + 1):
            grid_frame.grid_columnconfigure(c, weight=1)
        for r in range(self.rows + 1):
            grid_frame.grid_rowconfigure(r, weight=1)

        self.status_label = tk.Label(self, text="Ready", anchor="w")
        self.status_label.pack(fill="x", padx=10, pady=(0, 10))

    def on_cell_selected(self, row, col):
        self.selected_cell = (row, col)
        value = self.cells[(row, col)].get()
        self.formula_var.set(value)
        self.status_label.config(text=f"Cell: {chr(65 + col)}{row + 1}")

    def on_cell_return(self, event=None):
        self.apply_formula()
        return "break"

    def apply_formula(self, event=None):
        row, col = self.selected_cell
        value = self.formula_var.get()
        if value.startswith("="):
            try:
                result = eval(value[1:], {"__builtins__": {}})
                self.cells[(row, col)].delete(0, "end")
                self.cells[(row, col)].insert(0, str(result))
            except Exception:
                self.cells[(row, col)].delete(0, "end")
                self.cells[(row, col)].insert(0, value)
        else:
            self.cells[(row, col)].delete(0, "end")
            self.cells[(row, col)].insert(0, value)

    def new_spreadsheet(self):
        if self.confirm_discard():
            for entry in self.cells.values():
                entry.delete(0, "end")
            self.current_file = None
            self.status_label.config(text="New spreadsheet created")

    def confirm_discard(self):
        return messagebox.askyesno("Confirm", "Discard current spreadsheet?")

    def open_file(self):
        if not self.confirm_discard():
            return
        path = filedialog.askopenfilename(
            title="Open File",
            filetypes=[("CSV Files", "*.csv"), ("Excel Files", "*.xlsx;*.xls"), ("All Files", "*")]
        )
        if not path:
            return
        try:
            if path.endswith(".csv"):
                with open(path, newline="", encoding="utf-8") as f:
                    reader = csv.reader(f)
                    rows = list(reader)
            elif PANDAS_AVAILABLE and path.endswith((".xlsx", ".xls")):
                frame = pd.read_excel(path, header=None)
                rows = frame.fillna("").astype(str).values.tolist()
            else:
                raise ValueError("Unsupported file type")
            self.load_data(rows)
            self.current_file = path
            self.status_label.config(text=f"Opened: {path}")
        except Exception as exc:
            messagebox.showerror("Error", f"Cannot open file: {exc}")

    def load_data(self, rows):
        for r in range(self.rows):
            for c in range(self.cols):
                self.cells[(r, c)].delete(0, "end")
        for r, row_data in enumerate(rows[: self.rows]):
            for c, value in enumerate(row_data[: self.cols]):
                self.cells[(r, c)].delete(0, "end")
                self.cells[(r, c)].insert(0, str(value))

    def save_file(self):
        if not self.current_file:
            return self.save_as_file()
        return self.export_to(self.current_file)

    def save_as_file(self):
        path = filedialog.asksaveasfilename(
            title="Save File",
            defaultextension=".csv",
            filetypes=[("CSV Files", "*.csv"), ("Excel Files", "*.xlsx")]
        )
        if not path:
            return False
        self.current_file = path
        return self.export_to(path)

    def export_to(self, path):
        data = [[self.cells[(r, c)].get() for c in range(self.cols)] for r in range(self.rows)]
        try:
            if path.endswith(".csv"):
                with open(path, "w", newline="", encoding="utf-8") as f:
                    writer = csv.writer(f)
                    writer.writerows(data)
            elif path.endswith(".xlsx"):
                if not PANDAS_AVAILABLE:
                    raise RuntimeError("pandas is required to save Excel files")
                pd.DataFrame(data).to_excel(path, index=False, header=False)
            else:
                with open(path, "w", newline="", encoding="utf-8") as f:
                    writer = csv.writer(f)
                    writer.writerows(data)
            self.status_label.config(text=f"Saved: {path}")
            return True
        except Exception as exc:
            messagebox.showerror("Error", f"Save failed: {exc}")
            return False

    def export_to_excel(self):
        if not PANDAS_AVAILABLE:
            messagebox.showwarning("Warning", "pandas is not installed.")
            return
        path = filedialog.asksaveasfilename(
            title="Export to Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not path:
            return
        self.export_to(path)


if __name__ == "__main__":
    app = SpreadsheetApp()
    app.mainloop()
