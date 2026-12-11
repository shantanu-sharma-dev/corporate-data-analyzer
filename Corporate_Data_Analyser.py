"""
Corporate Data Analyzer
=======================
A desktop GUI tool (Tkinter + Pandas + Matplotlib) that lets non-technical
users analyze Excel / CSV data without writing any Python code.

Features
--------
1. File selection & reading (CSV / Excel) with dataset summary
2. Dynamic detection of text and numeric columns
3. Report builder (Group By + Aggregation + Value column), shown in the GUI
4. Export report to Excel (.xlsx) or CSV (.csv) in the input file's folder
5. Chart builder (Bar, Column, Line, Pie) shown inside the GUI,
   with PNG export into the input file's folder
6. Usability and error handling

Build as a standalone .EXE (end users do NOT need Python):
    pip install pandas openpyxl matplotlib pyinstaller
    pyinstaller --onefile --windowed --name DataAnalyzer data_analyzer_app.py
"""

import os
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import matplotlib

matplotlib.use("TkAgg")  # Must be set before importing pyplot / backends
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import pandas as pd

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------
APP_TITLE = "Corporate Data Analyzer"
AGG_METHODS = ["sum", "mean", "average", "max", "min", "count", "median"]
CHART_TYPES = ["Bar chart", "Column chart", "Line chart", "Pie chart"]
EXPORT_FORMATS = ["Excel (.xlsx)", "CSV (.csv)"]
MAX_BARS = 20       # max categories drawn for bar/column/line charts
MAX_PIE_SLICES = 10  # max slices drawn for pie charts
NUMERIC_THRESHOLD = 0.90  # share of non-null values that must parse as numbers


# --------------------------------------------------------------------------
# Helper functions (pure logic, no GUI)
# --------------------------------------------------------------------------
def load_dataset(path):
    """Read a CSV or Excel file into a DataFrame."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        try:
            return pd.read_csv(path)
        except UnicodeDecodeError:
            # Many corporate CSVs are saved in Windows encodings
            return pd.read_csv(path, encoding="latin-1")
    if ext in (".xlsx", ".xlsm", ".xls"):
        return pd.read_excel(path)
    raise ValueError("Unsupported file type. Please select a CSV or Excel file.")


def try_convert_numeric(series):
    """
    Return a numeric version of the series if it is numeric or
    numeric-looking text (e.g. '1,200', '$45.50', '12%'); otherwise None.
    """
    if pd.api.types.is_bool_dtype(series):
        return None
    if pd.api.types.is_numeric_dtype(series):
        return series

    non_null = series.dropna()
    if non_null.empty:
        return None
    if pd.api.types.is_datetime64_any_dtype(series):
        return None

    cleaned = (
        series.astype(str)
        .str.strip()
        .str.replace(r"[,\s$€£₹%]", "", regex=True)
    )
    converted = pd.to_numeric(cleaned.where(series.notna()), errors="coerce")
    if converted.notna().sum() / len(non_null) >= NUMERIC_THRESHOLD:
        return converted
    return None


def detect_columns(df):
    """
    Dynamically classify columns.
    Returns (cleaned_df, text_columns, numeric_columns).
    Numeric-looking text columns are converted to real numbers.
    """
    df = df.copy()
    # Make column names strings so dropdowns / groupby behave consistently
    df.columns = [str(c) for c in df.columns]

    text_cols, numeric_cols = [], []
    for col in df.columns:
        numeric_version = try_convert_numeric(df[col])
        if numeric_version is not None:
            df[col] = numeric_version
            numeric_cols.append(col)
        else:
            text_cols.append(col)
    return df, text_cols, numeric_cols


def build_report(df, group_col, agg_method, value_col):
    """Group, aggregate, and sort descending. Returns a 2-column DataFrame."""
    func = "mean" if agg_method == "average" else agg_method
    result = df.groupby(group_col, dropna=False)[value_col].agg(func).reset_index()
    result.columns = [group_col, f"{agg_method}_of_{value_col}"]
    result = result.sort_values(by=result.columns[1], ascending=False)
    return result.reset_index(drop=True)


def safe_name(text):
    """Make a string safe to use inside a filename."""
    return "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in str(text))


# --------------------------------------------------------------------------
# Main application
# --------------------------------------------------------------------------
class DataAnalyzerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1150x780")
        self.minsize(1000, 700)

        # ----- Application state -----
        self.file_path = ""
        self.df = None            # dataset (None until "Read" is clicked)
        self.text_cols = []
        self.numeric_cols = []
        self.report_df = None     # last previewed report
        self.report_meta = None   # (group_col, agg, value_col)
        self.chart_ready = False  # True once a chart has been previewed

        self._setup_style()
        self._build_widgets()

    # ------------------------------------------------------------------
    # Styling
    # ------------------------------------------------------------------
    def _setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"))
        style.configure("TButton", padding=6, font=("Segoe UI", 9))
        style.configure("Accent.TButton", font=("Segoe UI", 9, "bold"))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.configure("Treeview", rowheight=24)

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------
    def _build_widgets(self):
        main = ttk.Frame(self, padding=10)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)

        self._build_file_section(main)
        self._build_info_section(main)

        # Notebook with Report and Chart tabs
        self.notebook = ttk.Notebook(main)
        self.notebook.grid(row=2, column=0, sticky="nsew", pady=(8, 0))
        self._build_report_tab()
        self._build_chart_tab()

        # Status bar
        self.status_var = tk.StringVar(value="Ready. Please select a CSV or Excel file.")
        ttk.Label(main, textvariable=self.status_var, relief="sunken", anchor="w",
                  padding=4).grid(row=3, column=0, sticky="ew", pady=(8, 0))

    # ----- 1. File selection & reading -----
    def _build_file_section(self, parent):
        frame = ttk.LabelFrame(parent, text="1. File Selection", padding=8)
        frame.grid(row=0, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="File:").grid(row=0, column=0, padx=(0, 6))
        self.file_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.file_var, state="readonly").grid(
            row=0, column=1, sticky="ew")
        ttk.Button(frame, text="Browse...", command=self.browse_file).grid(
            row=0, column=2, padx=6)
        ttk.Button(frame, text="Read", style="Accent.TButton",
                   command=self.read_file).grid(row=0, column=3)

    def _build_info_section(self, parent):
        frame = ttk.LabelFrame(parent, text="Dataset Summary", padding=8)
        frame.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        frame.columnconfigure(0, weight=1)

        self.rows_var = tk.StringVar(value="Total rows: -")
        self.cols_var = tk.StringVar(value="Total columns: -")
        top = ttk.Frame(frame)
        top.grid(row=0, column=0, sticky="ew")
        ttk.Label(top, textvariable=self.rows_var, width=28).pack(side="left")
        ttk.Label(top, textvariable=self.cols_var, width=28).pack(side="left")

        ttk.Label(frame, text="Column headings:").grid(row=1, column=0, sticky="w",
                                                      pady=(4, 0))
        box = ttk.Frame(frame)
        box.grid(row=2, column=0, sticky="ew")
        box.columnconfigure(0, weight=1)
        self.columns_text = tk.Text(box, height=3, wrap="word", state="disabled",
                                    background="#f6f6f6", relief="flat")
        scroll = ttk.Scrollbar(box, orient="vertical", command=self.columns_text.yview)
        self.columns_text.configure(yscrollcommand=scroll.set)
        self.columns_text.grid(row=0, column=0, sticky="ew")
        scroll.grid(row=0, column=1, sticky="ns")

    # ----- 3 & 4. Report builder + export -----
    def _build_report_tab(self):
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="  Report Builder  ")
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)

        ctrl = ttk.Frame(tab)
        ctrl.grid(row=0, column=0, sticky="ew")

        self.group_var = tk.StringVar()
        self.agg_var = tk.StringVar()
        self.value_var = tk.StringVar()
        self.export_fmt_var = tk.StringVar()

        ttk.Label(ctrl, text="Group By (text):").grid(row=0, column=0, sticky="w")
        ttk.Label(ctrl, text="Aggregation:").grid(row=0, column=1, sticky="w", padx=(10, 0))
        ttk.Label(ctrl, text="Value (numeric):").grid(row=0, column=2, sticky="w", padx=(10, 0))

        self.group_cb = ttk.Combobox(ctrl, textvariable=self.group_var,
                                     state="readonly", width=26)
        self.agg_cb = ttk.Combobox(ctrl, textvariable=self.agg_var, values=AGG_METHODS,
                                   state="readonly", width=16)
        self.value_cb = ttk.Combobox(ctrl, textvariable=self.value_var,
                                     state="readonly", width=26)
        self.group_cb.grid(row=1, column=0, sticky="w")
        self.agg_cb.grid(row=1, column=1, sticky="w", padx=(10, 0))
        self.value_cb.grid(row=1, column=2, sticky="w", padx=(10, 0))

        ttk.Button(ctrl, text="Preview Report", style="Accent.TButton",
                   command=self.preview_report).grid(row=1, column=3, padx=(14, 0))

        # Result table (inside the GUI)
        table_frame = ttk.Frame(tab)
        table_frame.grid(row=1, column=0, sticky="nsew", pady=8)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(table_frame, show="headings")
        vs = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")

        # Export controls
        exp = ttk.LabelFrame(tab, text="Export Report", padding=8)
        exp.grid(row=2, column=0, sticky="ew")
        ttk.Label(exp, text="Format:").pack(side="left")
        self.export_cb = ttk.Combobox(exp, textvariable=self.export_fmt_var,
                                      values=EXPORT_FORMATS, state="readonly", width=16)
        self.export_cb.pack(side="left", padx=6)
        ttk.Button(exp, text="Export", command=self.export_report).pack(side="left")
        ttk.Label(exp, text="(saved in the same folder as the input file)",
                  foreground="#666666").pack(side="left", padx=10)

    # ----- 5. Chart builder -----
    def _build_chart_tab(self):
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="  Chart Builder  ")
        tab.columnconfigure(0, weight=1)
        tab.rowconfigure(1, weight=1)

        ctrl = ttk.Frame(tab)
        ctrl.grid(row=0, column=0, sticky="ew")
        self.chart_type_var = tk.StringVar()
        ttk.Label(ctrl, text="Chart type:").pack(side="left")
        self.chart_cb = ttk.Combobox(ctrl, textvariable=self.chart_type_var,
                                     values=CHART_TYPES, state="readonly", width=18)
        self.chart_cb.pack(side="left", padx=6)
        ttk.Button(ctrl, text="Preview Chart", style="Accent.TButton",
                   command=self.preview_chart).pack(side="left", padx=(6, 0))
        ttk.Button(ctrl, text="Export Chart", command=self.export_chart).pack(
            side="left", padx=6)
        ttk.Label(ctrl, text="(uses the data from the previewed report)",
                  foreground="#666666").pack(side="left", padx=10)

        # Matplotlib figure embedded in Tkinter
        chart_frame = ttk.Frame(tab, relief="groove", borderwidth=1)
        chart_frame.grid(row=1, column=0, sticky="nsew", pady=8)
        self.figure = Figure(figsize=(7, 4.2), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.figure, master=chart_frame)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

    # ------------------------------------------------------------------
    # Small UI helpers
    # ------------------------------------------------------------------
    def set_status(self, text):
        self.status_var.set(text)
        self.update_idletasks()

    def clear_report_output(self):
        """Reset previous report table, chart, and related state."""
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.tree["columns"] = ()
        self.report_df = None
        self.report_meta = None
        self.clear_chart_output()

    def clear_chart_output(self):
        self.figure.clear()
        self.canvas.draw_idle()
        self.chart_ready = False

    def clear_dataset_output(self):
        """Reset everything that depends on a read dataset."""
        self.df = None
        self.text_cols, self.numeric_cols = [], []
        self.rows_var.set("Total rows: -")
        self.cols_var.set("Total columns: -")
        self._set_columns_text("")
        for cb in (self.group_cb, self.value_cb):
            cb["values"] = []
        self.group_var.set("")
        self.value_var.set("")
        self.agg_var.set("")
        self.chart_type_var.set("")
        self.export_fmt_var.set("")
        self.clear_report_output()

    def _set_columns_text(self, text):
        self.columns_text.configure(state="normal")
        self.columns_text.delete("1.0", "end")
        self.columns_text.insert("1.0", text)
        self.columns_text.configure(state="disabled")

    def error(self, message):
        messagebox.showerror("Error", message, parent=self)
        self.set_status(message)

    def require_data(self):
        """Common validation: file selected and Read clicked."""
        if not self.file_path:
            self.error("No file selected. Please click 'Browse...' and choose a file.")
            return False
        if self.df is None:
            self.error("Please click the 'Read' button to load the file first.")
            return False
        return True

    # ------------------------------------------------------------------
    # Actions: file handling
    # ------------------------------------------------------------------
    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Select a CSV or Excel file",
            filetypes=[("Excel / CSV files", "*.csv *.xlsx *.xls *.xlsm"),
                       ("CSV files", "*.csv"),
                       ("Excel files", "*.xlsx *.xls *.xlsm"),
                       ("All files", "*.*")],
        )
        if not path:
            return
        self.file_path = path
        self.file_var.set(path)
        # A newly chosen file must be read again
        self.clear_dataset_output()
        self.set_status("File selected. Click 'Read' to load it.")

    def read_file(self):
        if not self.file_path:
            self.error("No file selected. Please click 'Browse...' and choose a file.")
            return
        if not os.path.isfile(self.file_path):
            self.error("The selected file could not be found. Please select it again.")
            return

        self.set_status("Reading file, please wait...")
        self.config(cursor="watch")
        try:
            raw = load_dataset(self.file_path)
            if raw.empty:
                raise ValueError("The selected file contains no data.")
            df, text_cols, numeric_cols = detect_columns(raw)
        except Exception as exc:  # show friendly message to non-technical users
            self.clear_dataset_output()
            self.config(cursor="")
            self.error(f"Could not read the file:\n{exc}")
            return
        self.config(cursor="")

        self.clear_dataset_output()
        self.df, self.text_cols, self.numeric_cols = df, text_cols, numeric_cols

        # Summary
        self.rows_var.set(f"Total rows: {len(df):,}")
        self.cols_var.set(f"Total columns: {len(df.columns):,}")
        self._set_columns_text(", ".join(df.columns))

        # Populate dropdowns dynamically
        self.group_cb["values"] = self.text_cols
        self.value_cb["values"] = self.numeric_cols

        self.set_status(
            f"File loaded: {len(df):,} rows, {len(df.columns)} columns "
            f"({len(text_cols)} text, {len(numeric_cols)} numeric)."
        )
        if not text_cols or not numeric_cols:
            messagebox.showwarning(
                "Limited data",
                "A report needs at least one text column and one numeric column.\n"
                f"Detected: {len(text_cols)} text, {len(numeric_cols)} numeric.",
                parent=self,
            )

    # ------------------------------------------------------------------
    # Actions: report
    # ------------------------------------------------------------------
    def validate_report_selection(self):
        if not self.require_data():
            return False
        if not self.group_var.get():
            self.error("Please select a 'Group By' column.")
            return False
        if not self.agg_var.get():
            self.error("Please select an 'Aggregation' method.")
            return False
        if not self.value_var.get():
            self.error("Please select a 'Value' column.")
            return False
        return True

    def preview_report(self):
        if not self.validate_report_selection():
            return
        group_col, agg, value_col = (self.group_var.get(), self.agg_var.get(),
                                     self.value_var.get())
        # Reset previous outputs before building a new report
        self.clear_report_output()
        try:
            result = build_report(self.df, group_col, agg, value_col)
        except Exception as exc:
            self.error(f"Could not generate the report:\n{exc}")
            return

        self.report_df = result
        self.report_meta = (group_col, agg, value_col)

        cols = list(result.columns)
        self.tree["columns"] = cols
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, anchor="w", width=220, stretch=True)
        for _, row in result.iterrows():
            values = []
            for v in row:
                if isinstance(v, float):
                    values.append(f"{v:,.2f}")
                else:
                    values.append(v)
            self.tree.insert("", "end", values=values)

        self.set_status(
            f"Report ready: {agg} of '{value_col}' grouped by '{group_col}' "
            f"({len(result):,} groups, sorted descending)."
        )

    def export_report(self):
        if not self.require_data():
            return
        if self.report_df is None:
            self.error("Please click 'Preview Report' before exporting.")
            return
        fmt = self.export_fmt_var.get()
        if not fmt:
            self.error("Please select an export format (Excel or CSV).")
            return

        group_col, agg, value_col = self.report_meta
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base = f"report_{safe_name(group_col)}_{agg}_{safe_name(value_col)}_{stamp}"
        folder = os.path.dirname(self.file_path)
        try:
            if fmt.startswith("Excel"):
                out_path = os.path.join(folder, base + ".xlsx")
                self.report_df.to_excel(out_path, index=False)
            else:
                out_path = os.path.join(folder, base + ".csv")
                self.report_df.to_csv(out_path, index=False, encoding="utf-8-sig")
        except PermissionError:
            self.error("Permission denied. Close the file if it is open, or check "
                       "that the folder is writable.")
            return
        except Exception as exc:
            self.error(f"Export failed:\n{exc}")
            return

        self.set_status(f"Report exported: {out_path}")
        messagebox.showinfo("Export complete", f"Report saved to:\n{out_path}", parent=self)

    # ------------------------------------------------------------------
    # Actions: chart
    # ------------------------------------------------------------------
    def preview_chart(self):
        if not self.require_data():
            return
        if self.report_df is None:
            self.error("Please click 'Preview Report' first. Charts use the report data.")
            return
        chart_type = self.chart_type_var.get()
        if not chart_type:
            self.error("Please select a chart type.")
            return

        group_col, agg, value_col = self.report_meta
        data = self.report_df
        labels_all = data.iloc[:, 0].astype(str).tolist()
        values_all = data.iloc[:, 1].tolist()

        self.figure.clear()
        ax = self.figure.add_subplot(111)
        try:
            if chart_type == "Pie chart":
                labels, values = labels_all[:MAX_PIE_SLICES], values_all[:MAX_PIE_SLICES]
                if any(v is None or pd.isna(v) or v < 0 for v in values):
                    raise ValueError("Pie charts need non-negative values. "
                                     "Choose another chart type or aggregation.")
                if sum(values) == 0:
                    raise ValueError("All values are zero, so a pie chart cannot be drawn.")
                ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=90)
                ax.axis("equal")
                title_note = f" (top {len(labels)})" if len(labels_all) > len(labels) else ""
            else:
                labels, values = labels_all[:MAX_BARS], values_all[:MAX_BARS]
                title_note = f" (top {len(labels)})" if len(labels_all) > len(labels) else ""
                ylabel = f"{agg} of {value_col}"
                if chart_type == "Bar chart":  # horizontal bars
                    ax.barh(labels, values, color="#4472C4")
                    ax.invert_yaxis()  # largest at the top
                    ax.set_xlabel(ylabel)
                    ax.set_ylabel(group_col)
                elif chart_type == "Column chart":  # vertical bars
                    ax.bar(labels, values, color="#4472C4")
                    ax.set_xlabel(group_col)
                    ax.set_ylabel(ylabel)
                    ax.tick_params(axis="x", rotation=45)
                    for tick in ax.get_xticklabels():
                        tick.set_ha("right")
                else:  # Line chart
                    ax.plot(labels, values, marker="o", color="#ED7D31")
                    ax.set_xlabel(group_col)
                    ax.set_ylabel(ylabel)
                    ax.tick_params(axis="x", rotation=45)
                    for tick in ax.get_xticklabels():
                        tick.set_ha("right")
                    ax.grid(True, alpha=0.3)

            ax.set_title(f"{agg.capitalize()} of {value_col} by {group_col}{title_note}")
            self.figure.tight_layout()
            self.canvas.draw()
            self.chart_ready = True
            self.set_status(f"{chart_type} generated.")
        except Exception as exc:
            self.clear_chart_output()
            self.error(f"Could not create the chart:\n{exc}")

    def export_chart(self):
        if not self.require_data():
            return
        if not self.chart_ready:
            self.error("Please click 'Preview Chart' before exporting the chart.")
            return

        group_col, agg, value_col = self.report_meta
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        chart_name = safe_name(self.chart_type_var.get().split()[0].lower())
        filename = f"chart_{chart_name}_{safe_name(group_col)}_{agg}_{safe_name(value_col)}_{stamp}.png"
        out_path = os.path.join(os.path.dirname(self.file_path), filename)
        try:
            self.figure.savefig(out_path, dpi=200, bbox_inches="tight")
        except PermissionError:
            self.error("Permission denied. Check that the folder is writable.")
            return
        except Exception as exc:
            self.error(f"Chart export failed:\n{exc}")
            return

        self.set_status(f"Chart exported: {out_path}")
        messagebox.showinfo("Export complete", f"Chart saved to:\n{out_path}", parent=self)


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------
def main():
    app = DataAnalyzerApp()
    app.mainloop()


if __name__ == "__main__":
    main()