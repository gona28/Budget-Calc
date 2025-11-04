import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
from pathlib import Path
import pandas as pd

# Optional: COM automation so we can write while Excel is open
try:
    import win32com.client as win32  # type: ignore
except Exception:
    win32 = None  # COM path not available; we'll fall back to openpyxl

# ---------- Config / Paths ----------
DATA_PATH = Path.home() / "budget_entries.csv"   # persisted entries
OUTPUT_DIR = Path(r"C:/Users/arman/OneDrive/Projects")  # Excel output folder
COLUMNS = ["date", "description", "amount", "type"]

# ---------- Persistence ----------
def load_df() -> pd.DataFrame:
    """Load entries from CSV. If missing/invalid, return empty table."""
    if DATA_PATH.exists():
        try:
            df = pd.read_csv(DATA_PATH)
            for col in COLUMNS:
                if col not in df.columns:
                    df[col] = pd.NA
            return df[COLUMNS]
        except Exception:
            messagebox.showerror("Read Error", f"Couldn't read {DATA_PATH}")
    return pd.DataFrame(columns=COLUMNS)

def save_df(df: pd.DataFrame) -> None:
    df.to_csv(DATA_PATH, index=False)

def wipe_saved_entries() -> None:
    """Delete all persisted entries by overwriting the CSV with an empty table."""
    empty = pd.DataFrame(columns=COLUMNS)
    empty.to_csv(DATA_PATH, index=False)

def normalize_entries(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normalize dtypes/format so append + dedup works reliably.
    - date -> 'YYYY-MM-DD' string
    - amount -> float
    - description/type -> str
    """
    d = df.copy()
    d["date"] = pd.to_datetime(d["date"], errors="coerce").dt.strftime("%Y-%m-%d")
    d["amount"] = pd.to_numeric(d["amount"], errors="coerce").fillna(0.0)
    d["description"] = d["description"].astype(str).fillna("")
    d["type"] = d["type"].astype(str).fillna("")
    return d[COLUMNS]

# ---------- Excel (COM) helper ----------
def _append_to_open_excel(out_path: Path, df: pd.DataFrame) -> bool:
    """Append to an OPEN Excel workbook via COM. Return True if successful."""
    if win32 is None:
        return False

    try:
        excel = win32.GetActiveObject("Excel.Application")
    except Exception:
        return False  # Excel not running

    # find the workbook in the open Excel instance
    wb = None
    target = str(out_path.resolve()).lower()
    for w in excel.Workbooks:
        try:
            if str(Path(w.FullName).resolve()).lower() == target:
                wb = w
                break
        except Exception:
            continue
    if wb is None:
        return False  # workbook not open in this Excel instance

    # ensure "Entries" sheet exists with headers
    try:
        ws = wb.Worksheets("Entries")
    except Exception:
        ws = wb.Worksheets.Add()
        ws.Name = "Entries"
        ws.Range("A1:D1").Value = (("date", "description", "amount", "type"),)

    # find next empty row in column A
    xlUp = -4162
    last_row = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    next_row = 1 if ws.Cells(1, 1).Value is None else last_row + 1
    if next_row == 1:
        ws.Range("A1:D1").Value = (("date", "description", "amount", "type"),)
        next_row = 2

    # write data block
    data = normalize_entries(df).values.tolist()
    if data:
        n = len(data)
        ws.Range(ws.Cells(next_row, 1), ws.Cells(next_row + n - 1, 4)).Value = data
        # remove duplicates on A:D (Header=1 means headers present)
        ws.Range(f"A1:D{next_row + n - 1}").RemoveDuplicates([1, 2, 3, 4], 1)

    # (re)build Summary based on current Entries
    try:
        ws_sum = wb.Worksheets("Summary")
    except Exception:
        ws_sum = wb.Worksheets.Add()
        ws_sum.Name = "Summary"

    used = ws.UsedRange
    rows = used.Rows.Count
    cols = used.Columns.Count
    if rows >= 2 and cols >= 4:
        vals = ws.Range(ws.Cells(1, 1), ws.Cells(rows, 4)).Value
        edf = pd.DataFrame(list(vals[1:]), columns=[str(c).strip().lower() for c in vals[0]])
        edf = normalize_entries(edf)
        s = edf.groupby("type", as_index=False)["amount"].sum()
        ws_sum.Cells.Clear()
        ws_sum.Range("A1:B1").Value = (("type", "amount"),)
        if not s.empty:
            out = s.values.tolist()
            ws_sum.Range(ws_sum.Cells(2, 1), ws_sum.Cells(1 + len(out), 2)).Value = out

    wb.Save()
    return True

# ---------- App ----------
class BudgetTrackerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Budget Tracker")
        self.resizable(False, False)

        # references for View window (used for live updates & sorting)
        self.view_win = None          # type: tk.Toplevel | None
        self.view_text = None         # type: tk.Text | None
        self.sort_field_var = None    # type: tk.StringVar | None
        self.sort_order_var = None    # type: tk.StringVar | None

        # ---- Main input UI
        padx, pady = 6, 4
        ttk.Label(self, text="Date (YY-MM-DD):").grid(row=0, column=0, sticky="w", padx=padx, pady=pady)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%y-%m-%d"))
        ttk.Entry(self, textvariable=self.date_var, width=18).grid(row=0, column=1, padx=padx, pady=pady)

        ttk.Label(self, text="Description:").grid(row=1, column=0, sticky="w", padx=padx, pady=pady)
        self.desc_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.desc_var, width=22).grid(row=1, column=1, padx=padx, pady=pady)

        ttk.Label(self, text="Amount:").grid(row=2, column=0, sticky="w", padx=padx, pady=pady)
        self.amount_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.amount_var, width=12).grid(row=2, column=1, sticky="w", padx=padx, pady=pady)

        ttk.Label(self, text="Type (Income/Expense):").grid(row=3, column=0, sticky="w", padx=padx, pady=pady)
        self.type_var = tk.StringVar(value="Expense")
        ttk.Combobox(
            self, textvariable=self.type_var,
            values=["Income", "Expense"], width=18, state="readonly"
        ).grid(row=3, column=1, padx=padx, pady=pady, sticky="w")

        ttk.Button(self, text="Add Entry", command=self.add_entry)\
            .grid(row=4, column=0, columnspan=2, sticky="ew", padx=padx, pady=(8, 6))
        ttk.Button(self, text="View Entries", command=self.view_entries)\
            .grid(row=5, column=0, columnspan=2, sticky="ew", padx=padx, pady=(0, 8))

        self.geometry("+250+200")

    # ---------- Actions ----------
    def add_entry(self):
        date_raw = self.date_var.get().strip()
        desc = self.desc_var.get().strip()
        amt_raw = self.amount_var.get().strip()
        typ = self.type_var.get().strip()

        # validate
        try:
            dt = datetime.strptime(date_raw, "%y-%m-%d") if len(date_raw) == 8 \
                 else datetime.strptime(date_raw, "%Y-%m-%d")
            date_str = dt.strftime("%Y-%m-%d")
        except ValueError:
            messagebox.showwarning("Invalid Date", "Use YY-MM-DD or YYYY-MM-DD.")
            return
        if not desc:
            messagebox.showwarning("Missing Description", "Please enter a description.")
            return
        try:
            amount = float(amt_raw)
        except ValueError:
            messagebox.showwarning("Invalid Amount", "Amount must be a number.")
            return
        if typ not in {"Income", "Expense"}:
            messagebox.showwarning("Invalid Type", "Type must be Income or Expense.")
            return

        # save
        df = load_df()
        row = pd.DataFrame([[date_str, desc, amount, typ]], columns=COLUMNS)
        df = pd.concat([df, row], ignore_index=True)
        save_df(df)

        # reset inputs
        self.desc_var.set("")
        self.amount_var.set("")
        messagebox.showinfo("Added", "Entry saved!")

        # live update the open view window
        self.refresh_view_entries()

    def view_entries(self):
        # If already open, just bring to front and refresh
        if self.view_win is not None and self.view_win.winfo_exists():
            self.view_win.deiconify()
            self.view_win.lift()
            self.refresh_view_entries()
            return

        # Create the view window
        win = tk.Toplevel(self)
        win.title("View Entries")
        win.geometry("880x520+300+240")
        win.minsize(600, 340)
        self.view_win = win

        # grid layout: top bar, text area grows, bottom bar fixed
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=0)   # top bar
        win.rowconfigure(1, weight=1)   # text area
        win.rowconfigure(2, weight=0)   # bottom bar

        # -------- Top bar (Sort + Save/Open) --------
        top_bar = ttk.Frame(win)
        top_bar.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 4))

        # grid columns
        for c in range(6):
            top_bar.columnconfigure(c, weight=0)
        top_bar.columnconfigure(3, weight=1)  # spacer before Save/Open

        ttk.Label(top_bar, text="Sort by:").grid(row=0, column=0, padx=(0, 6))

        self.sort_field_var = tk.StringVar(value="Date")
        self.sort_order_var = tk.StringVar(value="Newest → Oldest")

        field_cb = ttk.Combobox(
            top_bar, state="readonly", width=10,
            values=["Date", "Amount"], textvariable=self.sort_field_var
        )
        field_cb.grid(row=0, column=1, padx=(0, 10))

        order_cb = ttk.Combobox(
            top_bar, state="readonly", width=18,
            values=["Newest → Oldest", "Oldest → Newest"], textvariable=self.sort_order_var
        )
        order_cb.grid(row=0, column=2, padx=(0, 10))

        # spacer (column 3)

        ttk.Button(top_bar, text="Save Entries", command=self.save_entries_as)\
            .grid(row=0, column=4, padx=(0, 6))
        ttk.Button(top_bar, text="Open Entries", command=self.open_entries_from_file)\
            .grid(row=0, column=5)

        def on_field_change(_=None):
            # swap available order options depending on field
            if self.sort_field_var.get() == "Amount":
                order_cb["values"] = ["Highest → Lowest", "Lowest → Highest"]
                if self.sort_order_var.get() not in order_cb["values"]:
                    self.sort_order_var.set("Highest → Lowest")
            else:
                order_cb["values"] = ["Newest → Oldest", "Oldest → Newest"]
                if self.sort_order_var.get() not in order_cb["values"]:
                    self.sort_order_var.set("Newest → Oldest")
            self.refresh_view_entries()

        def on_order_change(_=None):
            self.refresh_view_entries()

        field_cb.bind("<<ComboboxSelected>>", on_field_change)
        order_cb.bind("<<ComboboxSelected>>", on_order_change)

        # -------- Scrollable text area (row 1)
        text_frame = ttk.Frame(win)
        text_frame.grid(row=1, column=0, sticky="nsew")
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)

        text = tk.Text(text_frame, wrap="word")
        yscroll = ttk.Scrollbar(text_frame, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=yscroll.set)
        text.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        self.view_text = text

        # -------- Bottom button bar (row 2)
        btn_bar = ttk.Frame(win)
        btn_bar.grid(row=2, column=0, sticky="ew", padx=8, pady=8)
        btn_bar.columnconfigure((0, 1), weight=1)

        ttk.Button(
            btn_bar,
            text="Generate Excel Sheet",
            command=self.generate_excel
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))

        ttk.Button(
            btn_bar,
            text="Clear Entries (Wipe Data)",
            command=self._clear_entries_keep_window  # wipes saved CSV, keeps window open
        ).grid(row=0, column=1, sticky="ew", padx=(4, 0))

        # Make the window X do the SAME wipe as the Clear button, then close
        def on_close():
            self._clear_entries(close_after=True)

        win.protocol("WM_DELETE_WINDOW", on_close)

        # initial render
        self.refresh_view_entries()

    # ----- Save/Open -----
    def save_entries_as(self):
        """Save current entries to a user-chosen file (.csv, .xlsx, .json)."""
        df = load_df()
        if df.empty:
            messagebox.showinfo("No Data", "No entries to save.")
            return

        path = filedialog.asksaveasfilename(
            title="Save Entries As",
            defaultextension=".csv",
            filetypes=[
                ("CSV file", "*.csv"),
                ("Excel Workbook", "*.xlsx"),
                ("JSON file", "*.json"),
            ],
            initialfile="entries.csv"
        )
        if not path:
            return

        try:
            ext = Path(path).suffix.lower()
            if ext == ".csv":
                normalize_entries(df).to_csv(path, index=False)
            elif ext == ".xlsx":
                norm = normalize_entries(df)
                with pd.ExcelWriter(path, engine="openpyxl", mode="w") as xw:
                    norm.to_excel(xw, index=False, sheet_name="Entries")
                    summary = (norm.groupby("type", as_index=False)["amount"].sum())
                    summary.to_excel(xw, index=False, sheet_name="Summary")
            elif ext == ".json":
                normalize_entries(df).to_json(path, orient="records", indent=2)
            else:
                messagebox.showwarning("Unsupported Type", "Please choose .csv, .xlsx, or .json.")
                return
            messagebox.showinfo("Saved", f"Entries saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Save Error", str(e))

    def open_entries_from_file(self):
        """Open entries from a previously saved file (.csv, .xlsx, .json) and replace current saved entries."""
        path = filedialog.askopenfilename(
            title="Open Entries",
            filetypes=[
                ("Entries files", "*.csv *.xlsx *.json"),
                ("CSV", "*.csv"),
                ("Excel", "*.xlsx"),
                ("JSON", "*.json"),
                ("All files", "*.*"),
            ]
        )
        if not path:
            return

        try:
            ext = Path(path).suffix.lower()
            if ext == ".csv":
                df = pd.read_csv(path)
            elif ext == ".xlsx":
                # prefer "Entries" sheet if present
                xl = pd.ExcelFile(path)
                sheet = "Entries" if "Entries" in xl.sheet_names else xl.sheet_names[0]
                df = pd.read_excel(path, sheet_name=sheet)
            elif ext == ".json":
                df = pd.read_json(path)
            else:
                messagebox.showwarning("Unsupported Type", "Please choose a .csv, .xlsx, or .json file.")
                return

            # Validate/normalize
            missing = [c for c in COLUMNS if c not in df.columns]
            if missing:
                messagebox.showerror("Invalid File", f"Missing required columns: {missing}")
                return

            df = normalize_entries(df)
            save_df(df)  # replace current saved entries
            self.refresh_view_entries()
            messagebox.showinfo("Loaded", f"Entries loaded from:\n{path}")
        except Exception as e:
            messagebox.showerror("Open Error", str(e))

    # ----- Clear/Wipe logic -----
    def _clear_entries_keep_window(self):
        """Clear all saved entries, keep the view window open."""
        self._clear_entries(close_after=False)

    def _clear_entries(self, close_after: bool):
        """Wipe persisted entries and clear the display; optionally close window."""
        ok = messagebox.askyesno(
            "Confirm",
            "This will delete ALL saved entries and cannot be undone.\nProceed?",
            parent=self.view_win if self.view_win and self.view_win.winfo_exists() else None
        )
        if not ok:
            return

        try:
            wipe_saved_entries()
        except Exception as e:
            messagebox.showerror("Error", f"Couldn't clear saved entries:\n{e}")
            return

        if self.view_text and self.view_text.winfo_exists():
            self.view_text.config(state="normal")
            self.view_text.delete("1.0", "end")
            self.view_text.insert("1.0", "No entries.\n")
            self.view_text.config(state="disabled")

        if close_after and self.view_win and self.view_win.winfo_exists():
            win = self.view_win
            self.view_win = None
            self.view_text = None
            self.sort_field_var = None
            self.sort_order_var = None
            try:
                win.destroy()
            except Exception:
                pass

    # ----- Sorting + render -----
    def _sorted_df_for_view(self) -> pd.DataFrame:
        """Return the persisted df sorted per current UI selection."""
        df = load_df().copy()
        if df.empty:
            return df

        df["amount"] = pd.to_numeric(df["amount"], errors="coerce").fillna(0.0)
        df["date_dt"] = pd.to_datetime(df["date"], errors="coerce")

        field = self.sort_field_var.get() if self.sort_field_var else "Date"
        order = self.sort_order_var.get() if self.sort_order_var else "Newest → Oldest"

        if field == "Amount":
            ascending = (order == "Lowest → Highest")
            df.sort_values(["amount", "date_dt"], ascending=[ascending, False], inplace=True, na_position="last")
        else:
            ascending = (order == "Oldest → Newest")
            df.sort_values(["date_dt", "amount"], ascending=[ascending, False], inplace=True, na_position="last")
        return df

    def refresh_view_entries(self):
        """Re-render the text in the open View Entries window (if it exists)."""
        if not (self.view_win and self.view_win.winfo_exists() and
                self.view_text and self.view_text.winfo_exists()):
            return

        df = self._sorted_df_for_view()

        t = self.view_text
        t.config(state="normal")
        t.delete("1.0", "end")

        if df.empty:
            t.insert("1.0", "No entries.\n")
        else:
            def fmt_row(r):
                d = "" if pd.isna(r["date_dt"]) else r["date_dt"].strftime("%y-%m-%d")
                return f"Date: {d} | Description:{r['description']} | Amount:{float(r['amount']):.2f} | Type: {r['type']}"
            lines = [fmt_row(r) for _, r in df.iterrows()]
            total_income = df.loc[df["type"].eq("Income"), "amount"].astype(float).sum()
            total_expense = df.loc[df["type"].eq("Expense"), "amount"].astype(float).sum()
            net = total_income - total_expense

            t.insert("1.0", "\n".join(lines) + "\n\n")
            t.insert("end", f"Total Income: {total_income:.2f}\n")
            t.insert("end", f"Total Expense: {total_expense:.2f}\n")
            t.insert("end", f"Net: {net:.2f}\n")

        t.config(state="disabled")

    # ----- Excel generation / append -----
    def generate_excel(self):
        """
        Create or update MyBudget.xlsx in OUTPUT_DIR.
        - If the workbook is OPEN in Excel: append via COM (no file lock issues).
        - Else: read/append with pandas + openpyxl (with de-dup) and save.
        """
        try:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            out_path = OUTPUT_DIR / "MyBudget.xlsx"

            # current entries from CSV
            csv_df = load_df()
            if csv_df.empty:
                messagebox.showinfo("No Data", "No entries to write.")
                return

            # 1) Try COM path (only works if the workbook is open in Excel)
            if out_path.exists():
                try:
                    if _append_to_open_excel(out_path, csv_df):
                        messagebox.showinfo("Excel Updated", f"Appended to open workbook:\n{out_path}")
                        return
                except Exception:
                    pass  # fall back to normal writer

            # 2) Normal writer path (workbook closed or COM unavailable)
            csv_df = normalize_entries(csv_df)
            if out_path.exists():
                try:
                    existing = pd.read_excel(out_path, sheet_name="Entries")
                    existing = normalize_entries(existing)
                    combined = pd.concat([existing, csv_df], ignore_index=True)
                    combined = combined.drop_duplicates(subset=COLUMNS, keep="last")
                except Exception:
                    combined = csv_df
            else:
                combined = csv_df

            summary = (combined
                       .assign(amount=pd.to_numeric(combined["amount"], errors="coerce").fillna(0.0))
                       .groupby("type", as_index=False)["amount"].sum())

            with pd.ExcelWriter(out_path, engine="openpyxl", mode="w") as xw:
                combined.to_excel(xw, index=False, sheet_name="Entries")
                summary.to_excel(xw, index=False, sheet_name="Summary")

            messagebox.showinfo("Excel Updated", f"Saved to:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Couldn't update Excel file:\n{e}")

if __name__ == "__main__":
    # Crisp fonts on Windows if available
    try:
        from ctypes import windll  # type: ignore
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = BudgetTrackerApp()
    app.mainloop()
