import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import pandas as pd
import mysql.connector
import re


DB_CONFIG = {
    "host": "127.0.0.1",
    "port": 3306,
    "user": "test",
    "password": "test@123",
    "database": "testdb",
}

EXPECTED_COLUMNS = [
    "User ID",
    "First Name",
    "Last Name",
    "Email",
    "Role",
    "Registration Date",
    "Status",
]

COLUMN_TYPE_MAP = {
    "User ID": "INT",
    "First Name": "VARCHAR(100)",
    "Last Name": "VARCHAR(100)",
    "Email": "VARCHAR(255)",
    "Role": "VARCHAR(100)",
    "Registration Date": "DATE",
    "Status": "VARCHAR(50)",
}


def sanitise_table_name(filename: str) -> str:
    name = os.path.splitext(filename)[0]
    name = re.sub(r"[^a-zA-Z0-9_]", "_", name)
    if name[0].isdigit():
        name = "_" + name
    return name[:64]


def load_excel(path: str) -> pd.DataFrame:
    df = pd.read_excel(path)
    missing = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns in Excel: {missing}")
    return df[EXPECTED_COLUMNS]


def insert_into_db(df: pd.DataFrame, table_name: str) -> int:
    conn = mysql.connector.connect(**DB_CONFIG)
    cur = conn.cursor()

    col_defs = ", ".join(
        f"`{col}` {COLUMN_TYPE_MAP[col]}" for col in EXPECTED_COLUMNS
    )
    cur.execute(
        f"CREATE TABLE IF NOT EXISTS `{table_name}` ({col_defs})"
    )

    placeholders = ", ".join(["%s"] * len(EXPECTED_COLUMNS))
    col_names = ", ".join(f"`{c}`" for c in EXPECTED_COLUMNS)
    insert_sql = f"INSERT INTO `{table_name}` ({col_names}) VALUES ({placeholders})"

    rows = []
    for _, row in df.iterrows():
        values = []
        for col in EXPECTED_COLUMNS:
            val = row[col]
            if pd.isna(val):
                values.append(None)
            elif col == "Registration Date":
                values.append(str(val)[:10])
            else:
                values.append(val)
        rows.append(tuple(values))

    cur.executemany(insert_sql, rows)
    conn.commit()
    inserted = cur.rowcount
    cur.close()
    conn.close()
    return inserted


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("User Data Importer")
        self.resizable(False, False)
        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 12, "pady": 6}

        frame_file = tk.LabelFrame(self, text="Excel File", **pad)
        frame_file.grid(row=0, column=0, columnspan=3, sticky="ew", **pad)

        self.path_var = tk.StringVar()
        tk.Entry(frame_file, textvariable=self.path_var, width=55, state="readonly").pack(
            side="left", padx=(4, 6)
        )
        tk.Button(frame_file, text="Browse…", command=self._browse).pack(side="left")

        frame_db = tk.LabelFrame(self, text="Database Connection", **pad)
        frame_db.grid(row=1, column=0, columnspan=3, sticky="ew", **pad)

        labels = ["Host", "Port", "Username", "Password", "Database"]
        defaults = [DB_CONFIG["host"], str(DB_CONFIG["port"]), DB_CONFIG["user"],
                    DB_CONFIG["password"], DB_CONFIG["database"]]
        self.db_vars = {}
        for i, (label, default) in enumerate(zip(labels, defaults)):
            tk.Label(frame_db, text=label + ":").grid(row=i, column=0, sticky="e", padx=4, pady=2)
            var = tk.StringVar(value=default)
            show = "*" if label == "Password" else ""
            tk.Entry(frame_db, textvariable=var, width=30, show=show).grid(
                row=i, column=1, sticky="w", padx=4, pady=2
            )
            self.db_vars[label.lower()] = var

        self.status_var = tk.StringVar(value="Select an Excel file to begin.")
        tk.Label(self, textvariable=self.status_var, wraplength=420, justify="left").grid(
            row=2, column=0, columnspan=3, **pad
        )

        self.progress = ttk.Progressbar(self, mode="indeterminate", length=440)
        self.progress.grid(row=3, column=0, columnspan=3, **pad)

        self.import_btn = tk.Button(
            self, text="Import to Database", command=self._import, state="disabled",
            bg="#2563eb", fg="white", padx=10, pady=4
        )
        self.import_btn.grid(row=4, column=0, columnspan=3, pady=(4, 12))

    def _browse(self):
        path = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if not path:
            return
        self.path_var.set(path)
        self.status_var.set(f"File selected: {os.path.basename(path)}")
        self.import_btn.config(state="normal")

    def _import(self):
        path = self.path_var.get()
        if not path:
            messagebox.showwarning("No file", "Please select an Excel file first.")
            return

        # Update DB_CONFIG from UI fields
        DB_CONFIG["host"] = self.db_vars["host"].get()
        DB_CONFIG["port"] = int(self.db_vars["port"].get())
        DB_CONFIG["user"] = self.db_vars["username"].get()
        DB_CONFIG["password"] = self.db_vars["password"].get()
        DB_CONFIG["database"] = self.db_vars["database"].get()

        self.import_btn.config(state="disabled")
        self.progress.start(10)
        self.status_var.set("Reading Excel file…")
        self.update_idletasks()

        try:
            df = load_excel(path)
            table_name = sanitise_table_name(os.path.basename(path))
            self.status_var.set(f"Connecting to database and writing to table '{table_name}'…")
            self.update_idletasks()
            inserted = insert_into_db(df, table_name)
            self.progress.stop()
            self.status_var.set(
                f"Done! {inserted} row(s) inserted into '{DB_CONFIG['database']}.{table_name}'."
            )
            messagebox.showinfo(
                "Success",
                f"{inserted} row(s) successfully imported into table '{table_name}'.",
            )
        except ValueError as exc:
            self.progress.stop()
            self.status_var.set(f"Error: {exc}")
            messagebox.showerror("Validation Error", str(exc))
        except mysql.connector.Error as exc:
            self.progress.stop()
            self.status_var.set(f"Database error: {exc}")
            messagebox.showerror("Database Error", str(exc))
        except Exception as exc:
            self.progress.stop()
            self.status_var.set(f"Unexpected error: {exc}")
            messagebox.showerror("Error", str(exc))
        finally:
            self.import_btn.config(state="normal")


if __name__ == "__main__":
    App().mainloop()
