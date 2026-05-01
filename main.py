from __future__ import annotations

import re
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pandas as pd


APP_TITLE = "Business Admin Coordinator"
OUTPUT_DIR = "business_admin_outputs"


@dataclass(frozen=True)
class ColumnMatch:
    canonical: str
    actual: str | None


def read_table(path: Path) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path)
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path)
    raise ValueError("Choose a CSV or Excel file.")


def output_path(source: Path, label: str) -> Path:
    folder = source.parent / OUTPUT_DIR
    folder.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return folder / f"{label}_{stamp}.xlsx"


def text_output_path(source: Path, label: str) -> Path:
    folder = source.parent / OUTPUT_DIR
    folder.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return folder / f"{label}_{stamp}.txt"


def normalize_name(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value).strip().lower())


def find_column(df: pd.DataFrame, names: list[str]) -> ColumnMatch:
    normalized = {normalize_name(column): column for column in df.columns}
    for name in names:
        direct = normalized.get(normalize_name(name))
        if direct:
            return ColumnMatch(name, direct)

    tokens = [normalize_name(name) for name in names]
    for column in df.columns:
        normalized_column = normalize_name(column)
        if any(token and token in normalized_column for token in tokens):
            return ColumnMatch(names[0], column)

    return ColumnMatch(names[0], None)


def compact_text(series: pd.Series) -> pd.Series:
    return series.astype("string").fillna("").str.strip().str.replace(r"\s+", " ", regex=True)


def money(series: pd.Series) -> pd.Series:
    cleaned = (
        series.astype("string")
        .fillna("")
        .str.replace(r"[£$€,]", "", regex=True)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


def parse_dates(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce", dayfirst=True, format="mixed")


def write_workbook(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, data in sheets.items():
            safe_name = sheet_name[:31]
            data.to_excel(writer, sheet_name=safe_name, index=False)


def summary_frame(items: dict[str, object]) -> pd.DataFrame:
    return pd.DataFrame({"Metric": list(items.keys()), "Value": list(items.values())})


def validate_sales_orders(source: Path) -> Path:
    df = read_table(source)
    working = df.copy()

    columns = {
        "order_id": find_column(df, ["order id", "order number", "sales order", "so number", "reference"]),
        "customer": find_column(df, ["customer", "account", "company", "client", "organisation"]),
        "amount": find_column(df, ["amount", "value", "revenue", "total", "order value", "price"]),
        "status": find_column(df, ["status", "stage", "order status"]),
        "start_date": find_column(df, ["start date", "effective date", "order date", "created date"]),
        "po_number": find_column(df, ["po number", "purchase order", "po"]),
    }

    issues: list[dict[str, object]] = []

    def add_issue(row_number: int, severity: str, field: str, issue: str) -> None:
        issues.append(
            {
                "Row": row_number,
                "Severity": severity,
                "Field": field,
                "Issue": issue,
            }
        )

    for key in ["order_id", "customer", "amount"]:
        if columns[key].actual is None:
            add_issue(0, "High", columns[key].canonical, "Required column not found")

    if columns["order_id"].actual:
        order_values = compact_text(working[columns["order_id"].actual])
        missing = order_values.eq("")
        duplicated = order_values.ne("") & order_values.duplicated(keep=False)
        for idx in working.index[missing]:
            add_issue(idx + 2, "High", columns["order_id"].actual, "Missing order reference")
        for idx in working.index[duplicated]:
            add_issue(idx + 2, "High", columns["order_id"].actual, "Duplicate order reference")

    if columns["customer"].actual:
        customers = compact_text(working[columns["customer"].actual])
        for idx in working.index[customers.eq("")]:
            add_issue(idx + 2, "High", columns["customer"].actual, "Missing customer/account")

    if columns["amount"].actual:
        amounts = money(working[columns["amount"].actual])
        working["Validated Amount"] = amounts
        bad_amounts = amounts.isna() | amounts.lt(0)
        for idx in working.index[bad_amounts]:
            add_issue(idx + 2, "High", columns["amount"].actual, "Amount is missing, invalid, or negative")

    if columns["start_date"].actual:
        dates = parse_dates(working[columns["start_date"].actual])
        working["Validated Date"] = dates.dt.date
        for idx in working.index[dates.isna() & working[columns["start_date"].actual].notna()]:
            add_issue(idx + 2, "Medium", columns["start_date"].actual, "Date could not be parsed")

    if columns["po_number"].actual:
        po_values = compact_text(working[columns["po_number"].actual])
        for idx in working.index[po_values.eq("")]:
            add_issue(idx + 2, "Medium", columns["po_number"].actual, "Purchase order not recorded")

    issue_df = pd.DataFrame(issues)
    clean_df = working if issue_df.empty else working.drop(index=issue_df.loc[issue_df["Row"] > 1, "Row"].sub(2).unique(), errors="ignore")
    output = output_path(source, "validated_sales_orders")
    write_workbook(
        output,
        {
            "Summary": summary_frame(
                {
                    "Input rows": len(df),
                    "Clean rows": len(clean_df),
                    "Issues found": len(issue_df),
                    "Required columns missing": sum(1 for key in ["order_id", "customer", "amount"] if columns[key].actual is None),
                }
            ),
            "Clean Orders": clean_df,
            "Review Issues": issue_df,
            "Original Data": df,
        },
    )
    return output


def generate_weekly_report(source: Path) -> Path:
    df = read_table(source)
    working = df.copy()

    amount_col = find_column(df, ["amount", "value", "revenue", "total", "order value", "price"]).actual
    status_col = find_column(df, ["status", "stage", "order status", "case status"]).actual
    owner_col = find_column(df, ["owner", "account owner", "sales rep", "team", "assigned to"]).actual
    date_col = find_column(df, ["created date", "order date", "close date", "start date", "updated date"]).actual

    total_revenue = 0
    if amount_col:
        working["Report Amount"] = money(working[amount_col])
        total_revenue = working["Report Amount"].sum(skipna=True)

    sheets: dict[str, pd.DataFrame] = {
        "Summary": summary_frame(
            {
                "Input rows": len(df),
                "Total revenue/value": round(float(total_revenue), 2),
                "Status column": status_col or "Not found",
                "Owner/team column": owner_col or "Not found",
                "Date column": date_col or "Not found",
            }
        )
    }

    if status_col:
        sheets["By Status"] = (
            working.groupby(status_col, dropna=False)
            .agg(Records=(status_col, "size"), Value=("Report Amount", "sum") if amount_col else (status_col, "size"))
            .reset_index()
        )

    if owner_col:
        aggregations = {"Records": (owner_col, "size")}
        if amount_col:
            aggregations["Value"] = ("Report Amount", "sum")
        sheets["By Owner Team"] = working.groupby(owner_col, dropna=False).agg(**aggregations).reset_index()

    if date_col:
        dates = parse_dates(working[date_col])
        weekly = working.assign(Week=dates.dt.to_period("W").astype("string"))
        weekly = weekly[dates.notna()]
        if not weekly.empty:
            aggregations = {"Records": ("Week", "size")}
            if amount_col:
                aggregations["Value"] = ("Report Amount", "sum")
            sheets["By Week"] = weekly.groupby("Week").agg(**aggregations).reset_index()

    sheets["Source Data"] = working
    output = output_path(source, "weekly_kpi_report")
    write_workbook(output, sheets)
    return output


def clean_crm_data(source: Path) -> Path:
    df = read_table(source)
    cleaned = df.copy()

    for column in cleaned.select_dtypes(include=["object", "string"]).columns:
        cleaned[column] = compact_text(cleaned[column])

    email_col = find_column(cleaned, ["email", "email address", "contact email"]).actual
    phone_col = find_column(cleaned, ["phone", "telephone", "mobile"]).actual
    account_col = find_column(cleaned, ["account", "company", "customer", "client", "organisation"]).actual

    if email_col:
        cleaned[email_col] = cleaned[email_col].str.lower()
    if phone_col:
        cleaned[phone_col] = cleaned[phone_col].astype("string").str.replace(r"[^\d+]", "", regex=True)

    duplicate_mask = pd.Series(False, index=cleaned.index)
    if email_col:
        duplicate_mask |= cleaned[email_col].ne("") & cleaned[email_col].duplicated(keep=False)
    if account_col:
        account_key = cleaned[account_col].str.lower()
        duplicate_mask |= account_key.ne("") & account_key.duplicated(keep=False)

    issues: list[dict[str, object]] = []
    for idx, row in cleaned.iterrows():
        if email_col and row[email_col] and not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", str(row[email_col])):
            issues.append({"Row": idx + 2, "Field": email_col, "Issue": "Email format looks invalid"})
        if account_col and not row[account_col]:
            issues.append({"Row": idx + 2, "Field": account_col, "Issue": "Missing account/customer"})

    output = output_path(source, "cleaned_crm_data")
    write_workbook(
        output,
        {
            "Summary": summary_frame(
                {
                    "Input rows": len(df),
                    "Potential duplicates": int(duplicate_mask.sum()),
                    "Quality issues": len(issues),
                    "Email column": email_col or "Not found",
                    "Account column": account_col or "Not found",
                }
            ),
            "Cleaned Data": cleaned,
            "Duplicate Review": cleaned[duplicate_mask],
            "Quality Issues": pd.DataFrame(issues),
            "Original Data": df,
        },
    )
    return output


def create_followup_drafts(source: Path) -> Path:
    df = read_table(source)
    customer_col = find_column(df, ["customer", "account", "company", "client", "organisation"]).actual
    contact_col = find_column(df, ["contact", "contact name", "name"]).actual
    email_col = find_column(df, ["email", "email address", "contact email"]).actual
    po_col = find_column(df, ["po number", "purchase order", "po"]).actual
    docs_col = find_column(df, ["documentation", "docs", "supplier form", "tender", "forms"]).actual
    order_col = find_column(df, ["order id", "order number", "sales order", "reference"]).actual

    drafts: list[str] = []
    for _, row in df.iterrows():
        missing_po = po_col is not None and not str(row.get(po_col, "")).strip()
        missing_docs = docs_col is not None and str(row.get(docs_col, "")).strip().lower() in {"", "missing", "needed", "required", "no", "pending"}
        if not missing_po and not missing_docs:
            continue

        customer = str(row.get(customer_col, "your organisation")).strip() if customer_col else "your organisation"
        contact = str(row.get(contact_col, "")).strip() if contact_col else ""
        email = str(row.get(email_col, "")).strip() if email_col else ""
        order = str(row.get(order_col, "")).strip() if order_col else ""

        needed = []
        if missing_po:
            needed.append("purchase order")
        if missing_docs:
            needed.append("supporting documentation")

        greeting = f"Hi {contact}," if contact else "Hi,"
        subject = f"Follow-up: {', '.join(needed).title()}"
        if order:
            subject += f" for {order}"
        drafts.append(
            "\n".join(
                [
                    f"To: {email or '[add email]'}",
                    f"Subject: {subject}",
                    "",
                    greeting,
                    "",
                    f"I am following up on the order for {customer}. Please could you send over the {', '.join(needed)} when convenient?",
                    "",
                    "Once received, I will update our records and keep the order moving.",
                    "",
                    "Kind regards,",
                    "[Your name]",
                    "",
                    "-" * 72,
                    "",
                ]
            )
        )

    output = text_output_path(source, "followup_drafts")
    output.write_text("".join(drafts) if drafts else "No follow-ups found from the available columns.\n", encoding="utf-8")
    return output


class BusinessAdminApp:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(APP_TITLE)
        self.root.geometry("720x460")
        self.root.minsize(620, 420)
        self.status = tk.StringVar(value="Choose a workflow and select a CSV or Excel file.")
        self._build()

    def _build(self) -> None:
        frame = ttk.Frame(self.root, padding=18)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text=APP_TITLE, font=("Arial", 18, "bold")).pack(anchor="w")
        ttk.Label(
            frame,
            text="Local spreadsheet automation for order checks, weekly reporting, CRM cleanup, and follow-up drafts.",
            wraplength=660,
        ).pack(anchor="w", pady=(4, 16))

        actions = ttk.Frame(frame)
        actions.pack(fill="x")

        self._button(actions, "Validate Sales Orders", self.process_orders, 0, 0)
        self._button(actions, "Generate Weekly KPI Report", self.generate_report, 0, 1)
        self._button(actions, "Clean CRM Data", self.clean_data, 1, 0)
        self._button(actions, "Create Follow-up Drafts", self.followups, 1, 1)

        for column in range(2):
            actions.columnconfigure(column, weight=1, uniform="actions")

        ttk.Separator(frame).pack(fill="x", pady=18)
        ttk.Label(frame, textvariable=self.status, wraplength=660).pack(anchor="w")
        ttk.Label(
            frame,
            text=f"Outputs are saved beside the selected file in ./{OUTPUT_DIR}. No emails are sent automatically.",
            wraplength=660,
        ).pack(anchor="w", pady=(10, 0))

    def _button(self, parent: ttk.Frame, text: str, command, row: int, column: int) -> None:
        button = ttk.Button(parent, text=text, command=command)
        button.grid(row=row, column=column, sticky="ew", padx=6, pady=6, ipady=10)

    def choose_file(self) -> Path | None:
        filename = filedialog.askopenfilename(filetypes=[("Spreadsheet files", "*.csv *.xlsx *.xlsm *.xls")])
        return Path(filename) if filename else None

    def run_workflow(self, label: str, workflow) -> None:
        source = self.choose_file()
        if not source:
            return

        try:
            self.status.set(f"Running {label} for {source.name}...")
            self.root.update_idletasks()
            output = workflow(source)
        except Exception as exc:
            self.status.set(f"{label} failed: {exc}")
            messagebox.showerror(label, str(exc))
            return

        self.status.set(f"{label} complete: {output}")
        messagebox.showinfo(label, f"Created:\n{output}")

    def process_orders(self) -> None:
        self.run_workflow("Sales order validation", validate_sales_orders)

    def generate_report(self) -> None:
        self.run_workflow("Weekly KPI report", generate_weekly_report)

    def clean_data(self) -> None:
        self.run_workflow("CRM cleanup", clean_crm_data)

    def followups(self) -> None:
        self.run_workflow("Follow-up draft generation", create_followup_drafts)

    def run(self) -> None:
        self.root.mainloop()


if __name__ == "__main__":
    BusinessAdminApp().run()
