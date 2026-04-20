"""Build-time script: convert the Excel workbook to a JSON seed file for the static site.

Run this whenever `Accounting_System_Styled.xlsx` changes:

    python build_static.py

Output: docs/data/seed.json
"""
import json
import os
from datetime import datetime, date, timedelta

import pandas as pd
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(ROOT, "Accounting_System_Styled.xlsx")
OUT_DIR = os.path.join(ROOT, "docs", "data")
OUT_FILE = os.path.join(OUT_DIR, "seed.json")


def load_accounts():
    df = pd.read_excel(EXCEL_FILE, sheet_name="Accounts Codes (2)", header=None)
    df.columns = ["code", "name"]
    df = df.dropna(subset=["code"])
    df = df[df["code"] != "code"]
    df["code"] = df["code"].astype(str).str.strip()
    df["name"] = df["name"].astype(str).str.strip()
    return df.to_dict("records")


def load_entries():
    wb = load_workbook(EXCEL_FILE, data_only=True)
    ws = wb["Entry"]
    entries = []
    header_row = None
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if row[0] == "Date":
            header_row = i
            break
    if not header_row:
        return []

    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if row[0] is None and row[1] is None:
            continue
        date_val = row[0]
        if isinstance(date_val, (int, float)):
            try:
                date_val = (datetime(1899, 12, 30) + timedelta(days=int(date_val))).strftime("%Y-%m-%d")
            except Exception:
                date_val = str(date_val)
        elif isinstance(date_val, (datetime, date)):
            date_val = date_val.strftime("%Y-%m-%d")

        code = str(row[1]).strip() if row[1] is not None else ""
        entries.append({
            "date": date_val or "",
            "code": code,
            "dr": float(row[3]) if row[3] else 0,
            "cr": float(row[4]) if row[4] else 0,
            "journal_no": row[5] or "",
            "explanation": row[6] or "",
            "cost_centre": row[7] or "",
        })
    return entries


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    accounts = load_accounts()
    entries = load_entries()
    payload = {
        "accounts": accounts,
        "entries": entries,
        "generated_at": datetime.utcnow().isoformat() + "Z",
    }
    with open(OUT_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"Wrote {len(accounts)} accounts and {len(entries)} entries to {OUT_FILE}")


if __name__ == "__main__":
    main()
