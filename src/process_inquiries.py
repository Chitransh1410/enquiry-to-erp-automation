"""
process_inquiries.py
--------------------
Posts salesmen's daily enquiry workbooks (Inquiry_<Salesman>.xlsx) into the
Master Inquiry Register that feeds ERP entry.

Rules (same as the Claude skill in ../skill/SKILL.md):
  1. Duplicate Inquiry No already in the Register  -> skip, count as duplicate
  2. Customer not in the Customers sheet           -> Exceptions: "New customer, code needed"
  3. Item code blank                                -> Exceptions: "Item code missing"
  4. Qty zero or blank                              -> Exceptions: "Qty is zero"
  The first failing rule wins.

Clean rows go to the first empty Register row with Status "Open" and a live
formula for Inquiry Value (=IF(I{r}="","",I{r}*K{r})) -- never a typed value.

Usage:
  python src/process_inquiries.py --register sample_data/Master_Inquiry_Register.xlsx \
         sample_data/Inquiry_*.xlsx            # preview only (dry run)
  python src/process_inquiries.py ... --commit  # write the register
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

HEADER_ROW = 4
FIRST_DATA_ROW = 5
SRC_COLS = ["Inquiry Date", "Inquiry No", "Customer Name", "Item Code", "Item Description",
            "Qty", "Unit", "Target Price (AED/unit)", "Required Date", "Remarks"]
# Register layout (A..O)
REG = {"entry_no": 1, "entry_date": 2, "inquiry_no": 3, "customer": 4, "cust_code": 5,
       "item_code": 6, "item_desc": 7, "unit": 8, "qty": 9, "salesman": 10, "price": 11,
       "value": 12, "required": 13, "remarks": 14, "status": 15}
DATE_FMT = "dd-mmm-yyyy"


def norm(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().casefold()


@dataclass
class Result:
    entered: list = field(default_factory=list)
    exceptions: list = field(default_factory=list)
    duplicates: list = field(default_factory=list)


def read_salesman_file(path: Path):
    salesman = re.sub(r"^Inquiry_", "", path.stem)
    ws = load_workbook(path, data_only=True)["Inquiries"]
    headers = [c.value for c in ws[HEADER_ROW]]
    idx = {h: i for i, h in enumerate(headers) if h}
    missing = [c for c in SRC_COLS if c not in idx]
    if missing:
        raise ValueError(f"{path.name}: missing columns {missing}")
    for row in ws.iter_rows(min_row=FIRST_DATA_ROW, values_only=True):
        if not any(row):
            continue
        yield salesman, {c: row[idx[c]] for c in SRC_COLS}


def process(register: Path, files: list[Path], today: dt.date, commit: bool) -> Result:
    wb = load_workbook(register)  # keep formulas
    reg, cust, exc = wb["Register"], wb["Customers"], wb["Exceptions"]

    codes = {norm(r[1]): r[0] for r in cust.iter_rows(min_row=2, values_only=True) if r[0]}
    existing = {str(r[REG["inquiry_no"] - 1]).strip() for r in reg.iter_rows(min_row=2, values_only=True)
                if r[REG["inquiry_no"] - 1]}
    last_entry = max([r[0] for r in reg.iter_rows(min_row=2, values_only=True) if isinstance(r[0], (int, float))] or [0])
    next_row = next((r for r in range(2, reg.max_row + 2) if reg.cell(r, REG["inquiry_no"]).value in (None, "")), reg.max_row + 1)

    res = Result()
    for f in files:
        for salesman, row in read_salesman_file(f):
            inq = str(row["Inquiry No"] or "").strip()
            if inq in existing:
                res.duplicates.append((inq, salesman)); continue
            code = codes.get(norm(row["Customer Name"]))
            reason = None
            if code is None:
                reason = "New customer, code needed"
            elif not str(row["Item Code"] or "").strip():
                reason = "Item code missing"
            elif not row["Qty"]:
                reason = "Qty is zero"
            if reason:
                res.exceptions.append((today, inq, salesman, row["Customer Name"], reason)); continue
            last_entry += 1
            existing.add(inq)
            res.entered.append((next_row, last_entry, inq, salesman, row, code))
            next_row += 1

    if commit:
        for r, entry_no, inq, salesman, row, code in res.entered:
            vals = {"entry_no": entry_no, "entry_date": today, "inquiry_no": inq, "customer": row["Customer Name"],
                    "cust_code": code, "item_code": row["Item Code"], "item_desc": row["Item Description"],
                    "unit": row["Unit"], "qty": row["Qty"], "salesman": salesman,
                    "price": row["Target Price (AED/unit)"], "required": row["Required Date"],
                    "remarks": row["Remarks"], "status": "Open"}
            for k, v in vals.items():
                cell = reg.cell(r, REG[k], v)
                if isinstance(v, (dt.date, dt.datetime)):
                    cell.number_format = DATE_FMT
            reg.cell(r, REG["value"], f'=IF(I{r}="","",I{r}*K{r})')
        erow = exc.max_row + 1
        for e in res.exceptions:
            for j, v in enumerate(e, start=1):
                c = exc.cell(erow, j, v)
                if j == 1:
                    c.number_format = DATE_FMT
            erow += 1
        wb.save(register)
    return res


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+", type=Path)
    ap.add_argument("--register", type=Path, required=True)
    ap.add_argument("--commit", action="store_true", help="write the register (default: preview only)")
    ap.add_argument("--today", type=dt.date.fromisoformat, default=dt.date.today())
    a = ap.parse_args(argv)
    res = process(a.register, a.files, a.today, a.commit)
    print(f"To enter: {len(res.entered)}")
    for _, n, inq, sm, row, code in res.entered:
        print(f"  #{n}  {inq:<14} {sm:<10} {code:<8} {row['Item Code']:<12} qty {row['Qty']}")
    print(f"To Exceptions: {len(res.exceptions)}")
    for _, inq, sm, cust, why in res.exceptions:
        print(f"  {inq:<14} {sm:<10} {cust!s:<28} {why}")
    print(f"Duplicates skipped: {len(res.duplicates)}")
    print("Saved." if a.commit else "Preview only - re-run with --commit to save.")


if __name__ == "__main__":
    sys.exit(main())
