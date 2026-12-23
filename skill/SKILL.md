---
name: "process-sales-inquiries"
description: "Enter salesmen's Excel inquiry files (Inquiry_Name.xlsx) into the Master Inquiry Register, skipping duplicates and logging problem rows in Exceptions."
---

# Process sales inquiries into the Master Inquiry Register

Use when the user asks to process, enter or post today's inquiry files from salesmen into the master register.

## Inputs
- One or more salesman files named `Inquiry_<Salesman>.xlsx`. Sheet `Inquiries`, header row 4, data from row 5. Columns: Inquiry Date, Inquiry No, Customer Name, Item Code, Item Description, Qty, Unit, Target Price (AED/unit), Required Date, Remarks.
- `Master_Inquiry_Register.xlsx` with sheets `Register`, `Customers`, `Items`, `Exceptions`.
- If the user doesn't say which salesman files, ask which ones before starting.

## Rules, for every row in every salesman file
1. **Duplicate check:** if the Inquiry No already exists in Register column C, skip the row entirely. Count it as a duplicate. Do not add it to Exceptions.
2. **Customer code:** look up the Customer Name (exact match, ignoring case and extra spaces) in the `Customers` sheet and use its Customer Code. If not found, do not enter the row; add it to Exceptions with reason `New customer, code needed`.
3. **Item code blank:** do not enter; add to Exceptions with reason `Item code missing`.
4. **Qty zero or blank:** do not enter; add to Exceptions with reason `Qty is zero`.
5. If a row fails more than one check, use the first reason in the order above.

## Writing to the Register (clean rows only)
- Entry No: next number after the highest existing Entry No.
- Entry Date: today.
- Inquiry No, Customer Name, Item Code, Item Description, Qty, Unit, Target Price, Required Date, Remarks: copied from the salesman file.
- Salesman: taken from the file name (`Inquiry_Ahmed.xlsx` -> `Ahmed`).
- Customer Code: from the Customers lookup.
- Status: `Open`.
- Inquiry Value (column L): never type a value. Make sure the cell holds the formula `=IF(I{row}="","",I{row}*K{row})`.
- Write into the first empty row; keep the existing formatting and date formats (dd-mmm-yyyy).

## Exceptions sheet
Columns: Date (today), Inquiry No, Salesman, Customer Name, Reason skipped.

## Doing it
- Work on the Excel files with openpyxl (load normally, not data_only, so formulas survive). Never change the salesman files.
- Before saving, show the user a short preview: rows to be entered, rows going to Exceptions with reasons, duplicates skipped. Save only after the user confirms.
- Save the Register, then report: number entered, number sent to Exceptions (with Inquiry No and reason), number of duplicates skipped.