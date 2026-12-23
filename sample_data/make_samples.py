"""Builds synthetic demo workbooks (no real customers or prices)."""
import datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
HERE = Path(__file__).parent
SRC = ["Inquiry Date","Inquiry No","Customer Name","Item Code","Item Description","Qty","Unit","Target Price (AED/unit)","Required Date","Remarks"]
REGH = ["Entry No","Entry Date","Inquiry No","Customer Name","Customer Code","Item Code","Item Description","Unit","Qty","Salesman","Target Price","Inquiry Value","Required Date","Remarks","Status"]
bold = Font(bold=True); fill = PatternFill("solid", fgColor="DDE7F5")
def salesman(name, rows):
    wb = Workbook(); ws = wb.active; ws.title = "Inquiries"
    ws["A1"] = f"Daily enquiries - {name}"; ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "Demo data"
    for j, h in enumerate(SRC, 1):
        c = ws.cell(4, j, h); c.font = bold; c.fill = fill
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, dt.date): c.number_format = "dd-mmm-yyyy"
    wb.save(HERE / f"Inquiry_{name}.xlsx")
d = dt.date(2026, 12, 21)
salesman("Omar", [
  [d,"ENQ-1001","Harbor Builders LLC","HSG-210","Housing H-210 Grey",400,"NOS",18.5,d+dt.timedelta(14),"Site A"],
  [d,"ENQ-1002","Summit Retail Co.","CLP-029","Clip C-29 Blue",25000,"NOS",0.42,d+dt.timedelta(30),""],
  [d,"ENQ-1003","New Dunes Trading","BRK-025","Bracket B-25 Short",1200,"NOS",0.9,d+dt.timedelta(10),"First enquiry"],
  [d,"ENQ-0990","Harbor Builders LLC","PNL-160","Panel P-160 Long",80,"NOS",61,d+dt.timedelta(20),"Repeat"],
])
salesman("Leila", [
  [d,"ENQ-2001","Zenith Projects FZE","","Rail R-50 Std",600,"NOS",7.2,d+dt.timedelta(7),"Code to confirm"],
  [d,"ENQ-2002","zenith  projects fze","RAL-050","Rail R-50 Std",0,"NOS",7.2,d+dt.timedelta(7),""],
  [d,"ENQ-2003","Apex Appliances Ltd","KIT-019","Kit K-19 Service",5000,"NOS",11.0,d+dt.timedelta(21),"Monthly call-off"],
])
wb = Workbook(); ws = wb.active; ws.title = "Register"
for j, h in enumerate(REGH, 1):
    c = ws.cell(1, j, h); c.font = bold; c.fill = fill
ws.append([1, dt.date(2026,12,18), "ENQ-0990", "Harbor Builders LLC", "C1001", "PNL-160", "Panel P-160 Long", "NOS", 80, "Omar", 61, None, dt.date(2027,1,8), "", "Open"])
ws["L2"] = '=IF(I2="","",I2*K2)'
cs = wb.create_sheet("Customers"); cs.append(["Customer Code","Customer Name"])
for r in [("C1001","Harbor Builders LLC"),("C1002","Summit Retail Co."),("C1003","Zenith Projects FZE"),("C1004","Apex Appliances Ltd")]: cs.append(r)
it = wb.create_sheet("Items"); it.append(["Item Code","Description"])
ex = wb.create_sheet("Exceptions"); ex.append(["Date","Inquiry No","Salesman","Customer Name","Reason skipped"])
wb.save(HERE / "Master_Inquiry_Register.xlsx")
print("samples written")
