import datetime as dt, shutil, sys
from pathlib import Path
from openpyxl import load_workbook
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from process_inquiries import process

def test_rules(tmp_path):
    for f in (ROOT / "sample_data").glob("*.xlsx"): shutil.copy(f, tmp_path)
    reg = tmp_path / "Master_Inquiry_Register.xlsx"
    res = process(reg, sorted(tmp_path.glob("Inquiry_*.xlsx")), dt.date(2026, 12, 21), commit=True)
    assert [e[2] for e in res.entered] == ["ENQ-2003", "ENQ-1001", "ENQ-1002"]
    reasons = {e[1]: e[4] for e in res.exceptions}
    assert reasons == {"ENQ-1003": "New customer, code needed", "ENQ-2001": "Item code missing", "ENQ-2002": "Qty is zero"}
    assert [d[0] for d in res.duplicates] == ["ENQ-0990"]
    ws = load_workbook(reg)["Register"]
    assert ws["L3"].value == '=IF(I3="","",I3*K3)'      # formula, never a typed value
    assert ws["O3"].value == "Open" and ws["A3"].value == 2
    assert load_workbook(reg)["Exceptions"].max_row == 4

def test_preview_does_not_write(tmp_path):
    for f in (ROOT / "sample_data").glob("*.xlsx"): shutil.copy(f, tmp_path)
    reg = tmp_path / "Master_Inquiry_Register.xlsx"; before = reg.read_bytes()
    process(reg, sorted(tmp_path.glob("Inquiry_*.xlsx")), dt.date(2026, 12, 21), commit=False)
    assert reg.read_bytes() == before
