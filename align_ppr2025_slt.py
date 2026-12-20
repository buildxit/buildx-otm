import os
import shutil
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = os.path.join(PROJECT_DIR, "Backups")
BACKUP_PATH = os.path.join(BACKUP_DIR, "BuildX_OTM_PRO_v3.3_Ppr2025Slt_Backup_2026-12-07.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
    os.makedirs(BACKUP_DIR, exist_ok=True)
    shutil.copy2(XLSM_PATH, BACKUP_PATH)
    print(f"Backup created: {BACKUP_PATH} (exists={os.path.exists(BACKUP_PATH)}, size={os.path.getsize(BACKUP_PATH)})")

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)
        ws_data = wb.Worksheets("Data Sheet")
        ws_dash = wb.Worksheets("Dashboard")
        ws_lic = wb.Worksheets("LicenseData")
        ws_data.Visible = XL_SHEET_VISIBLE
        ws_dash.Visible = XL_SHEET_VISIBLE

        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)

        # Align Upper Quoted Cap % to exact PPR 2025 1.10x OCE (10.00%) and guard H11:H260 against blank D11
        ws_data.Range("C7").Value = 10.0
        ws_data.Range("H11:H260").FormulaR1C1 = '=IF(OR(RC[-5]="",RC[-5]=0,RC[-4]=""),0,IF(RC[-4]>R7C3,0,1)*RC[-2])'

        # Snapshot pre-test inputs
        snap_c3_c6 = ws_data.Range("C3:C6").Value
        snap_b_c = ws_data.Range("B11:C260").Value
        snap_e = ws_data.Range("E11:E260").Value

        # Test 1: n=0 (blank)
        ws_data.Range("C3:C6").ClearContents
        ws_data.Range("B11:C260").ClearContents
        ws_data.Range("E11:E260").ClearContents
        excel.CalculateFull()
        assert ws_data.Range("J3").Value == 0.0
        assert ws_data.Range("J8").Value == 0.0
        assert not scan_sheet_errors(ws_data, 30, 12)
        print("Test 1 (n=0 blank) PASSED: J3=0, J8=0, 0 errors")

        # Test 2: n=1 (single responsive bidder) + 1.10x cap boundary check
        ws_data.Range("C5").Value = 1000000.0  # x_OCE = 1,000,000
        ws_data.Range("C6").Value = 0.93       # x_NPPI = 930,000
        ws_data.Range("B11").Value = "Bidder Single"
        ws_data.Range("C11").Value = 900000.0
        ws_data.Range("E11").Value = "Responsive"
        excel.CalculateFull()
        assert ws_data.Range("J3").Value == 1.0
        assert ws_data.Range("J11").Value == "Responsive"
        assert ws_data.Range("L11").Value == 1.0
        print(f"Test 2 (n=1 single bidder) PASSED: J3=1, J8={ws_data.Range('J8').Value:.2f}, J11={ws_data.Range('J11').Value}")

        # Test 3: Multi-bidder PPR 2025 screening (<= 1.10x OCE vs > 1.10x OCE, and < Threshold vs >= Threshold)
        ws_data.Range("B11").Value = "Low SLT Bidder"
        ws_data.Range("C11").Value = 750000.0   # < Threshold
        ws_data.Range("E11").Value = "Responsive"
        ws_data.Range("B12").Value = "L1 Responsive"
        ws_data.Range("C12").Value = 950000.0   # >= Threshold
        ws_data.Range("E12").Value = "Responsive"
        ws_data.Range("B13").Value = "Exact 1.10x OCE"
        ws_data.Range("C13").Value = 1100000.0  # == 1.10 * OCE -> Cap Responsive
        ws_data.Range("E13").Value = "Responsive"
        ws_data.Range("B14").Value = "Over 1.10x OCE"
        ws_data.Range("C14").Value = 1100001.0  # > 1.10 * OCE -> Cap Non-Responsive (excluded prior to SLT)
        ws_data.Range("E14").Value = "Responsive"
        excel.CalculateFull()
        assert ws_data.Range("J3").Value == 3.0
        assert ws_data.Range("G13").Value == "Responsive"
        assert ws_data.Range("G14").Value == "Non-Responsive"
        assert ws_data.Range("J11").Value == "Non-Responsive"
        assert ws_data.Range("J12").Value == "Responsive" and ws_data.Range("L12").Value == 1.0
        print(f"Test 3 (1.10x & SLT) PASSED: n=3, Threshold={ws_data.Range('J8').Value:.2f}, LowSLT={ws_data.Range('J11').Value}, L1={ws_data.Range('B12').Value}")

        # Restore pre-test Master inputs
        ws_data.Range("C3:C6").Value = snap_c3_c6
        ws_data.Range("B11:C260").Value = snap_b_c
        ws_data.Range("E11:E260").Value = snap_e
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # Ensure LicenseData B12=0, B13=0
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        excel.CalculateFull()
        errs = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12), ("Dashboard", 42, 8), ("Saved Tenders", 110, 8),
            ("Activation", 40, 10), ("About Us", 40, 12), ("LicenseData", 25, 4),
        ]:
            errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across all 6 sheets.")

        # Clean Master state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
        ws_dash.Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print(
            "Clean Master state saved:",
            f"C7={ws_data.Range('C7').Value}",
            f"B10={ws_lic.Range('B10').Value!r}",
            f"B12={ws_lic.Range('B12').Value!r}",
            f"B13={ws_lic.Range('B13').Value!r}",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={ws_dash.Visible}",
            f"DataSheet={ws_data.Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
            f"LicenseData={ws_lic.Visible}",
        )
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
