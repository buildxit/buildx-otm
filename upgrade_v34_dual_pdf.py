import os
import time
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
STD_PDF = r"C:\Users\sarke\Downloads\opening dumki.pdf"
TOR2_PDF = r"C:\Users\sarke\Downloads\TOR2_1378710.pdf"
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def load_bas_code(filename: str) -> str:
    with open(os.path.join(PROJECT_DIR, filename), "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)
        vb_proj = wb.VBProject

        for mod_name, fname in [
            ("modBuildX_AppMode", "modBuildX_AppMode.bas"),
            ("modBuildX_License", "modBuildX_License.bas"),
            ("modBuildX_OTM", "modBuildX_OTM.bas"),
        ]:
            cm = vb_proj.VBComponents(mod_name).CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(load_bas_code(fname))
            print(f"Updated {mod_name} ({cm.CountOfLines} lines)")

        # Bump v3.3 -> v3.4 on About Us & frmLogin
        ws_about = wb.Worksheets("About Us")
        if ws_about.ProtectContents:
            ws_about.Unprotect(SHEET_PW)
        ws_about.Range("B8").Value = "Version 3.4 (Licensed)"
        ws_about.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        uf_login = vb_proj.VBComponents("frmLogin")
        uf_login.Designer.Controls("lblTitle").Caption = "BuildX OTM PRO v3.4"
        print("Version bumped to v3.4 on About Us!B8 and frmLogin.lblTitle.")

        ws_data = wb.Worksheets("Data Sheet")
        ws_data.Visible = XL_SHEET_VISIBLE

        # Snapshot pre-test Data Sheet inputs
        snap_c3_c6 = ws_data.Range("C3:C6").Value
        snap_b_c = ws_data.Range("B11:C260").Value
        snap_e = ws_data.Range("E11:E260").Value

        # Test 1: Standard Opening Report 2 (opening dumki.pdf)
        t0 = time.perf_counter()
        res1 = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", STD_PDF, True)
        dt1 = time.perf_counter() - t0
        print(f"Test 1 (Standard) [{dt1:.3f}s]: {res1}")
        print(f"  C3={ws_data.Range('C3').Value!r}, C4={ws_data.Range('C4').Value!r}")
        assert str(ws_data.Range("C3").Value) == "1360863"
        assert ws_data.Range("B11").Value == "SR-SABBIR (JV)"
        assert ws_data.Range("B23").Value == "M/S Molla Enterprise"
        assert ws_data.Range("B24").Value is None

        # Test 2: TOR2 Format (TOR2_1378710.pdf)
        t0 = time.perf_counter()
        res2 = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", TOR2_PDF, True)
        dt2 = time.perf_counter() - t0
        print(f"Test 2 (TOR2) [{dt2:.3f}s]: {res2}")
        print(f"  C3={ws_data.Range('C3').Value!r}, C4={ws_data.Range('C4').Value!r}")
        count2 = 0
        for r in range(11, 261):
            if ws_data.Cells(r, 2).Value is None:
                break
            count2 += 1
        print(f"  TOR2 Bidder Count={count2}, First={ws_data.Range('B11').Value!r} ({ws_data.Range('C11').Value}), Last={ws_data.Cells(10 + count2, 2).Value!r} ({ws_data.Cells(10 + count2, 3).Value})")
        assert str(ws_data.Range("C3").Value) == "1378710"
        assert count2 == 95
        assert ws_data.Range("B11").Value == "A.K.M. FARIDUZZAMAN"
        assert ws_data.Cells(10 + count2, 2).Value == "Zaima Trade International"

        # Restore pre-test Data Sheet inputs
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("C3:C6").Value = snap_c3_c6
        ws_data.Range("B11:C260").Value = snap_b_c
        ws_data.Range("E11:E260").Value = snap_e
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # Clean Master state
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14:B16").ClearContents
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN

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

        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        ws_about.Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print(
            "Clean Master state saved (v3.4):",
            f"AboutUs!B8={ws_about.Range('B8').Value!r}",
            f"B10={ws_lic.Range('B10').Value!r}",
            f"B12={ws_lic.Range('B12').Value!r}",
            f"B13={ws_lic.Range('B13').Value!r}",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={ws_about.Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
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
