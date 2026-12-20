import os
import shutil
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = os.path.join(PROJECT_DIR, "Backups")
BACKUP_PATH = os.path.join(BACKUP_DIR, "BuildX_OTM_PRO_v3.3_CleanMaster_Backup_2026-12-07.xlsm")

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(max_r, max_c)).Text if False else None
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t, str(ws.Cells(r, c).Formula)))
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

        # 1. Reset LicenseData!B12 = 0, B13 = 0, and clear remembered login B14:B16 with S@3700 protection
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            try:
                ws_lic.Unprotect("S@3700")
            except Exception:
                ws_lic.Unprotect("")
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14:B16").ClearContents
        ws_lic.Protect("S@3700", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN

        # 2. Full recalculation and formula-error scan
        excel.CalculateFull()
        errors = []
        errors.extend(scan_sheet_errors(wb.Worksheets("Data Sheet"), 260, 12))
        errors.extend(scan_sheet_errors(wb.Worksheets("Dashboard"), 42, 8))
        errors.extend(scan_sheet_errors(wb.Worksheets("Saved Tenders"), 110, 8))
        errors.extend(scan_sheet_errors(wb.Worksheets("Activation"), 40, 10))
        errors.extend(scan_sheet_errors(wb.Worksheets("About Us"), 40, 12))
        errors.extend(scan_sheet_errors(ws_lic, 25, 4))
        if errors:
            raise RuntimeError(f"Formula errors detected: {errors[:5]}")
        print("Formula error scan: 0 errors across all 6 sheets.")

        # 3. Set Master sheet visibility and App Mode window state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Data Sheet").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print(
            "Clean Master state verified:",
            f"B10={ws_lic.Range('B10').Value!r}",
            f"B12={ws_lic.Range('B12').Value!r}",
            f"B13={ws_lic.Range('B13').Value!r}",
            f"LicProt={ws_lic.ProtectContents}",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
            f"DataSheet={wb.Worksheets('Data Sheet').Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
            f"LicenseData={ws_lic.Visible}",
            f"Tabs={win.DisplayWorkbookTabs}",
            f"Headings={win.DisplayHeadings}",
        )
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
