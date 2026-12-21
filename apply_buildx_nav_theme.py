import os
import tempfile
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
BRAND_ORANGE_BGR = 234 | (88 << 8) | (12 << 16)
WHITE_BGR = 255 | (255 << 8) | (255 << 16)
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

EXPECTED_ACTIVE = {
    "Evaluation Result": "btnNav_EvalResult",
    "Data Sheet": "btnNav_Data_Sheet",
    "Saved Tenders": "btnNav_Saved_Tenders",
    "Activation": "btnNav_Activation",
    "About Us": "btnNav_About_Us",
    "Dashboard": "btnNav_Dashboard",
}


def load_code(filename: str) -> str:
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

        for comp_name, fname in [
            ("modBuildX_OTM", "modBuildX_OTM.bas"),
            ("ThisWorkbook", "ThisWorkbook_Events.cls"),
        ]:
            cm = vb_proj.VBComponents(comp_name).CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(load_code(fname))
            print(f"Updated {comp_name} ({cm.CountOfLines} lines)")

        # Apply BuildX #EA580C active nav styling on every UI sheet & verify zero navy leftovers
        for sname, exp_btn in EXPECTED_ACTIVE.items():
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyBuildXNavTheme", sname)
            ws = wb.Worksheets(sname)
            for shp in ws.Shapes:
                if shp.Name.startswith("btnNav_") or shp.Name == "btnCheckUpdates":
                    col = int(shp.Fill.ForeColor.RGB)
                    if shp.Name == exp_btn:
                        assert col == BRAND_ORANGE_BGR, f"{sname}.{shp.Name} expected orange, got {col}"
                    else:
                        assert col == WHITE_BGR, f"{sname}.{shp.Name} expected white, got {col}"
            print(f"  {sname}: active={exp_btn} (#EA580C), all others=#FFFFFF")

        # Verify PDF exports (<300 KB)
        ws_eval = wb.Worksheets("Evaluation Result")
        ws_data = wb.Worksheets("Data Sheet")
        ws_eval.Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VISIBLE
        with tempfile.TemporaryDirectory() as tmpdir:
            ep = os.path.join(tmpdir, "Eval.pdf")
            dp = os.path.join(tmpdir, "Data.pdf")
            ws_eval.ExportAsFixedFormat(XL_TYPE_PDF, ep, XL_QUALITY_MINIMUM, False, False, OpenAfterPublish=False)
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", False)
            ws_data.ExportAsFixedFormat(XL_TYPE_PDF, dp, XL_QUALITY_MINIMUM, False, False, OpenAfterPublish=False)
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
            ekb = os.path.getsize(ep) / 1024.0
            dkb = os.path.getsize(dp) / 1024.0
            print(f"PDF export test PASSED: Evaluation Result={ekb:.1f} KB, Data Sheet={dkb:.1f} KB")
            assert ekb < 300.0 and dkb < 300.0

        excel.CalculateFull()
        errs = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12), ("Evaluation Result", 42, 8), ("Dashboard", 35, 10),
            ("Saved Tenders", 110, 8), ("Activation", 40, 10), ("About Us", 40, 12),
            ("LicenseData", 25, 4), ("Database", 10, 13),
        ]:
            errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across all 8 sheets.")

        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        ws_eval.Visible = XL_SHEET_VERY_HIDDEN
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("LicenseData").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Database").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print("Saved BuildX_OTM_Tender_Evaluation_PRO_250.xlsm in clean Master state.")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
