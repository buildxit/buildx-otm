import os
import tempfile
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_COLOR_INDEX_NONE = -4142
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
HIGHLIGHT_BGR = 239 | (246 << 8) | (255 << 16)
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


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
            ("modBuildX_PdfExport", "modBuildX_PdfExport.bas"),
            ("ThisWorkbook", "ThisWorkbook_Events.cls"),
        ]:
            cm = vb_proj.VBComponents(comp_name).CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(load_code(fname))
            print(f"Updated {comp_name} ({cm.CountOfLines} lines)")

        ws_data = wb.Worksheets("Data Sheet")
        ws_data.Visible = XL_SHEET_VISIBLE

        # 1. Screen highlight ON
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
        assert int(ws_data.Range("C3").Interior.Color) == HIGHLIGHT_BGR
        assert int(ws_data.Range("B11").Interior.Color) == HIGHLIGHT_BGR
        assert int(ws_data.Range("E11").Interior.Color) == HIGHLIGHT_BGR
        assert int(ws_data.Range("D11").Interior.Color) != HIGHLIGHT_BGR
        assert int(ws_data.Range("A3").Interior.Color) != HIGHLIGHT_BGR
        print(f"Screen highlight ON verified: C3/B11/E11 Color={int(ws_data.Range('C3').Interior.Color)} (#EFF6FF), D11/A3 untouched.")

        # 2. Simulate Print/PDF mode (highlight OFF -> export PDF -> highlight ON)
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", False)
        assert int(ws_data.Range("C3").Interior.ColorIndex) == XL_COLOR_INDEX_NONE
        assert int(ws_data.Range("B11").Interior.ColorIndex) == XL_COLOR_INDEX_NONE
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_out = os.path.join(tmpdir, "DataSheet_NoHighlight.pdf")
            ws_data.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=pdf_out,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
            kb = os.path.getsize(pdf_out) / 1024.0
            print(f"Print/PDF mode verified: ColorIndex={int(ws_data.Range('C3').Interior.ColorIndex)} (xlNone), PDF={kb:.1f} KB")
            assert kb < 300.0

        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
        assert int(ws_data.Range("C3").Interior.Color) == HIGHLIGHT_BGR
        print("Post-PDF restore verified: highlights back ON.")

        # 3. Recalculate & error scan
        excel.CalculateFull()
        errs = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12), ("Dashboard", 42, 8), ("Saved Tenders", 110, 8),
            ("Activation", 40, 10), ("About Us", 40, 12), ("LicenseData", 25, 4), ("Database", 10, 13),
        ]:
            errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across all 7 sheets.")

        # 4. Clean Master state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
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
