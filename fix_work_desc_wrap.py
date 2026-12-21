import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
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
        cm = wb.VBProject.VBComponents("modBuildX_OTM").CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(load_code("modBuildX_OTM.bas"))
        print(f"Updated modBuildX_OTM ({cm.CountOfLines} lines)")

        ws_data = wb.Worksheets("Data Sheet")
        ws_data.Visible = XL_SHEET_VISIBLE
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)

        # Merge C3:E3 .. C7:E7 cleanly (keeping F3:F8 as center gap before G3:L8)
        for r in range(3, 8):
            rng = ws_data.Range(f"C{r}:E{r}")
            if not rng.MergeCells:
                rng.Merge()
            rng.Borders.LineStyle = 1
            rng.Borders.Color = 203 | (213 << 8) | (225 << 16)
            rng.VerticalAlignment = -4108  # xlCenter
            if r == 4:
                rng.WrapText = True
                rng.HorizontalAlignment = -4131  # xlLeft
                rng.Font.Size = 9
            if r <= 6:
                rng.Locked = False

        ws_data.Rows(4).RowHeight = 38.0
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # Apply #EFF6FF highlight & verify with long description
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
        assert ws_data.Range("C4").MergeArea.Address == "$C$4:$E$4"
        assert ws_data.Range("C4").WrapText is True
        assert int(ws_data.Range("C4").Interior.Color) == HIGHLIGHT_BGR
        assert int(ws_data.Range("E4").Interior.Color) == HIGHLIGHT_BGR
        assert int(ws_data.Range("F4").Interior.Color) != HIGHLIGHT_BGR
        print("Verified C4:E4 merged, WrapText=True, RowHeight=38.0, #EFF6FF highlight intact, F4 clean gap.")

        # Clear any leftover test values from C3:E6, keep Master clean
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("C3:E6").ClearContents()
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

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
        wb.Worksheets("Evaluation Result").Visible = XL_SHEET_VERY_HIDDEN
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
