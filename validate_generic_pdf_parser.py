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

        # 1. Primary validation: TOR2_1349343. (1).pdf (all 37 bidders)
        tor1 = r"C:\Users\sarke\Downloads\TOR2_1349343. (1).pdf"
        res1 = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", tor1, True)
        print("TOR2_1349343. (1).pdf ->", res1)
        assert res1.startswith("OK:Imported 37 bidders for Tender ID 1349343")
        assert ws_data.Range("B11").Value == "M/S Abul Kalam Azad"
        assert abs(ws_data.Range("C11").Value - 31033438.231) < 0.01
        assert ws_data.Range("B16").Value == "Shahil-Nodi(JV)"
        assert abs(ws_data.Range("C16").Value - 34840167.114) < 0.01
        assert ws_data.Range("B20").Value == "M/S Ashraf Builders And Syed Trade & Supplier JV"
        assert abs(ws_data.Range("C20").Value - 35199182.578) < 0.01
        assert ws_data.Range("B47").Value == "M/S Mudasser Ali Mallick"
        assert abs(ws_data.Range("C47").Value - 45353246.038) < 0.01
        assert ws_data.Range("B48").Value is None
        print("  Verified 37/37 bidders, Column (7) amounts, and wrapped JV names!")

        # 2. Multi-file regression across additional real e-GP PDFs
        others = [
            (r"C:\Users\sarke\Downloads\TOR2_1378710.pdf", "1378710", 95),
            (r"C:\Users\sarke\Downloads\TOR2_1331682.pdf", "1331682", 166),
            (r"C:\Users\sarke\Downloads\TOR2_1322128.pdf", "1322128", 28),
            (r"C:\Users\sarke\Downloads\TOR2_1258059(9).pdf", "1258059", 1),
            (r"C:\Users\sarke\Downloads\TOR2_1245521.pdf", "1245521", 1),
            (r"C:\Users\sarke\Downloads\TOR2_1233726.pdf", "1233726", 1),
        ]
        for pdf, exp_id, min_cnt in others:
            res = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", pdf, True)
            cnt = int(res.split("Imported ")[1].split(" bidders")[0])
            print(f"  {os.path.basename(pdf)}: {res} | B11={ws_data.Range('B11').Value!r} | C11={ws_data.Range('C11').Value!r}")
            assert f"for Tender ID {exp_id}" in res and cnt >= min_cnt
            assert int(ws_data.Range("C3").Interior.Color) == HIGHLIGHT_BGR

        # 3. Restore clean Master state
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("C3:C6").ClearContents
        ws_data.Range("B11:C260").ClearContents
        ws_data.Range("E11:E260").ClearContents
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)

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
