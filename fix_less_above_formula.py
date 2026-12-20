import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_PATH = os.path.join(PROJECT_DIR, "modBuildX_OTM.bas")
TEST_PDF = r"C:\Users\sarke\Downloads\opening dumki.pdf"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
LESS_ABOVE_R1C1 = '=IF(OR(RC[-1]="",RC[-1]=0,R5C3="",R5C3=0),"",IFERROR((RC[-1]-R5C3)*100/R5C3,""))'


def load_bas_code(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def main() -> None:
    bas_code = load_bas_code(BAS_PATH)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)

        # 1. Update modBuildX_OTM
        comp = wb.VBProject.VBComponents("modBuildX_OTM")
        cm = comp.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(bas_code)

        ws_data = wb.Worksheets("Data Sheet")
        ws_dash = wb.Worksheets("Dashboard")
        ws_data.Visible = XL_SHEET_VISIBLE
        ws_dash.Visible = XL_SHEET_VISIBLE

        # 2. Restore guarded Less / Above % formula on Data Sheet D11:D260
        if ws_data.ProtectContents:
            ws_data.Unprotect("")
        ws_data.Range("D11:D260").FormulaR1C1 = LESS_ABOVE_R1C1
        ws_data.Range("D11:D260").NumberFormat = '0.00"%"'
        ws_data.Protect("", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # 3. Guard Dashboard!G16
        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")
        ws_dash.Range("G16").Formula = "=IFERROR(IF(OR('Data Sheet'!C5=\"\",'Data Sheet'!C5=0),0,('Data Sheet'!J8-'Data Sheet'!C5)*100/'Data Sheet'!C5),0)"
        ws_dash.Range("G16").NumberFormat = '0.00"%"'
        ws_dash.Protect("", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        excel.CalculateFull()
        print("Sample Data D11 Formula:", ws_data.Range("D11").Formula)
        print("Sample Data D11 Value:", ws_data.Range("D11").Value)
        print("Sample Data D53 Value (blank row):", repr(ws_data.Range("D53").Value))
        print("Sample Data D260 Value (blank row):", repr(ws_data.Range("D260").Value))
        print("Dashboard G16 Value:", ws_dash.Range("G16").Value)
        print("Dashboard G20 Value:", ws_dash.Range("G20").Value)

        # 4. Snapshot pre-test Data Sheet inputs, test PDF import, verify D11:D260 formulas stay intact
        snap_c3 = ws_data.Range("C3").Value
        snap_c4 = ws_data.Range("C4").Value
        snap_b_c = ws_data.Range("B11:C260").Value
        snap_e = ws_data.Range("E11:E260").Value

        res = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", TEST_PDF, True)
        excel.CalculateFull()
        print("PDF Import Test:", res)
        print("After Import D11 Formula:", ws_data.Range("D11").Formula)
        print("After Import D11 Value:", ws_data.Range("D11").Value)
        print("After Import D24 Value (blank row):", repr(ws_data.Range("D24").Value))

        if not str(ws_data.Range("D11").Formula).startswith("=IF("):
            raise RuntimeError("D11 formula was overwritten during PDF import!")

        # Check no #DIV/0! or #VALUE! in D11:D260
        for r in range(11, 261):
            v = ws_data.Cells(r, 4).Value
            if isinstance(v, int) and v < 0 and str(ws_data.Cells(r, 4).Text).startswith("#"):
                raise RuntimeError(f"Error in D{r}: {ws_data.Cells(r, 4).Text}")

        # 5. Restore pre-test Data Sheet inputs & recalculate
        if ws_data.ProtectContents:
            ws_data.Unprotect("")
        ws_data.Range("C3").Value = snap_c3
        ws_data.Range("C4").Value = snap_c4
        ws_data.Range("B11:C260").Value = snap_b_c
        ws_data.Range("E11:E260").Value = snap_e
        ws_data.Protect("", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        excel.CalculateFull()

        # 6. Restore clean Master state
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
            "Master state saved:",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
            f"DataSheet={wb.Worksheets('Data Sheet').Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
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
