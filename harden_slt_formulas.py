import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2


def assert_no_errors(ws, max_r, max_c, name):
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t.startswith("#") and t != "###":
                raise RuntimeError(f"Formula error in {name} R{r}C{c}: {t} (formula={ws.Cells(r,c).Formula!r})")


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
        ws_data = wb.Worksheets("Data Sheet")
        ws_dash = wb.Worksheets("Dashboard")
        ws_data.Visible = XL_SHEET_VISIBLE
        ws_dash.Visible = XL_SHEET_VISIBLE

        if ws_data.ProtectContents:
            ws_data.Unprotect("")

        # Harden J5, J6, J7 with blank/IFERROR guards
        ws_data.Range("J5").Formula = '=IF(OR(C5="",C6=""),0,IFERROR(C5*C6,0))'
        ws_data.Range("J6").Formula = '=IF(OR(C5="",J3=0),0,IFERROR((J4*0.5)+(C5*0.2)+(J5*0.3),0))'
        ws_data.Range("J7").Formula = '=IF(J3=0,0,IFERROR(SQRT(SUMPRODUCT((($J$6-$I$11:$I$260)^2)*$H$11:$H$260)/J3),0))'

        excel.CalculateFull()
        print("Live values after hardening:")
        for r in range(3, 9):
            print(f"  J{r} ({ws_data.Cells(r,7).Value}): {ws_data.Cells(r,10).Value} | {ws_data.Cells(r,10).Formula}")

        # Snapshot pre-test inputs
        snap_c5 = ws_data.Range("C5").Value
        snap_c6 = ws_data.Range("C6").Value
        snap_b_c = ws_data.Range("B11:C260").Value
        snap_e = ws_data.Range("E11:E260").Value

        # Edge Case A: Blank tender
        ws_data.Range("C5").Value = ""
        ws_data.Range("B11:C260").ClearContents
        ws_data.Range("E11:E260").ClearContents
        excel.CalculateFull()
        assert_no_errors(ws_data, 20, 12, "Data Sheet (Blank)")
        assert_no_errors(ws_dash, 35, 8, "Dashboard (Blank)")
        print(f"Edge Case A (Blank): J5={ws_data.Range('J5').Value}, J6={ws_data.Range('J6').Value}, J7={ws_data.Range('J7').Value}, J8={ws_data.Range('J8').Value}, DashG16={ws_dash.Range('G16').Value}")

        # Edge Case B: Single-bidder tender
        ws_data.Range("C5").Value = 46985945.05
        ws_data.Range("C6").Value = 0.93
        ws_data.Range("B11").Value = "Single Bidder Ltd"
        ws_data.Range("C11").Value = 42000000.0
        ws_data.Range("E11").Value = "Responsive"
        excel.CalculateFull()
        assert_no_errors(ws_data, 20, 12, "Data Sheet (Single)")
        assert_no_errors(ws_dash, 35, 8, "Dashboard (Single)")
        print(f"Edge Case B (Single): J3={ws_data.Range('J3').Value}, J6={ws_data.Range('J6').Value:.2f}, J7={ws_data.Range('J7').Value:.2f}, J8={ws_data.Range('J8').Value:.2f}, J11={ws_data.Range('J11').Value}")
        if ws_data.Range("J11").Value != "Responsive":
            raise RuntimeError(f"Single bidder should be Responsive, got {ws_data.Range('J11').Value}")

        # Restore original inputs
        ws_data.Range("C5").Value = snap_c5
        ws_data.Range("C6").Value = snap_c6
        ws_data.Range("B11:C260").Value = snap_b_c
        ws_data.Range("E11:E260").Value = snap_e
        ws_data.Protect("", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        excel.CalculateFull()

        assert_no_errors(ws_data, 260, 12, "Data Sheet (Final)")
        assert_no_errors(ws_dash, 42, 8, "Dashboard (Final)")

        # Restore clean Master state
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
