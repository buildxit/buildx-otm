import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
TEST_PDF = r"C:\Users\sarke\Downloads\opening dumki.pdf"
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

        # 1. Harden J5, J6, J7 on Data Sheet & H20:H34 on Dashboard
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("J5").Formula = '=IF(OR(C5="",C6=""),0,IFERROR(C5*C6,0))'
        ws_data.Range("J6").Formula = '=IF(OR(C5="",J3=0),0,IFERROR((J4*0.5)+(C5*0.2)+(J5*0.3),0))'
        ws_data.Range("J7").Formula = '=IF(J3=0,0,IFERROR(SQRT(SUMPRODUCT((($J$6-$I$11:$I$260)^2)*$H$11:$H$260)/J3),0))'
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        if ws_dash.ProtectContents:
            ws_dash.Unprotect(SHEET_PW)
        for r in range(20, 35):
            ws_dash.Cells(r, 8).Formula = (
                f'=IF(OR(TRIM(B{r})="",TRIM(B{r})="-"),"",'
                f'IFERROR(INDEX(\'Data Sheet\'!$J$11:$J$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),""))'
            )
        ws_dash.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # 2. Snapshot blank/pre-test inputs, import opening dumki.pdf + set OCE=46985945.05, NPPI=0.93
        snap_c3_c6 = ws_data.Range("C3:C6").Value
        snap_b_c = ws_data.Range("B11:C260").Value
        snap_e = ws_data.Range("E11:E260").Value

        res = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", TEST_PDF, True)
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("C5").Value = 46985945.05
        ws_data.Range("C6").Value = 0.93
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        excel.CalculateFull()

        print("Import:", res)
        print(f"Summary: J3={ws_data.Range('J3').Value}, J4={ws_data.Range('J4').Value:.2f}, J5={ws_data.Range('J5').Value:.2f}, J6={ws_data.Range('J6').Value:.2f}, J7={ws_data.Range('J7').Value:.2f}, J8={ws_data.Range('J8').Value:.2f}")
        print("Data Sheet 13 Bidders SLT Evaluation:")
        for r in range(11, 24):
            print(
                f"  R{r}: {ws_data.Cells(r,2).Value} | Bid={ws_data.Cells(r,3).Value:,.2f} | "
                f"%={ws_data.Cells(r,4).Value:.2f}% | Cap={ws_data.Cells(r,7).Value} | "
                f"SLT={ws_data.Cells(r,10).Value} | Rank={ws_data.Cells(r,12).Value}"
            )

        # Verify 3 low-quote bids below J8 are Non-Responsive, 2 over-cap bids are Non-Responsive, 8 bids Responsive
        assert ws_data.Range("J11").Value == "Non-Responsive"
        assert ws_data.Range("J12").Value == "Non-Responsive"
        assert ws_data.Range("J13").Value == "Non-Responsive"
        assert ws_data.Range("J14").Value == "Responsive" and ws_data.Range("L14").Value == 1.0
        assert ws_data.Range("J22").Value == "Non-Responsive"
        assert ws_data.Range("J23").Value == "Non-Responsive"
        assert ws_dash.Range("F5").Value == 8.0
        assert ws_dash.Range("H5").Value == 5.0

        # 3. Restore pre-test Master inputs & recalculate
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("C3:C6").Value = snap_c3_c6
        ws_data.Range("B11:C260").Value = snap_b_c
        ws_data.Range("E11:E260").Value = snap_e
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        excel.CalculateFull()

        errs = scan_sheet_errors(ws_data, 260, 12) + scan_sheet_errors(ws_dash, 42, 8)
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across Data Sheet & Dashboard.")

        # 4. Clean Master state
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
