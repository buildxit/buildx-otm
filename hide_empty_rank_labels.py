import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2

ORDINALS = [
    "1st Lowest", "2nd Lowest", "3rd Lowest", "4th Lowest", "5th Lowest",
    "6th Lowest", "7th Lowest", "8th Lowest", "9th Lowest", "10th Lowest",
    "11th Lowest", "12th Lowest", "13th Lowest", "14th Lowest", "15th Lowest",
]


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
        ws_dash = wb.Worksheets("Dashboard")
        ws_dash.Visible = XL_SHEET_VISIBLE

        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")

        for idx, r in enumerate(range(20, 35)):
            label = ORDINALS[idx]
            ws_dash.Cells(r, 1).Formula = f'=IF(OR(TRIM(B{r})="",TRIM(B{r})="-"),"","{label}")'

        ws_dash.Protect("", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        excel.CalculateFull()
        print("Verified Dashboard Top 15 Position & Bidder Name:")
        for r in range(20, 35):
            pos_val = ws_dash.Cells(r, 1).Value
            bidder_val = ws_dash.Cells(r, 2).Value
            print(f"  Row {r}: Position={pos_val!r} | Bidder={bidder_val!r}")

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
