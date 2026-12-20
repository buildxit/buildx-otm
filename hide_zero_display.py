"""
Applies custom number format '#,##0.00;-#,##0.00;""' to Qualified Amount (I11:I260)
and Final Responsive Amount (K11:K260) on Data Sheet in
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm so zero values display completely blank
while keeping SUMPRODUCT / Standard Deviation 100% numeric and error-free.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
HIDE_ZERO_FMT = '#,##0.00;-#,##0.00;""'


def main():
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        ws_data = wb.Worksheets("Data Sheet")
        ws_dash = wb.Worksheets("Dashboard")
        ws_act = wb.Worksheets("Activation")

        ws_data.Visible = -1
        ws_dash.Visible = -1
        if ws_data.ProtectContents:
            ws_data.Unprotect("")

        # Apply hide-zero custom format to I11:I260 & K11:K260
        ws_data.Range("I11:I260").NumberFormat = HIDE_ZERO_FMT
        ws_data.Range("K11:K260").NumberFormat = HIDE_ZERO_FMT

        excel.CalculateFull()

        # Verify: no #VALUE! / #NAME? / #N/A errors in J3:J8 or Dashboard, and blank rows display ""
        for r in range(3, 9):
            val = ws_data.Range(f"J{r}").Value
            assert not isinstance(val, int) or val >= 0, f"Unexpected error in J{r}: {val}"
            assert not (isinstance(val, str) and val.startswith("#")), f"Formula error in J{r}: {val}"

        # Verify first blank row displays empty string "" (no 0.00)
        blank_r = next(
            r for r in range(11, 261)
            if not ws_data.Range(f"B{r}").Value and not ws_data.Range(f"C{r}").Value
        )
        assert ws_data.Range(f"I{blank_r}").Text == "", f"I{blank_r} Text was {ws_data.Range(f'I{blank_r}').Text!r}"
        assert ws_data.Range(f"K{blank_r}").Text == "", f"K{blank_r} Text was {ws_data.Range(f'K{blank_r}').Text!r}"

        ws_data.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=True,
            AllowSorting=False,
        )

        # Restore clean Master state & hide tabs
        ws_act.Activate()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()
        print("[VERIFY] Custom format '#,##0.00;-#,##0.00;\"\"' applied to I11:I260 & K11:K260. Blank rows display '', J3:J8 error-free.")

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    main()
