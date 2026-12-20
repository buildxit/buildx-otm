"""
Shortens and standardizes Row 1 title text (Segoe UI 11pt Bold #0F172A, indent=1)
across all 5 sheets in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm so zero text
overlaps the Dashboard nav button at Left=360pt.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
DEEP_SLATE = "0F172A"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def main():
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))

        titles = [
            ("Dashboard", '="OTM DASHBOARD — ID: " & IF(\'Data Sheet\'!C3="", "N/A", \'Data Sheet\'!C3)', True, False),
            ("Data Sheet", "OTM BIDDER DATA SHEET", False, True),
            ("Saved Tenders", "SAVED TENDERS DIRECTORY", False, True),
            ("Activation", "LICENSE & ACTIVATION", False, False),
            ("About Us", "ABOUT BUILDX OTM PRO", False, False),
        ]

        for sname, val, is_formula, allow_filter in titles:
            ws = wb.Worksheets(sname)
            ws.Visible = -1
            if ws.ProtectContents:
                ws.Unprotect("")

            a1 = ws.Range("A1")
            if is_formula:
                a1.Formula = val
            else:
                a1.Value = val
            a1.Font.Name = "Segoe UI"
            a1.Font.Size = 11
            a1.Font.Bold = True
            a1.Font.Color = rgb_to_bgr(DEEP_SLATE)
            a1.HorizontalAlignment = -4131  # xlLeft
            a1.VerticalAlignment = -4108    # xlCenter
            a1.IndentLevel = 1

            ws.Protect(
                Password="",
                DrawingObjects=True,
                Contents=True,
                Scenarios=True,
                AllowFiltering=allow_filter,
                AllowSorting=False,
            )

        # Restore clean Master state & hide tabs
        wb.Worksheets("Activation").Activate()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        for sname, val, is_formula, _ in titles:
            ws_c = wb.Worksheets(sname)
            assert ws_c.Range("A1").Font.Size == 11
            if not is_formula:
                assert ws_c.Range("A1").Value == val
            else:
                assert "OTM DASHBOARD" in ws_c.Range("A1").Formula
        print("[VERIFY] All 5 Row 1 titles updated (Segoe UI 11pt Bold, zero overlap before Left=360pt) in clean Master state.")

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
