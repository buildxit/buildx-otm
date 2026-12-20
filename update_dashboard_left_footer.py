"""
Updates ONLY Dashboard!A42:C42 in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm
to a 2-line rich-text footer mirroring F42:H42, with Row 42 height = 26pt.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")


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
        ws_dash = wb.Worksheets("Dashboard")
        ws_act = wb.Worksheets("Activation")

        ws_dash.Visible = -1
        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")

        ws_dash.Rows(42).RowHeight = 26

        line1 = "BuildX OTM Tender Evaluation System"
        line2 = "Powered by BuildX Engineering Ltd."
        a42_c42 = ws_dash.Range("A42:C42")
        a42_c42.Value = f"{line1}\n{line2}"
        a42_c42.Font.Name = "Segoe UI"
        a42_c42.Font.Size = 8
        a42_c42.WrapText = True
        a42_c42.HorizontalAlignment = -4131  # xlLeft
        a42_c42.VerticalAlignment = -4108    # xlCenter

        a42_cell = ws_dash.Range("A42")
        c1 = a42_cell.GetCharacters(1, len(line1))
        c1.Font.Bold = True
        c1.Font.Color = rgb_to_bgr("1E3A5F")
        c2 = a42_cell.GetCharacters(len(line1) + 2, len(line2))
        c2.Font.Bold = False
        c2.Font.Color = rgb_to_bgr("475569")

        ws_dash.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=False,
            AllowSorting=False,
        )

        # Restore clean Master state & hide tabs
        ws_act.Activate()
        ws_dash.Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        assert ws_dash.Rows(42).RowHeight == 26
        assert ws_dash.Range("A42").Value == f"{line1}\n{line2}"
        assert ws_dash.Range("A42").WrapText is True
        print("[VERIFY] Dashboard!A42:C42 updated to 2-line rich-text footer (26pt height) in clean Master state.")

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
