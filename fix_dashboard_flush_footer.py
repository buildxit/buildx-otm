"""
Replaces Dashboard's native margin-bound PageSetup footer with an in-sheet
footer bar in A42:H42 flush with the A:H report box, updates PrintArea to $A$1:$H$42,
and saves BuildX_OTM_Tender_Evaluation_PRO_250.xlsm in clean Master state.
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

        dash_was_vis = ws_dash.Visible
        ws_dash.Visible = -1
        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")

        # 1. Clear native PageSetup footer on Dashboard
        ps = ws_dash.PageSetup
        ps.LeftFooter = ""
        ps.CenterFooter = ""
        ps.RightFooter = ""

        # 2. Clear old Rows 41-42 merges, hyperlinks, fills, and borders
        for r in (41, 42):
            rng_r = ws_dash.Range(f"A{r}:H{r}")
            while rng_r.Hyperlinks.Count > 0:
                rng_r.Hyperlinks(1).Delete()
            rng_r.UnMerge()
            rng_r.Clear()

        ws_dash.Rows(41).RowHeight = 10
        ws_dash.Rows(42).RowHeight = 24

        # 3. Build In-Sheet Footer Bar in A42:H42 (flush with Columns A:H)
        a42_c42 = ws_dash.Range("A42:C42")
        a42_c42.Merge()
        a42_c42.Value = "BuildX OTM Tender Evaluation System | Powered by BuildX Engineering Ltd."
        a42_c42.Font.Name = "Segoe UI"
        a42_c42.Font.Size = 8
        a42_c42.Font.Bold = False
        a42_c42.Font.Color = rgb_to_bgr("475569")
        a42_c42.HorizontalAlignment = -4131  # xlLeft
        a42_c42.VerticalAlignment = -4108    # xlCenter

        d42_e42 = ws_dash.Range("D42:E42")
        d42_e42.Merge()
        d42_e42.Value = "Page 1 of 1"
        d42_e42.Font.Name = "Segoe UI"
        d42_e42.Font.Size = 8
        d42_e42.Font.Bold = False
        d42_e42.Font.Color = rgb_to_bgr("475569")
        d42_e42.HorizontalAlignment = -4108  # xlCenter
        d42_e42.VerticalAlignment = -4108

        line1 = "Developed by Mohammad Sohel Rana"
        line2 = "WhatsApp: 01711-370852"
        f42_h42 = ws_dash.Range("F42:H42")
        f42_h42.Merge()
        f42_h42.Value = f"{line1}\n{line2}"
        f42_h42.Font.Name = "Segoe UI"
        f42_h42.Font.Size = 8
        f42_h42.WrapText = True
        f42_h42.HorizontalAlignment = -4152  # xlRight
        f42_h42.VerticalAlignment = -4108
        # Rich-text formatting per line (GetCharacters on top-left cell F42)
        f42_cell = ws_dash.Range("F42")
        c1 = f42_cell.GetCharacters(1, len(line1))
        c1.Font.Bold = True
        c1.Font.Color = rgb_to_bgr("FF5507")
        c2 = f42_cell.GetCharacters(len(line1) + 2, len(line2))
        c2.Font.Bold = False
        c2.Font.Color = rgb_to_bgr("475569")

        # Thin #CBD5E1 top border across A42:H42
        full_ftr = ws_dash.Range("A42:H42")
        full_ftr.Borders(8).LineStyle = 1  # xlEdgeTop
        full_ftr.Borders(8).Weight = 2     # xlThin
        full_ftr.Borders(8).Color = rgb_to_bgr("CBD5E1")

        # 4. Update PrintArea to $A$1:$H$42
        ps.PrintArea = "$A$1:$H$42"
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = 1
        ps.CenterHorizontally = True

        ws_dash.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=False,
            AllowSorting=False,
        )
        ws_dash.Visible = dash_was_vis
        ws_act.Activate()
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # Verification
        assert ps.LeftFooter == "" and ps.CenterFooter == "" and ps.RightFooter == ""
        assert ps.PrintArea == "$A$1:$H$42"
        assert ws_dash.Range("A42").Value == "BuildX OTM Tender Evaluation System | Powered by BuildX Engineering Ltd."
        assert ws_dash.Range("D42").Value == "Page 1 of 1"
        assert "Developed by Mohammad Sohel Rana" in ws_dash.Range("F42").Value
        print("[VERIFY] Dashboard native footer cleared, in-sheet A42:H42 flush footer & PrintArea=$A$1:$H$42 verified.")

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
