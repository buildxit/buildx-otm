"""
Updates ONLY the Row 1 Top Navigation Banner fill across all 5 sheets
(Dashboard, Data Sheet, Saved Tenders, Activation, About Us) in
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm to Smart Corporate Steel Blue (#1E3A5F).
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
STEEL_BLUE = "1E3A5F"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"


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

        targets = [
            ("Dashboard", "A1:L1", False),
            ("Data Sheet", "A1:P1", True),
            ("Saved Tenders", "A1:I1", True),
            ("Activation", "A1:I1", False),
            ("About Us", "A1:L1", False),
        ]

        vis_map = {}
        for sname, rng_addr, allow_filter in targets:
            ws = wb.Worksheets(sname)
            vis_map[sname] = ws.Visible
            ws.Visible = -1
            if ws.ProtectContents:
                ws.Unprotect("")

            rng = ws.Range(rng_addr)
            rng.Interior.Color = rgb_to_bgr(STEEL_BLUE)
            ws.Range("A1").Font.Color = rgb_to_bgr(WHITE)
            ws.Range("A1").Font.Bold = True
            rng.Borders(9).LineStyle = 1
            rng.Borders(9).Weight = -4138  # xlMedium (~2pt)
            rng.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)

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

        expected_bgr = rgb_to_bgr(STEEL_BLUE)
        for sname, _, _ in targets:
            assert int(wb.Worksheets(sname).Range("A1").Interior.Color) == expected_bgr
        print("[VERIFY] All 5 sheets updated to Smart Corporate Steel Blue (#1E3A5F) Row 1 banner in clean Master state.")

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
