"""
Updates PageSetup, Footers, Print Areas, and PrintObject=False on buttons in
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, plus fixes Dashboard!A2 zero-on-blank
and re-imports modBuildX_OTM.bas with dynamic Saved Tenders PrintArea.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_OTM = Path("modBuildX_OTM.bas")

LEFT_FOOTER = '&"Segoe UI"&8&K475569BuildX OTM Tender Evaluation System | Powered by BuildX Engineering Ltd.'
CENTER_FOOTER = '&"Segoe UI"&8&K475569Page &P of &N'
RIGHT_FOOTER = (
    '&"Segoe UI"&8&B&KFF5507Developed by Mohammad Sohel Rana\n'
    '&B&K475569WhatsApp: 01711-370852'
)


def disable_button_printing(ws):
    for shp in ws.Shapes:
        if any(shp.Name.startswith(p) for p in ("btnNav_", "btnDir_", "btnQuick_", "btnLic_")):
            try:
                shp.DrawingObject.PrintObject = False
            except Exception:
                try:
                    shp.ControlFormat.PrintObject = False
                except Exception:
                    pass


def main():
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # 1. Re-import updated modBuildX_OTM.bas
        for comp in list(vb_proj.VBComponents):
            if comp.Name == "modBuildX_OTM":
                vb_proj.VBComponents.Remove(comp)
        vb_proj.VBComponents.Import(str(BAS_OTM.resolve()))

        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_dir = wb.Worksheets("Saved Tenders")
        ws_act = wb.Worksheets("Activation")
        ws_about = wb.Worksheets("About Us")

        for ws in (ws_dash, ws_data, ws_dir, ws_act, ws_about):
            ws.Visible = -1
            if ws.ProtectContents:
                ws.Unprotect("")
            disable_button_printing(ws)

        # 2. Dashboard: Fix A2 zero-on-blank + PageSetup + Footers
        ws_dash.Range("A2").Formula = '=IF(\'Data Sheet\'!C4="","",\'Data Sheet\'!C4)'
        ps_d = ws_dash.PageSetup
        ps_d.PaperSize = 9          # xlPaperA4
        ps_d.Orientation = 2        # xlLandscape
        ps_d.PrintArea = "$A$1:$H$40"
        ps_d.Zoom = False
        ps_d.FitToPagesWide = 1
        ps_d.FitToPagesTall = 1
        ps_d.CenterHorizontally = True
        ps_d.AlignMarginsHeaderFooter = True
        ps_d.LeftMargin = excel.InchesToPoints(0.45)
        ps_d.RightMargin = excel.InchesToPoints(0.45)
        ps_d.TopMargin = excel.InchesToPoints(0.45)
        ps_d.BottomMargin = excel.InchesToPoints(0.60)
        ps_d.HeaderMargin = excel.InchesToPoints(0.15)
        ps_d.FooterMargin = excel.InchesToPoints(0.25)
        ps_d.DifferentFirstPageHeaderFooter = False
        ps_d.OddAndEvenPagesHeaderFooter = False
        ps_d.LeftFooter = LEFT_FOOTER
        ps_d.CenterFooter = CENTER_FOOTER
        ps_d.RightFooter = RIGHT_FOOTER

        # 3. Saved Tenders: A4 Landscape Print-Ready + Footers
        ps_s = ws_dir.PageSetup
        ps_s.PaperSize = 9          # xlPaperA4
        ps_s.Orientation = 2        # xlLandscape
        ps_s.PrintArea = "$A$1:$H$25"
        ps_s.PrintTitleRows = "$7:$7"
        ps_s.Zoom = False
        ps_s.FitToPagesWide = 1
        ps_s.FitToPagesTall = False
        ps_s.CenterHorizontally = True
        ps_s.AlignMarginsHeaderFooter = True
        ps_s.LeftMargin = excel.InchesToPoints(0.35)
        ps_s.RightMargin = excel.InchesToPoints(0.35)
        ps_s.TopMargin = excel.InchesToPoints(0.40)
        ps_s.BottomMargin = excel.InchesToPoints(0.60)
        ps_s.HeaderMargin = excel.InchesToPoints(0.15)
        ps_s.FooterMargin = excel.InchesToPoints(0.25)
        ps_s.DifferentFirstPageHeaderFooter = False
        ps_s.OddAndEvenPagesHeaderFooter = False
        ps_s.LeftFooter = LEFT_FOOTER
        ps_s.CenterFooter = CENTER_FOOTER
        ps_s.RightFooter = RIGHT_FOOTER

        # Re-protect all 5 sheets
        ws_dash.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)
        ws_data.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=True, AllowSorting=False)
        ws_dir.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=True, AllowSorting=False)
        ws_act.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)
        ws_about.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)

        # Restore Master state & hide tabs
        ws_act.Activate()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        ws_dir.Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # Verification
        assert 'IF(\'Data Sheet\'!C4="","",\'Data Sheet\'!C4)' in ws_dash.Range("A2").Formula
        assert "Mohammad Sohel Rana" in ws_dash.PageSetup.RightFooter
        assert ws_dir.PageSetup.PrintTitleRows == "$7:$7"
        assert ws_dir.PageSetup.PrintArea == "$A$1:$H$25"
        assert ws_dir.PageSetup.FitToPagesWide == 1 and ws_dir.PageSetup.FitToPagesTall is False
        assert "Mohammad Sohel Rana" in ws_dir.PageSetup.RightFooter
        for s in ws_dir.Shapes:
            if s.Name.startswith(("btnNav_", "btnDir_")):
                assert s.DrawingObject.PrintObject is False
        print("[VERIFY] Dashboard A2, PrintSetup, Footers, Saved Tenders PrintArea/TitleRows & PrintObject=False verified.")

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
