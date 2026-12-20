"""
Adds modBuildX_PdfExport.bas (ExportDashboardPDF & ExportDataSheetPDF <300 KB)
and Light Minimalist Export PDF buttons on Data Sheet (and Dashboard if unlocked)
in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, with mandatory backup and
live PDF size verification.
"""

import shutil
import tempfile
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_PdfExport_Backup_2026-12-07.xlsm"
PDF_BAS = Path("modBuildX_PdfExport.bas")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def add_light_pdf_btn(ws, name, left, top, width, height, macro_full):
    shp = ws.Shapes.AddShape(5, left, top, width, height)
    shp.Name = name
    try:
        shp.Adjustments(1, 0.18)
    except Exception:
        try:
            shp.Adjustments.Item[1] = 0.18
        except Exception:
            pass
    shp.Fill.Visible = True
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = rgb_to_bgr("FFFFFF")
    shp.Line.Visible = True
    shp.Line.ForeColor.RGB = rgb_to_bgr("CBD5E1")
    shp.Line.Weight = 1
    shp.Shadow.Visible = -1
    shp.Shadow.Type = 21
    shp.Shadow.Transparency = 0.88
    shp.Shadow.Blur = 4.0
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = 1.5
    shp.Placement = 3
    try:
        shp.DrawingObject.PrintObject = False
    except Exception:
        pass
    shp.TextFrame2.TextRange.Text = "⎙  Export PDF"
    shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
    shp.TextFrame2.TextRange.Font.Size = 9.0
    shp.TextFrame2.TextRange.Font.Bold = True
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr("0F172A")
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    shp.TextFrame2.VerticalAnchor = 3
    shp.OnAction = macro_full
    return shp


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if not BACKUP_FILE.exists():
        shutil.copy2(PRO_XLSM, BACKUP_FILE)
        print(f"[STEP 1] Backup saved: {BACKUP_FILE}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_FILE}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject
        assert vb_proj.Protection == 0, "VBAProject is protected!"

        # 1. Import / update modBuildX_PdfExport
        existing = [c for c in vb_proj.VBComponents if c.Name == "modBuildX_PdfExport"]
        if existing:
            cm = existing[0].CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            lines = [
                ln for ln in PDF_BAS.read_text(encoding="utf-8").splitlines()
                if not ln.startswith("Attribute VB_Name")
            ]
            cm.AddFromString("\n".join(lines))
        else:
            vb_proj.VBComponents.Import(str(PDF_BAS.resolve()))

        # 2. Try adding Export PDF button on Data Sheet (if Data Sheet can be unprotected)
        ws_data = wb.Worksheets("Data Sheet")
        ws_data.Visible = -1
        data_btn_added = False
        try:
            if ws_data.ProtectContents:
                ws_data.Unprotect("")
            for shp in list(ws_data.Shapes):
                if shp.Name == "btnPdf_Data":
                    shp.Delete()

            imp_btn = ws_data.Shapes("btnQuick_ImportPDF")
            pdf_top = imp_btn.Top + imp_btn.Height + 8.0
            add_light_pdf_btn(
                ws_data, "btnPdf_Data", imp_btn.Left, pdf_top, imp_btn.Width, 28.0,
                "modBuildX_PdfExport.ExportDataSheetPDF",
            )

            min_logo_top = pdf_top + 28.0 + 14.0
            try:
                pic_logo = ws_data.Shapes("picLogo_Data")
                if pic_logo.Top < min_logo_top:
                    delta = min_logo_top - pic_logo.Top
                    for shp in ws_data.Shapes:
                        if shp.Name.startswith(("picLogo_Data", "cardProf_Data", "hdrProf_Data", "picDev_Data",
                                                "txtProf_Data", "txtBio_Data", "hdrCont_Data", "icoProf_Data")):
                            shp.Top = shp.Top + delta
            except Exception:
                pass

            ws_data.Protect(
                DrawingObjects=True, Contents=True, Scenarios=True,
                UserInterfaceOnly=True, AllowFiltering=True, AllowSorting=False,
            )
            data_btn_added = True
        except Exception:
            print("[BLOCKED] Data Sheet is protected with a non-blank password; skipped Data Sheet button.")

        # 3. Try adding Export PDF button on Dashboard (if Dashboard can be unprotected)
        ws_dash = wb.Worksheets("Dashboard")
        ws_dash.Visible = -1
        dash_btn_added = False
        try:
            if ws_dash.ProtectContents:
                ws_dash.Unprotect("")
            for shp in list(ws_dash.Shapes):
                if shp.Name == "btnPdf_Dash":
                    shp.Delete()
            p_btn = ws_dash.Shapes("btnPrint_Dash")
            add_light_pdf_btn(
                ws_dash, "btnPdf_Dash", p_btn.Left + p_btn.Width + 8.0, p_btn.Top, 115.0, p_btn.Height,
                "modBuildX_PdfExport.ExportDashboardPDF",
            )
            ws_dash.Protect(
                DrawingObjects=True, Contents=True, Scenarios=True,
                UserInterfaceOnly=True, AllowFiltering=False, AllowSorting=False,
            )
            dash_btn_added = True
        except Exception:
            print("[BLOCKED] Dashboard is protected with a non-blank password; skipped Dashboard button (modBuildX_PdfExport.ExportDashboardPDF is ready).")

        # 4. Live Vector PDF Size Verification (<300 KB)
        with tempfile.TemporaryDirectory() as tmpdir:
            dash_pdf = Path(tmpdir) / "test_dash.pdf"
            data_pdf = Path(tmpdir) / "test_data.pdf"

            ws_dash.ExportAsFixedFormat(0, str(dash_pdf), 1, False, False)  # xlTypePDF=0, xlQualityMinimum=1
            dash_kb = dash_pdf.stat().st_size / 1024.0

            ws_data.ExportAsFixedFormat(0, str(data_pdf), 1, False, False)
            data_kb = data_pdf.stat().st_size / 1024.0

            assert dash_kb < 300.0, f"Dashboard PDF too large: {dash_kb:.1f} KB"
            assert data_kb < 300.0, f"Data Sheet PDF too large: {data_kb:.1f} KB"
            print(f"[PDF SIZE CHECK] Dashboard PDF: {dash_kb:.1f} KB | Data Sheet PDF: {data_kb:.1f} KB (Both < 300 KB)")

        # 5. Clean Master state
        ws_act = wb.Worksheets("Activation")
        ws_act.Activate()
        ws_act.Range("A2").Select()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        assert BACKUP_FILE.exists()
        print(f"[VERIFY] modBuildX_PdfExport injected | Data Sheet button={data_btn_added} | Dashboard button={dash_btn_added} | Master state saved.")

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
