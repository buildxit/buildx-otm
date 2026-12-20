"""
Adds the non-printing Open e-GP Portal button on Dashboard (beside btnPrint_Dash)
and updates modBuildX_AppMode.bas in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm,
with mandatory backup to Backups/BuildX_OTM_PRO_v3.3_EgpBtn_Backup_2026-12-07.xlsm.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_EgpBtn_Backup_2026-12-07.xlsm"
APP_BAS = Path("modBuildX_AppMode.bas")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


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

        if wb.VBProject.Protection != 0:
            raise PermissionError("VBAProject is password-protected (Protection=1). Unlock VBAProject in Excel first.")

        ws_dash = wb.Worksheets("Dashboard")
        ws_dash.Visible = -1
        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")

        # Update modBuildX_AppMode in-place
        cm = wb.VBProject.VBComponents("modBuildX_AppMode").CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        lines = [
            ln for ln in APP_BAS.read_text(encoding="utf-8").splitlines()
            if not ln.startswith("Attribute VB_Name")
        ]
        cm.AddFromString("\n".join(lines))

        # Remove old e-GP button if present
        for shp in list(ws_dash.Shapes):
            if shp.Name == "btnEGP_Dash":
                shp.Delete()

        btn_print = ws_dash.Shapes("btnPrint_Dash")
        shp = ws_dash.Shapes.AddShape(
            5,
            btn_print.Left + btn_print.Width + 8.0,
            btn_print.Top,
            128.0,
            btn_print.Height,
        )
        shp.Name = "btnEGP_Dash"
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

        shp.TextFrame2.TextRange.Text = "↗  Open e-GP Portal"
        shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
        shp.TextFrame2.TextRange.Font.Size = 9.0
        shp.TextFrame2.TextRange.Font.Bold = True
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr("0F172A")
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
        shp.TextFrame2.VerticalAnchor = 3
        shp.OnAction = "modBuildX_AppMode.OpenEGPPortal"

        ws_dash.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Restore clean Master state
        wb.Worksheets("Activation").Activate()
        wb.Worksheets("Activation").Range("A2").Select()
        ws_dash.Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        assert ws_dash.Shapes("btnEGP_Dash").DrawingObject.PrintObject is False
        assert ws_dash.Shapes("btnEGP_Dash").OnAction == "modBuildX_AppMode.OpenEGPPortal"
        assert ws_dash.PageSetup.PrintArea == "$A$1:$H$42"
        print("[VERIFY] Open e-GP Portal button & OpenEGPPortal macro added & verified.")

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
