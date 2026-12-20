"""
Adds a non-printing Swiss Light Brand & Developer Card in the open right-side
whitespace of Dashboard (J6:L16, outside A1:H42 PrintArea) in
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, with mandatory backup.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_RightCard_Backup_2026-12-07.xlsm"
LOGO_PATH = Path("buildx_logo.png")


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
        ws = wb.Worksheets("Dashboard")
        ws.Visible = -1
        if ws.ProtectContents:
            ws.Unprotect("")

        # Remove any previous brand card / logo on Dashboard
        for shp in list(ws.Shapes):
            if shp.Name in ("cardBrand_Dash", "picBrandLogo_Dash"):
                shp.Delete()

        anchor = ws.Range("J6:L16")
        card_left = anchor.Left
        card_top = anchor.Top
        card_w = min(anchor.Width, 235.0)
        card_h = max(anchor.Height, 178.0)

        card = ws.Shapes.AddShape(5, card_left, card_top, card_w, card_h)
        card.Name = "cardBrand_Dash"
        try:
            card.Adjustments(1, 0.06)
        except Exception:
            try:
                card.Adjustments.Item[1] = 0.06
            except Exception:
                pass

        card.Fill.Visible = True
        card.Fill.Solid()
        card.Fill.ForeColor.RGB = rgb_to_bgr("FFFFFF")
        card.Line.Visible = True
        card.Line.ForeColor.RGB = rgb_to_bgr("E2E8F0")
        card.Line.Weight = 1

        card.Shadow.Visible = -1
        card.Shadow.Type = 21
        card.Shadow.Transparency = 0.88
        card.Shadow.Blur = 5.0
        card.Shadow.OffsetX = 0
        card.Shadow.OffsetY = 2.0

        card.Placement = 3  # xlFreeFloating
        try:
            card.DrawingObject.PrintObject = False
        except Exception:
            pass

        # Text layout inside card below logo
        tf = card.TextFrame2
        tf.MarginLeft = 14
        tf.MarginRight = 14
        tf.MarginTop = 58
        tf.MarginBottom = 12
        tf.WordWrap = -1
        tf.VerticalAnchor = 1  # msoAnchorTop

        lines_spec = [
            ("BuildX Engineering Ltd.", 10.0, True, "0F172A"),
            ("e-GP OTM Evaluation Suite", 8.5, False, "475569"),
            (" ", 7.0, False, "64748B"),
            ("Developed by", 8.0, False, "64748B"),
            ("Mohammad Sohel Rana", 9.5, True, "FF5507"),
            ("WhatsApp: 01711-370852", 8.5, False, "334155"),
        ]
        tf.TextRange.Text = "\r".join(txt for txt, _, _, _ in lines_spec)

        pos = 1
        for txt, sz, is_bold, col_hex in lines_spec:
            ln = tf.TextRange.GetCharacters(pos, len(txt))
            ln.Font.Name = "Segoe UI"
            ln.Font.Size = sz
            ln.Font.Bold = -1 if is_bold else 0
            ln.Font.Fill.ForeColor.RGB = rgb_to_bgr(col_hex)
            ln.ParagraphFormat.Alignment = 1  # msoAlignLeft
            pos += len(txt) + 1

        # Embed buildx_logo.png at top-left inside card
        if LOGO_PATH.exists():
            pic = ws.Shapes.AddPicture(
                str(LOGO_PATH.resolve()), False, True,
                card_left + 14.0, card_top + 14.0, -1, -1
            )
            pic.Name = "picBrandLogo_Dash"
            pic.LockAspectRatio = -1
            pic.Height = 32.0
            pic.Placement = 3
            try:
                pic.DrawingObject.PrintObject = False
            except Exception:
                pass

        ws.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Clean Master state
        wb.Worksheets("Activation").Activate()
        wb.Worksheets("Activation").Range("A2").Select()
        ws.Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        # Verification
        assert BACKUP_FILE.exists()
        assert ws.Shapes("cardBrand_Dash").DrawingObject.PrintObject is False
        assert ws.Shapes("picBrandLogo_Dash").DrawingObject.PrintObject is False
        btn_print = ws.Shapes("btnPrint_Dash")
        assert card.Top > btn_print.Top + btn_print.Height + 10
        assert ws.PageSetup.PrintArea == "$A$1:$H$42"
        print("[VERIFY] Dashboard Brand & Developer Card (J6:L16, PrintObject=False) & Master state verified.")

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
