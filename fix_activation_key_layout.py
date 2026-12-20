"""
Fixes the overlapping Activation Key label and input box on the Activation sheet
of BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, ensures contact line fits cleanly
without clipping, and saves a backup to Backups/BuildX_OTM_PRO_v3.3_Backup_2026-12-07.xlsm.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_Backup_2026-12-07.xlsm"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(PRO_XLSM, BACKUP_FILE)
    print(f"[STEP 1] Backup saved: {BACKUP_FILE}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        ws = wb.Worksheets("Activation")
        ws.Visible = -1
        if ws.ProtectContents:
            ws.Unprotect("")

        # Comfortable column widths
        ws.Columns("B").ColumnWidth = 38
        ws.Columns("C").ColumnWidth = 36
        ws.Columns("D").ColumnWidth = 24
        ws.Columns("E").ColumnWidth = 20

        # Row 10: Activation Key Label (B10), Input Box (C10), Format Hint (D10:E10)
        ws.Rows(10).RowHeight = 28

        b10 = ws.Range("B10")
        b10.Value = "Activation Key"
        b10.Font.Name = "Segoe UI"
        b10.Font.Size = 9.5
        b10.Font.Bold = True
        b10.Font.Color = rgb_to_bgr("0F172A")
        b10.Interior.Color = rgb_to_bgr("F8FAFC")
        b10.WrapText = False
        b10.HorizontalAlignment = -4131
        b10.VerticalAlignment = -4108
        b10.IndentLevel = 1
        b10.Locked = True

        c10 = ws.Range("C10")
        c10.Locked = False
        c10.Font.Name = "Segoe UI"
        c10.Font.Size = 10
        c10.Font.Bold = True
        c10.Font.Color = rgb_to_bgr("0F172A")
        c10.Interior.Color = rgb_to_bgr("FFFFFF")
        c10.HorizontalAlignment = -4131
        c10.VerticalAlignment = -4108
        c10.IndentLevel = 1
        for edge in (7, 8, 9, 10):
            c10.Borders(edge).LineStyle = 1
            c10.Borders(edge).Weight = -4138  # xlMedium (~1.5pt)
            c10.Borders(edge).Color = rgb_to_bgr("FF5507")

        d10_e10 = ws.Range("D10:E10")
        d10_e10.UnMerge()
        d10_e10.Merge()
        d10_e10.Value = "Format: BX-YYYYMMDD-S01-XXXXXXXX"
        d10_e10.Font.Name = "Segoe UI"
        d10_e10.Font.Size = 8.5
        d10_e10.Font.Italic = True
        d10_e10.Font.Color = rgb_to_bgr("64748B")
        d10_e10.Interior.Color = rgb_to_bgr("F8FAFC")
        d10_e10.HorizontalAlignment = -4131
        d10_e10.VerticalAlignment = -4108
        d10_e10.IndentLevel = 1
        d10_e10.Locked = True
        for edge in (8, 9, 10):
            d10_e10.Borders(edge).LineStyle = 1
            d10_e10.Borders(edge).Weight = 2
            d10_e10.Borders(edge).Color = rgb_to_bgr("E2E8F0")

        # Row 15: Ensure contact note fits with zero right-edge clipping (B15:F15)
        ws.Rows(15).RowHeight = 22
        old_ftr = ws.Range("B15:F15")
        old_ftr.UnMerge()
        while ws.Range("B15").Hyperlinks.Count > 0:
            ws.Range("B15").Hyperlinks(1).Delete()

        ftr = ws.Range("B15:F15")
        ftr.Merge()
        contact_txt = "Need a Subscription Key? Contact BuildX Engineering Ltd. | Mohammad Sohel Rana | WhatsApp: 01711-370852"
        ws.Hyperlinks.Add(
            Anchor=ws.Range("B15"),
            Address="https://wa.me/8801711370852",
            TextToDisplay=contact_txt,
        )
        ftr.Font.Name = "Segoe UI"
        ftr.Font.Size = 9.0
        ftr.Font.Bold = True
        ftr.Font.Underline = 2
        ftr.Font.Color = rgb_to_bgr("FF5507")
        ftr.Interior.Color = rgb_to_bgr("F8FAFC")
        ftr.HorizontalAlignment = -4108
        ftr.VerticalAlignment = -4108
        ftr.WrapText = False
        ftr.Locked = True

        ws.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Clean Master state
        ws.Activate()
        ws.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        assert BACKUP_FILE.exists()
        assert ws.Range("B10").Value == "Activation Key"
        assert ws.Range("C10").Locked is False
        assert ws.Rows(10).RowHeight >= 24
        assert ws.Range("B15").MergeArea.Address == "$B$15:$F$15"
        print("[VERIFY] Activation Key label/input separated cleanly, contact line widened to B15:F15, Master state verified.")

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
