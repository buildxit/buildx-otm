import os
import subprocess
import tempfile
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
LOGO_SRC = os.path.join(PROJECT_DIR, "buildx_logo.png")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_LANDSCAPE = 2
XL_PAPER_A4 = 9
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
HIGHLIGHT_BGR = 239 | (246 << 8) | (255 << 16)
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def load_code(filename: str) -> str:
    with open(os.path.join(PROJECT_DIR, filename), "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def make_left_header_banner(dest_png: str) -> str:
    # Composite logo + 2-line brand text so Line 2 aligns pixel-for-pixel under Line 1
    ps = (
        f"Add-Type -AssemblyName System.Drawing; "
        f"$img = [System.Drawing.Image]::FromFile('{LOGO_SRC}'); "
        f"$bmp = New-Object System.Drawing.Bitmap(520, 76); "
        f"$bmp.SetResolution(150, 150); "
        f"$g = [System.Drawing.Graphics]::FromImage($bmp); "
        f"$g.Clear([System.Drawing.Color]::Transparent); "
        f"$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias; "
        f"$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit; "
        f"$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic; "
        f"$g.DrawImage($img, 0, 6, 128, 64); "
        f"$f1 = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold); "
        f"$f2 = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Regular); "
        f"$b1 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(15, 23, 42)); "
        f"$b2 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(71, 85, 105)); "
        f"$g.DrawString('BuildX Engineering Ltd.', $f1, $b1, 140, 8); "
        f"$g.DrawString('Choto Chowrasta, Patuakhali Sadar', $f2, $b2, 140, 42); "
        f"$bmp.Save('{dest_png}', [System.Drawing.Imaging.ImageFormat]::Png); "
        f"$f1.Dispose(); $f2.Dispose(); $b1.Dispose(); $b2.Dispose(); $g.Dispose(); $bmp.Dispose(); $img.Dispose()"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
    return dest_png


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
    with tempfile.TemporaryDirectory() as tmpdir:
        hdr_png = make_left_header_banner(os.path.join(tmpdir, "bx_hdr_left.png"))
        print(f"Created composite LeftHeader banner: {os.path.getsize(hdr_png)} bytes")

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False

            wb = excel.Workbooks.Open(XLSM_PATH)

            # Update modBuildX_PdfExport (Dashboard PrintArea = $A$1:$H$40)
            cm = wb.VBProject.VBComponents("modBuildX_PdfExport").CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(load_code("modBuildX_PdfExport.bas"))

            # Remove duplicate in-sheet footer on Dashboard Row 42 (PrintArea = $A$1:$H$40)
            ws_dash = wb.Worksheets("Dashboard")
            if ws_dash.ProtectContents:
                ws_dash.Unprotect(SHEET_PW)
            ws_dash.Rows(42).ClearContents()
            ws_dash.Rows(41).ClearContents()
            ws_dash.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, False, False)

            for sname in ("Dashboard", "Data Sheet", "Saved Tenders"):
                ws = wb.Worksheets(sname)
                if ws.ProtectContents:
                    ws.Unprotect(SHEET_PW)
                ps = ws.PageSetup
                ps.PaperSize = XL_PAPER_A4
                ps.Orientation = XL_LANDSCAPE
                ps.AlignMarginsHeaderFooter = True
                ps.LeftMargin = 28.8     # 0.40 in
                ps.RightMargin = 28.8    # 0.40 in
                ps.TopMargin = 54.0      # 0.75 in
                ps.BottomMargin = 46.8   # 0.65 in
                ps.HeaderMargin = 18.0   # 0.25 in
                ps.FooterMargin = 18.0   # 0.25 in
                ps.CenterHorizontally = True
                ps.CenterVertically = False

                if sname == "Dashboard":
                    ps.PrintArea = "$A$1:$H$40"
                    ps.Zoom = False
                    ps.FitToPagesWide = 1
                    ps.FitToPagesTall = 1

                ps.LeftHeaderPicture.Filename = hdr_png
                ps.LeftHeaderPicture.LockAspectRatio = True
                ps.LeftHeaderPicture.Height = 28

                ps.LeftHeader = "&G"
                ps.CenterHeader = ""
                ps.RightHeader = (
                    '&"Segoe UI"&B&10&K0F172A BuildX OTM Tender Evaluation System\n'
                    '&B&8&K475569 Version 3.5.0'
                )

                ps.LeftFooter = (
                    '&"Segoe UI"&8&B&K0F172A BuildX OTM Tender Evaluation System\n'
                    '&B&K475569 Powered by BuildX Engineering Ltd.'
                )
                ps.CenterFooter = '&"Segoe UI"&8&K475569 Page &P of &N'
                ps.RightFooter = (
                    '&"Segoe UI"&8&B&K0F172A Developed by Mohammad Sohel Rana\n'
                    '&B&K475569 WhatsApp: 01711-370852'
                )

                allow_f = sname in ("Data Sheet", "Saved Tenders")
                ws.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, allow_f, False)

            print("Aligned header & footer margins and removed duplicate Dashboard footer.")

            ws_data = wb.Worksheets("Data Sheet")
            ws_dash.Visible = XL_SHEET_VISIBLE
            ws_data.Visible = XL_SHEET_VISIBLE

            dash_pdf = os.path.join(tmpdir, "Dash_Aligned.pdf")
            data_pdf = os.path.join(tmpdir, "Data_Aligned.pdf")

            ws_dash.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=dash_pdf,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )

            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", False)
            ws_data.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=data_pdf,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
            assert int(ws_data.Range("C3").Interior.Color) == HIGHLIGHT_BGR

            dash_kb = os.path.getsize(dash_pdf) / 1024.0
            data_kb = os.path.getsize(data_pdf) / 1024.0
            print(f"PDF export test PASSED: Dashboard={dash_kb:.1f} KB, Data Sheet={data_kb:.1f} KB, C3 highlight restored.")
            assert dash_kb < 300.0 and data_kb < 300.0

            excel.CalculateFull()
            errs = []
            for sname, mr, mc in [
                ("Data Sheet", 260, 12), ("Dashboard", 42, 8), ("Saved Tenders", 110, 8),
                ("Activation", 40, 10), ("About Us", 40, 12), ("LicenseData", 25, 4), ("Database", 10, 13),
            ]:
                errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
            if errs:
                raise RuntimeError(f"Formula errors detected: {errs[:5]}")
            print("Formula error scan: 0 errors across all 7 sheets.")

            wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
            wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
            ws_dash.Visible = XL_SHEET_VERY_HIDDEN
            ws_data.Visible = XL_SHEET_VERY_HIDDEN
            wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
            wb.Worksheets("LicenseData").Visible = XL_SHEET_VERY_HIDDEN
            wb.Worksheets("Database").Visible = XL_SHEET_VERY_HIDDEN
            wb.Worksheets("Activation").Activate()

            win = excel.ActiveWindow
            win.DisplayWorkbookTabs = False
            win.DisplayHeadings = False

            wb.Save()
            print("Saved BuildX_OTM_Tender_Evaluation_PRO_250.xlsm in clean Master state.")
        finally:
            if wb is not None:
                wb.Close(SaveChanges=False)
            if excel is not None:
                excel.Quit()
            pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
