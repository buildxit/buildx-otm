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


def make_high_dpi_left_header(dest_png: str) -> str:
    # 300 DPI crisp composite PNG (1200x150 px) -> Excel Height=36pt (~288pt wide)
    ps = (
        f"Add-Type -AssemblyName System.Drawing; "
        f"$img = [System.Drawing.Image]::FromFile('{LOGO_SRC}'); "
        f"$bmp = New-Object System.Drawing.Bitmap(1200, 150); "
        f"$bmp.SetResolution(300, 300); "
        f"$g = [System.Drawing.Graphics]::FromImage($bmp); "
        f"$g.Clear([System.Drawing.Color]::White); "
        f"$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality; "
        f"$g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit; "
        f"$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic; "
        f"$g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality; "
        f"$g.DrawImage($img, 0, 6, 276, 138); "
        f"$f1 = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold); "
        f"$f2 = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Regular); "
        f"$b1 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(15, 23, 42)); "
        f"$b2 = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(51, 65, 85)); "
        f"$g.DrawString('BuildX Engineering Ltd.', $f1, $b1, 296, 16); "
        f"$g.DrawString('Choto Chowrasta, Patuakhali Sadar', $f2, $b2, 296, 84); "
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
        hdr_png = make_high_dpi_left_header(os.path.join(tmpdir, "bx_hdr_sharp.png"))
        print(f"Created high-DPI LeftHeader PNG: {os.path.getsize(hdr_png)} bytes")

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False

            wb = excel.Workbooks.Open(XLSM_PATH)

            for sname in ("Evaluation Result", "Data Sheet", "Saved Tenders"):
                ws = wb.Worksheets(sname)
                if ws.ProtectContents:
                    ws.Unprotect(SHEET_PW)
                ps = ws.PageSetup
                ps.PaperSize = XL_PAPER_A4
                ps.Orientation = XL_LANDSCAPE
                ps.AlignMarginsHeaderFooter = True
                ps.ScaleWithDocHeaderFooter = False
                ps.LeftMargin = 27.4
                ps.RightMargin = 27.4
                ps.TopMargin = 62.0
                ps.HeaderMargin = 16.0
                ps.BottomMargin = 46.8
                ps.FooterMargin = 16.0
                ps.CenterHorizontally = True
                ps.CenterVertically = False

                if sname == "Evaluation Result":
                    ps.PrintArea = "$A$1:$H$40"
                    ps.Zoom = False
                    ps.FitToPagesWide = 1
                    ps.FitToPagesTall = 1

                ps.LeftHeaderPicture.Filename = hdr_png
                ps.LeftHeaderPicture.LockAspectRatio = True
                ps.LeftHeaderPicture.Height = 36

                ps.LeftHeader = "&G"
                ps.CenterHeader = ""
                ps.RightHeader = (
                    '&"Segoe UI"&B&12&K0F172A BuildX OTM Tender Evaluation System\n'
                    '&B&9&K475569 Version 3.5.0'
                )

                ps.LeftFooter = (
                    '&"Segoe UI"&9&B&K0F172A BuildX OTM Tender Evaluation System\n'
                    '&B&K475569 Powered by BuildX Engineering Ltd.'
                )
                ps.CenterFooter = '&"Segoe UI"&9&K475569 Page &P of &N'
                ps.RightFooter = (
                    '&"Segoe UI"&9&B&K0F172A Developed by Mohammad Sohel Rana\n'
                    '&B&K475569 WhatsApp: 01711-370852'
                )

                allow_f = sname in ("Data Sheet", "Saved Tenders")
                ws.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, allow_f, False)

            print("Updated high-DPI header & ScaleWithDocHeaderFooter=False on Evaluation Result, Data Sheet, and Saved Tenders.")

            ws_eval = wb.Worksheets("Evaluation Result")
            ws_data = wb.Worksheets("Data Sheet")
            ws_eval.Visible = XL_SHEET_VISIBLE
            ws_data.Visible = XL_SHEET_VISIBLE

            eval_pdf = os.path.join(tmpdir, "EvalResult_Sharp.pdf")
            data_pdf = os.path.join(tmpdir, "DataSheet_Sharp.pdf")

            ws_eval.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=eval_pdf,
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

            ekb = os.path.getsize(eval_pdf) / 1024.0
            dkb = os.path.getsize(data_pdf) / 1024.0
            print(f"PDF export test PASSED: Evaluation Result={ekb:.1f} KB, Data Sheet={dkb:.1f} KB")
            assert ekb < 350.0 and dkb < 350.0

            excel.CalculateFull()
            errs = []
            for sname, mr, mc in [
                ("Data Sheet", 260, 12), ("Evaluation Result", 42, 8), ("Dashboard", 35, 10),
                ("Saved Tenders", 110, 8), ("Activation", 40, 10), ("About Us", 40, 12),
                ("LicenseData", 25, 4), ("Database", 10, 13),
            ]:
                errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
            if errs:
                raise RuntimeError(f"Formula errors detected: {errs[:5]}")
            print("Formula error scan: 0 errors across all 8 sheets.")

            wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
            wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
            wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
            ws_eval.Visible = XL_SHEET_VERY_HIDDEN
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
