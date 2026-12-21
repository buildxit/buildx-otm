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
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
HIGHLIGHT_BGR = 239 | (246 << 8) | (255 << 16)
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def make_print_logo(dest_png: str) -> str:
    ps = (
        f"Add-Type -AssemblyName System.Drawing; "
        f"$img = [System.Drawing.Image]::FromFile('{LOGO_SRC}'); "
        f"$bmp = New-Object System.Drawing.Bitmap(96, 48); "
        f"$g = [System.Drawing.Graphics]::FromImage($bmp); "
        f"$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic; "
        f"$g.DrawImage($img, 0, 0, 96, 48); "
        f"$bmp.Save('{dest_png}', [System.Drawing.Imaging.ImageFormat]::Png); "
        f"$g.Dispose(); $bmp.Dispose(); $img.Dispose()"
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
        tiny_logo = make_print_logo(os.path.join(tmpdir, "bx_print_logo.png"))

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False

            wb = excel.Workbooks.Open(XLSM_PATH)

            for sname in ("Dashboard", "Data Sheet", "Saved Tenders"):
                ws = wb.Worksheets(sname)
                if ws.ProtectContents:
                    ws.Unprotect(SHEET_PW)
                ps = ws.PageSetup
                ps.TopMargin = 54.0      # 0.75 in
                ps.HeaderMargin = 18.0   # 0.25 in
                ps.BottomMargin = 46.8   # 0.65 in
                ps.FooterMargin = 18.0   # 0.25 in

                ps.LeftHeaderPicture.Filename = tiny_logo
                ps.LeftHeaderPicture.LockAspectRatio = True
                ps.LeftHeaderPicture.Height = 26

                ps.LeftHeader = (
                    '&G &"Segoe UI"&B&11&K0F172A BuildX Engineering Ltd.\n'
                    '&B&9&K475569 Choto Chowrasta, Patuakhali Sadar'
                )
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

            print("Polished PageSetup header & footer on Dashboard, Data Sheet, and Saved Tenders.")

            ws_dash = wb.Worksheets("Dashboard")
            ws_data = wb.Worksheets("Data Sheet")
            ws_dash.Visible = XL_SHEET_VISIBLE
            ws_data.Visible = XL_SHEET_VISIBLE

            # Test PDF exports & highlight toggle
            dash_pdf = os.path.join(tmpdir, "Dash_Polish.pdf")
            data_pdf = os.path.join(tmpdir, "Data_Polish.pdf")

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

            # Formula error scan & clean Master state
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
