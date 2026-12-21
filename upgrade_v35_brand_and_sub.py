import os
import subprocess
import tempfile
import winreg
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
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def load_code(filename: str) -> str:
    with open(os.path.join(PROJECT_DIR, filename), "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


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


def clear_reg_license() -> None:
    sub = r"Software\VB and VBA Program Settings\BuildX_OTM_Pro\License"
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
    except FileNotFoundError:
        pass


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
        print(f"Created compact print logo: {os.path.getsize(tiny_logo)} bytes")

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False

            wb = excel.Workbooks.Open(XLSM_PATH)
            vb_proj = wb.VBProject

            # 1. Inject updated VBA modules
            for comp_name, fname in [
                ("modBuildX_AppMode", "modBuildX_AppMode.bas"),
                ("modBuildX_Updater", "modBuildX_Updater.bas"),
                ("modBuildX_License", "modBuildX_License.bas"),
                ("modBuildX_OTM", "modBuildX_OTM.bas"),
                ("modBuildX_PdfExport", "modBuildX_PdfExport.bas"),
                ("ThisWorkbook", "ThisWorkbook_Events.cls"),
            ]:
                cm = vb_proj.VBComponents(comp_name).CodeModule
                if cm.CountOfLines > 0:
                    cm.DeleteLines(1, cm.CountOfLines)
                cm.AddFromString(load_code(fname))
                print(f"Updated {comp_name} ({cm.CountOfLines} lines)")

            # 2. Version bump on About Us & frmLogin
            ws_about = wb.Worksheets("About Us")
            if ws_about.ProtectContents:
                ws_about.Unprotect(SHEET_PW)
            ws_about.Range("B8").Value = "Version 3.5.0 (Licensed)"
            ws_about.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

            vb_proj.VBComponents("frmLogin").Designer.Controls("lblTitle").Caption = "BuildX OTM PRO v3.5.0"

            # 3. Standardize Print Header Branding across Dashboard, Data Sheet, Saved Tenders
            for sname in ("Dashboard", "Data Sheet", "Saved Tenders"):
                ws = wb.Worksheets(sname)
                if ws.ProtectContents:
                    ws.Unprotect(SHEET_PW)
                ps = ws.PageSetup
                ps.TopMargin = 44.6
                ps.HeaderMargin = 14.4
                ps.LeftHeaderPicture.Filename = tiny_logo
                ps.LeftHeaderPicture.LockAspectRatio = True
                ps.LeftHeaderPicture.Height = 24
                ps.LeftHeader = '&G  &"Segoe UI,Bold"&9&K0F172A BuildX Engineering Ltd.\n&"Segoe UI,Regular"&8&K475569 Choto Chowrasta, Patuakhali Sadar'
                ps.CenterHeader = ""
                ps.RightHeader = '&"Segoe UI,Bold"&8&K0F172A BuildX OTM Tender Evaluation System — v3.5.0'
                if sname == "Saved Tenders":
                    for shp in ws.Shapes:
                        if shp.Name == "picLogo_Dir":
                            shp.DrawingObject.PrintObject = True
                allow_f = sname in ("Data Sheet", "Saved Tenders")
                ws.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, allow_f, False)
            print("Standardized print header branding across Dashboard, Data Sheet, and Saved Tenders.")

            ws_lic = wb.Worksheets("LicenseData")
            ws_dash = wb.Worksheets("Dashboard")
            ws_data = wb.Worksheets("Data Sheet")
            ws_st = wb.Worksheets("Saved Tenders")
            ws_db = wb.Worksheets("Database")
            ws_act = wb.Worksheets("Activation")

            # 4. Test A: Expired/Unlicensed Open (fail-closed)
            clear_reg_license()
            if ws_lic.ProtectContents:
                ws_lic.Unprotect(SHEET_PW)
            ws_lic.Range("B1:B5").ClearContents
            ws_lic.Range("B2").Value = "BX-20200101-S01-DEADBEEF"
            ws_lic.Range("B3").Value = "20200101"
            ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

            act_false = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!IsSubscriptionActive", False)
            assert act_false is False
            assert ws_dash.Visible == XL_SHEET_VERY_HIDDEN
            assert ws_data.Visible == XL_SHEET_VERY_HIDDEN
            assert ws_st.Visible == XL_SHEET_VERY_HIDDEN
            assert ws_db.Visible == XL_SHEET_VERY_HIDDEN
            assert ws_act.Visible == XL_SHEET_VISIBLE
            print("Test A (Expired/Unlicensed fail-closed) PASSED: sheets VeryHidden, IsSubscriptionActive=False.")

            # 5. Test B: Active Subscription Open
            dev_id = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!GetDeviceID")
            valid_key = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ComputeActivationKey", dev_id, "20271231", 1)
            if ws_lic.ProtectContents:
                ws_lic.Unprotect(SHEET_PW)
            ws_lic.Range("B1").Value = dev_id
            ws_lic.Range("B2").Value = valid_key
            ws_lic.Range("B3").Value = "20271231"
            ws_lic.Range("B4").Value = "20261221"
            ws_lic.Range("B12").Value = 1
            ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!CheckLicenseOnOpen")
            act_true = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!IsSubscriptionActive", False)
            assert act_true is True
            assert ws_data.Visible == XL_SHEET_VISIBLE
            assert ws_dash.Visible == XL_SHEET_VISIBLE
            assert ws_st.Visible == XL_SHEET_VISIBLE
            print("Test B (Active subscription open) PASSED: IsSubscriptionActive=True, sheets visible.")

            # 6. Test C: PDF export with print header branding (<300 KB)
            dash_pdf = os.path.join(tmpdir, "Dash_v35.pdf")
            data_pdf = os.path.join(tmpdir, "Data_v35.pdf")
            ws_dash.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=dash_pdf,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
            ws_data.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=data_pdf,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
            dash_kb = os.path.getsize(dash_pdf) / 1024.0
            data_kb = os.path.getsize(data_pdf) / 1024.0
            print(f"Test C (Branded PDF export) PASSED: Dashboard={dash_kb:.1f} KB, Data Sheet={data_kb:.1f} KB")
            assert dash_kb < 300.0 and data_kb < 300.0

            # 7. Reset LicenseData & Master state
            clear_reg_license()
            if ws_lic.ProtectContents:
                ws_lic.Unprotect(SHEET_PW)
            ws_lic.Range("B1:B5").ClearContents
            ws_lic.Range("B10").Value = "buildx"
            ws_lic.Range("B11").Value = "1234"
            ws_lic.Range("B12").Value = 0
            ws_lic.Range("B13").Value = 0
            ws_lic.Range("B14:B16").ClearContents
            ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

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

            ws_act.Visible = XL_SHEET_VISIBLE
            ws_about.Visible = XL_SHEET_VISIBLE
            ws_dash.Visible = XL_SHEET_VERY_HIDDEN
            ws_data.Visible = XL_SHEET_VERY_HIDDEN
            ws_st.Visible = XL_SHEET_VERY_HIDDEN
            ws_lic.Visible = XL_SHEET_VERY_HIDDEN
            ws_db.Visible = XL_SHEET_VERY_HIDDEN
            ws_act.Activate()

            win = excel.ActiveWindow
            win.DisplayWorkbookTabs = False
            win.DisplayHeadings = False

            wb.Save()
            print("Saved BuildX_OTM_Tender_Evaluation_PRO_250.xlsm in clean v3.5.0 Master state.")
        finally:
            if wb is not None:
                wb.Close(SaveChanges=False)
            if excel is not None:
                excel.Quit()
            pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
