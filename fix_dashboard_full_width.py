import os
import tempfile
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_LANDSCAPE = 2
XL_PAPER_A4 = 9
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
HIGHLIGHT_BGR = 239 | (246 << 8) | (255 << 16)
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)
        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_dash.Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VISIBLE

        if ws_dash.ProtectContents:
            ws_dash.Unprotect(SHEET_PW)

        # 1. Scale Dashboard columns A..H proportionally to match A4 Landscape aspect ratio (~1.56)
        new_widths = {
            1: 21.5,
            2: 21.5,
            3: 37.0,
            4: 21.5,
            5: 21.5,
            6: 21.5,
            7: 23.0,
            8: 37.0,
        }
        for col, w in new_widths.items():
            ws_dash.Columns(col).ColumnWidth = w

        total_w = sum(ws_dash.Columns(c).Width for c in range(1, 9))
        total_h = sum(ws_dash.Rows(r).Height for r in range(1, 41))
        print(f"Dashboard scaled A1:H40 -> total_w={total_w:.1f}pt, total_h={total_h:.1f}pt, ratio={total_w/total_h:.2f}")

        # 2. Shift right-side profile card & icons (anything with Left > 760 and not top nav) clear of Col H
        target_card_left = total_w + 24.0
        for shp in ws_dash.Shapes:
            if shp.Top >= 40 and shp.Left > 760:
                if "Group" in shp.Name:
                    delta = target_card_left - shp.Left
                    shp.Left = target_card_left
                    for s2 in ws_dash.Shapes:
                        if s2.Name.startswith("icoProf_Dash"):
                            s2.Left = s2.Left + delta
                    print(f"Shifted {shp.Name} by +{delta:.1f}pt to Left={shp.Left:.1f}")
                    break

        # 3. Snap PageSetup margins & Dashboard full-page fit across Dashboard, Data Sheet, Saved Tenders
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders"):
            ws = wb.Worksheets(sname)
            if ws.ProtectContents:
                ws.Unprotect(SHEET_PW)
            ps = ws.PageSetup
            ps.PaperSize = XL_PAPER_A4
            ps.Orientation = XL_LANDSCAPE
            ps.AlignMarginsHeaderFooter = True
            ps.LeftMargin = 27.4     # 0.38 in
            ps.RightMargin = 27.4    # 0.38 in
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
            allow_f = sname in ("Data Sheet", "Saved Tenders")
            ws.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, allow_f, False)

        # 4. Verify PDF exports (<300 KB) & input highlights
        with tempfile.TemporaryDirectory() as tmpdir:
            dash_pdf = os.path.join(tmpdir, "Dash_FullWidth.pdf")
            data_pdf = os.path.join(tmpdir, "Data_FullWidth.pdf")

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
            print(f"PDF export test PASSED: Dashboard={dash_kb:.1f} KB, Data Sheet={data_kb:.1f} KB")
            assert dash_kb < 300.0 and data_kb < 300.0

        # 5. Formula error scan & clean Master state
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
