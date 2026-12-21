import os
import tempfile
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
LOGO_PATH = os.path.join(PROJECT_DIR, "buildx_logo.png")
DEV_PHOTO = os.path.join(PROJECT_DIR, "developer_photo.jpeg")
ICO_WA = os.path.join(PROJECT_DIR, "icon_whatsapp.png")
ICO_FB = os.path.join(PROJECT_DIR, "icon_facebook.png")
ICO_EM = os.path.join(PROJECT_DIR, "icon_email.png")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
MSO_SHAPE_ROUNDED_RECT = 5
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

NAV_ITEMS = [
    ("btnNav_Dashboard", "Dashboard", "modBuildX_OTM.NavToDashboard", 332.0, 68.0),
    ("btnNav_EvalResult", "Eval Result", "modBuildX_OTM.NavToEvaluationResult", 404.0, 70.0),
    ("btnNav_Data_Sheet", "Data Sheet", "modBuildX_OTM.NavToDataSheet", 478.0, 68.0),
    ("btnNav_Saved_Tenders", "Saved Tenders", "modBuildX_OTM.NavToSavedTenders", 550.0, 78.0),
    ("btnNav_Activation", "License", "modBuildX_OTM.NavToActivation", 632.0, 62.0),
    ("btnNav_About_Us", "About Us", "modBuildX_OTM.NavToAboutUs", 698.0, 64.0),
    ("btnCheckUpdates", "Check for Updates", "modBuildX_Updater.CheckForUpdatesManual", 766.0, 110.0),
]


def rgb(r: int, g: int, b: int) -> int:
    return r | (g << 8) | (b << 16)


def shapes_overlap(a, b) -> bool:
    return not (
        a.Left + a.Width <= b.Left + 0.5
        or b.Left + b.Width <= a.Left + 0.5
        or a.Top + a.Height <= b.Top + 0.5
        or b.Top + b.Height <= a.Top + 0.5
    )


def style_button(shp, text: str, macro: str, active: bool = False, font_size: float = 8.0) -> None:
    shp.Fill.Visible = True
    shp.Fill.Solid()
    if active:
        shp.Fill.ForeColor.RGB = rgb(15, 23, 42)
        fg = rgb(255, 255, 255)
    else:
        shp.Fill.ForeColor.RGB = rgb(255, 255, 255)
        fg = rgb(15, 23, 42)
    shp.Line.Visible = True
    shp.Line.ForeColor.RGB = rgb(203, 213, 225)
    shp.Line.Weight = 1.0
    shp.Shadow.Type = 21
    shp.Shadow.Visible = True
    shp.Shadow.Transparency = 0.85
    shp.Shadow.Blur = 4
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = 1.5
    shp.Placement = 3
    shp.DrawingObject.PrintObject = False

    tf = shp.TextFrame2
    tf.TextRange.Text = text
    tf.TextRange.Font.Name = "Segoe UI"
    tf.TextRange.Font.Size = font_size
    tf.TextRange.Font.Bold = True
    tf.TextRange.Font.Fill.ForeColor.RGB = fg
    tf.VerticalAnchor = 3
    tf.TextRange.ParagraphFormat.Alignment = 2
    tf.MarginLeft = 4
    tf.MarginRight = 4
    tf.MarginTop = 2
    tf.MarginBottom = 2
    tf.WordWrap = 0
    shp.OnAction = macro


def style_card(ws, rng_addr: str) -> None:
    rng = ws.Range(rng_addr)
    rng.Interior.Color = rgb(255, 255, 255)
    rng.Borders.LineStyle = 1
    rng.Borders.Color = rgb(226, 232, 240)
    rng.Borders(11).LineStyle = -4142
    rng.Borders(12).LineStyle = -4142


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
        ws_hub = wb.Worksheets("Dashboard")
        ws_hub.Visible = XL_SHEET_VISIBLE
        if ws_hub.ProtectContents:
            ws_hub.Unprotect(SHEET_PW)

        # Clear all existing cells & shapes on Dashboard
        ws_hub.Cells.Clear()
        for shp in list(ws_hub.Shapes):
            shp.Delete()

        ws_hub.Cells.Interior.Color = rgb(248, 250, 252)  # #F8FAFC
        ws_hub.Cells.Font.Name = "Segoe UI"
        ws_hub.Cells.Font.Size = 10
        ws_hub.Cells.Font.Color = rgb(15, 23, 42)

        col_widths = {1: 3.0, 2: 22.0, 3: 22.0, 4: 22.0, 5: 22.0, 6: 22.0, 7: 3.0, 8: 16.0, 9: 24.0, 10: 24.0}
        for c, w in col_widths.items():
            ws_hub.Columns(c).ColumnWidth = w

        # Row 1: Top Navigation Strip (no overlap with title)
        ws_hub.Rows(1).RowHeight = 38
        ws_hub.Range("A1:J1").Interior.Color = rgb(255, 255, 255)
        ws_hub.Range("B1").Value = "BuildX OTM PRO — Dashboard"
        ws_hub.Range("B1").Font.Size = 13
        ws_hub.Range("B1").Font.Bold = True
        ws_hub.Range("B1").VerticalAlignment = -4108

        for name, label, macro, left_pos, width_val in NAV_ITEMS:
            btn = ws_hub.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, left_pos, 7.0, width_val, 24.0)
            btn.Name = name
            style_button(btn, label, macro, active=(name == "btnNav_Dashboard"), font_size=8.0)

        # Row 1B: Brand Header Strip (B3:J6)
        ws_hub.Rows(2).RowHeight = 10
        for r in range(3, 7):
            ws_hub.Rows(r).RowHeight = 20
        style_card(ws_hub, "B3:J6")

        if os.path.exists(LOGO_PATH):
            pic = ws_hub.Shapes.AddPicture(LOGO_PATH, False, True, 28.0, 54.0, 108.0, 54.0)
            pic.Name = "picHubLogo"
            pic.Placement = 3
            pic.DrawingObject.PrintObject = True

        ws_hub.Range("D4").Value = "BuildX Engineering Ltd."
        ws_hub.Range("D4").Font.Size = 14
        ws_hub.Range("D4").Font.Bold = True
        ws_hub.Range("D5").Value = "Choto Chowrasta, Patuakhali Sadar  |  BuildX OTM Tender Evaluation System"
        ws_hub.Range("D5").Font.Size = 9.5
        ws_hub.Range("D5").Font.Color = rgb(71, 85, 105)
        ws_hub.Range("J4").Value = "v3.5.0 PRO"
        ws_hub.Range("J4").Font.Size = 11
        ws_hub.Range("J4").Font.Bold = True
        ws_hub.Range("J4").Font.Color = rgb(37, 99, 235)
        ws_hub.Range("J4").HorizontalAlignment = -4152  # xlRight

        # Row 2: 2-Column Info Grid (B8:F18 left, H8:J18 right)
        ws_hub.Rows(7).RowHeight = 12
        for r in range(8, 19):
            ws_hub.Rows(r).RowHeight = 20
        style_card(ws_hub, "B8:F18")
        style_card(ws_hub, "H8:J18")

        ws_hub.Range("B9").Value = "PPR 2025 OTM & SOFTWARE CAPABILITIES"
        ws_hub.Range("B9").Font.Size = 10
        ws_hub.Range("B9").Font.Bold = True
        ws_hub.Range("B9").Font.Color = rgb(15, 23, 42)

        bullets = [
            "•  PPR 2025 Schedule-18 SLT: Weighted Avg (0.50*Avg + 0.20*OCE + 0.30*NPPI)",
            "•  Standard Deviation & Threshold Screening; > 1.10x OCE Cap Exclusion",
            "•  Generic Dual-Format e-GP PDF Import (Name Col 2 & Quoted Amount Col 7)",
            "•  Saved Tenders Database: save, reload & manage evaluated tender records",
            "•  < 300 KB Vector PDF Exports with consistent BuildX header/footer branding",
            "•  Screen-Only #EFF6FF Input Highlights (auto-cleared on Print & PDF)",
            "•  GitHub Auto-Updater (buildxit/buildx-otm) with data-preserving migration",
            "•  S01–S99 Device-Locked Licensing & Remember Me Login Persistence",
        ]
        for idx, txt in enumerate(bullets):
            c = ws_hub.Cells(10 + idx, 2)
            c.Value = txt
            c.Font.Size = 9.0
            c.Font.Color = rgb(51, 65, 85)

        # Right Card: Developer & Social Links (no floating buttons over text)
        ws_hub.Range("H9").Value = "DEVELOPER & OFFICIAL SUPPORT"
        ws_hub.Range("H9").Font.Size = 9.0
        ws_hub.Range("H9").Font.Bold = True
        ws_hub.Range("H9").Font.Color = rgb(100, 116, 139)

        dev_left = ws_hub.Cells(10, 8).Left + 4.0
        dev_top = ws_hub.Cells(10, 8).Top + 4.0
        if os.path.exists(DEV_PHOTO):
            dp = ws_hub.Shapes.AddPicture(DEV_PHOTO, False, True, dev_left, dev_top, 72.0, 90.0)
            dp.Name = "picHubDevPhoto"
            dp.Placement = 3
            dp.DrawingObject.PrintObject = False

        ws_hub.Range("I10").Value = "Mohammad Sohel Rana"
        ws_hub.Range("I10").Font.Size = 12
        ws_hub.Range("I10").Font.Bold = True
        ws_hub.Range("I11").Value = "BuildX Engineering Ltd."
        ws_hub.Range("I11").Font.Size = 9.5
        ws_hub.Range("I11").Font.Bold = True
        ws_hub.Range("I11").Font.Color = rgb(51, 65, 85)
        ws_hub.Range("I12").Value = "WhatsApp: 01711-370852"
        ws_hub.Range("I12").Font.Size = 9.5
        ws_hub.Range("I12").Font.Color = rgb(71, 85, 105)
        ws_hub.Range("I13").Value = "Email: hmsiohlbd@gmail.com"
        ws_hub.Range("I13").Font.Size = 9.0
        ws_hub.Range("I13").Font.Color = rgb(71, 85, 105)

        ico_top = ws_hub.Cells(16, 9).Top + 2.0
        ico_base = ws_hub.Cells(16, 9).Left
        for idx, (iname, ipath, url) in enumerate([
            ("icoHub_WhatsApp", ICO_WA, "https://wa.me/8801711370852"),
            ("icoHub_Facebook", ICO_FB, "https://www.facebook.com/sohelbd.ptk"),
            ("icoHub_Email", ICO_EM, "mailto:hmsiohlbd@gmail.com"),
        ]):
            if os.path.exists(ipath):
                ic = ws_hub.Shapes.AddPicture(ipath, False, True, ico_base + idx * 38.0, ico_top, 26.0, 26.0)
                ic.Name = iname
                ic.Placement = 3
                ic.DrawingObject.PrintObject = False
                ws_hub.Hyperlinks.Add(Anchor=ic, Address=url)
        ws_hub.Range("I17").Value = "Click icons: WhatsApp | Facebook | Email"
        ws_hub.Range("I17").Font.Size = 8.5
        ws_hub.Range("I17").Font.Color = rgb(100, 116, 139)

        # Row 3: Menu Section strictly below Info Grid (B20:J26)
        ws_hub.Rows(19).RowHeight = 14
        for r in range(20, 27):
            ws_hub.Rows(r).RowHeight = 20
        style_card(ws_hub, "B20:J26")

        ws_hub.Range("B21").Value = "WORKSPACE LAUNCH MENU"
        ws_hub.Range("B21").Font.Size = 10
        ws_hub.Range("B21").Font.Bold = True
        ws_hub.Range("B21").Font.Color = rgb(15, 23, 42)

        row3_top1 = ws_hub.Cells(22, 2).Top + 6.0
        row3_top2 = row3_top1 + 42.0
        card_left = ws_hub.Cells(22, 2).Left + 14.0
        card_right = ws_hub.Cells(22, 10).Left + ws_hub.Cells(22, 10).Width - 14.0
        gap_x = 24.0
        btn_w = (card_right - card_left - 2 * gap_x) / 3.0
        col_x = [card_left, card_left + btn_w + gap_x, card_left + 2 * (btn_w + gap_x)]

        menu_cards = [
            ("btnHub_EvalResult", "Evaluation Result", "modBuildX_OTM.NavToEvaluationResult", col_x[0], row3_top1, True),
            ("btnHub_DataSheet", "Data Sheet", "modBuildX_OTM.NavToDataSheet", col_x[1], row3_top1, False),
            ("btnHub_Saved", "Saved Tenders", "modBuildX_OTM.NavToSavedTenders", col_x[2], row3_top1, False),
            ("btnHub_License", "License & Activation", "modBuildX_OTM.NavToActivation", col_x[0], row3_top2, False),
            ("btnHub_About", "About Us", "modBuildX_OTM.NavToAboutUs", col_x[1], row3_top2, False),
            ("btnHub_Updates", "Check for Updates", "modBuildX_Updater.CheckForUpdatesManual", col_x[2], row3_top2, False),
        ]
        for name, cap, macro, l_pos, t_pos, is_prim in menu_cards:
            b = ws_hub.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, l_pos, t_pos, btn_w, 32.0)
            b.Name = name
            style_button(b, cap, macro, active=is_prim, font_size=9.5)

        ws_hub.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, False, False)

        # Verify ZERO overlapping shapes on Dashboard
        shps = list(ws_hub.Shapes)
        overlaps = []
        for i in range(len(shps)):
            for j in range(i + 1, len(shps)):
                if shapes_overlap(shps[i], shps[j]):
                    overlaps.append((shps[i].Name, shps[j].Name))
        if overlaps:
            raise RuntimeError(f"Overlapping shapes on Dashboard: {overlaps}")
        print(f"Dashboard redesigned (3 rows): {len(shps)} shapes, Overlaps=0.")

        # Verify PDF exports & 0 formula errors
        ws_eval = wb.Worksheets("Evaluation Result")
        ws_data = wb.Worksheets("Data Sheet")
        ws_eval.Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VISIBLE
        with tempfile.TemporaryDirectory() as tmpdir:
            ep = os.path.join(tmpdir, "Eval.pdf")
            dp = os.path.join(tmpdir, "Data.pdf")
            ws_eval.ExportAsFixedFormat(XL_TYPE_PDF, ep, XL_QUALITY_MINIMUM, False, False, OpenAfterPublish=False)
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", False)
            ws_data.ExportAsFixedFormat(XL_TYPE_PDF, dp, XL_QUALITY_MINIMUM, False, False, OpenAfterPublish=False)
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
            print(f"PDF export test PASSED: Evaluation Result={os.path.getsize(ep)/1024:.1f} KB, Data Sheet={os.path.getsize(dp)/1024:.1f} KB")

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
        ws_hub.Visible = XL_SHEET_VERY_HIDDEN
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
