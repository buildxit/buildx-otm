"""
Adds unified pixel-identical Top Navigation Bar (Top=7, Left=520/612/704/796)
across Dashboard, Data Sheet, Activation, and the new Executive About Us sheet
(with buildx_logo.png and developer_photo.jpeg) in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_OTM = Path("modBuildX_OTM.bas")
BAS_LIC = Path("modBuildX_License.bas")
LOGO_PATH = Path("buildx_logo.png")
PHOTO_PATH = Path("developer_photo.jpeg")

STEEL_NAVY = "0F172A"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
WHISPER = "F8FAFC"
SLATE_HDR = "F1F5F9"
SUBTLE_BORDER = "E2E8F0"
INPUT_BORDER = "CBD5E1"
MUTED_SLATE = "64748B"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def add_top_nav_bar(ws, active_key: str):
    """Place 4 identical pill nav buttons at exact same coordinates in Row 1."""
    for shp in list(ws.Shapes):
        if shp.Name.startswith("btnNav_"):
            shp.Delete()

    ws.Rows(1).RowHeight = 38

    specs = [
        ("Dashboard", 520.0, "Dashboard", "modBuildX_OTM.NavToDashboard"),
        ("Data Sheet", 612.0, "Data Sheet", "modBuildX_OTM.NavToDataSheet"),
        ("Activation", 704.0, "License", "modBuildX_OTM.NavToActivation"),
        ("About Us", 796.0, "About Us", "modBuildX_OTM.NavToAboutUs"),
    ]
    for key, left_pt, caption, macro_full in specs:
        is_active = (key == active_key)
        shp = ws.Shapes.AddShape(5, left_pt, 7.0, 86.0, 24.0)
        shp.Name = f"btnNav_{key.replace(' ', '_')}"
        try:
            shp.Adjustments(1, 0.22)
        except Exception:
            try:
                shp.Adjustments.Item[1] = 0.22
            except Exception:
                pass

        shp.Fill.Visible = True
        shp.Fill.Solid()
        if is_active:
            shp.Fill.ForeColor.RGB = rgb_to_bgr(BUILDX_ORANGE)
            shp.Line.Visible = False
            text_hex = WHITE
            sh_trans, sh_blur, sh_y = 0.82, 4, 1.5
        else:
            shp.Fill.ForeColor.RGB = rgb_to_bgr(WHITE)
            shp.Line.Visible = True
            shp.Line.ForeColor.RGB = rgb_to_bgr(INPUT_BORDER)
            shp.Line.Weight = 1
            text_hex = STEEL_NAVY
            sh_trans, sh_blur, sh_y = 0.90, 3, 1.0

        shp.Shadow.Visible = -1
        shp.Shadow.Type = 21
        shp.Shadow.Transparency = sh_trans
        shp.Shadow.Blur = sh_blur
        shp.Shadow.OffsetX = 0
        shp.Shadow.OffsetY = sh_y

        shp.Placement = 3  # xlFreeFloating
        try:
            shp.ControlFormat.PrintObject = False
        except Exception:
            pass

        shp.TextFrame2.TextRange.Text = caption
        shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
        shp.TextFrame2.TextRange.Font.Size = 9.0
        shp.TextFrame2.TextRange.Font.Bold = True
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(text_hex)
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
        shp.TextFrame2.VerticalAnchor = 3
        shp.OnAction = macro_full


def set_outer_border(rng, color_hex=SUBTLE_BORDER, weight=2):
    rng.Borders.LineStyle = -4142
    for edge in (7, 8, 9, 10):
        rng.Borders(edge).LineStyle = 1
        rng.Borders(edge).Weight = weight
        rng.Borders(edge).Color = rgb_to_bgr(color_hex)


def build_about_sheet(wb, excel):
    """Create or rebuild the Executive About Us sheet."""
    for ws in list(wb.Worksheets):
        if ws.Name == "About Us":
            ws.Visible = -1
            ws.Delete()

    ws = wb.Worksheets.Add(After=wb.Worksheets("Activation"))
    ws.Name = "About Us"
    ws.Tab.Color = rgb_to_bgr(STEEL_NAVY)
    ws.Activate()
    excel.ActiveWindow.DisplayGridlines = False

    # Soft #F8FAFC canvas
    ws.Cells.Interior.Color = rgb_to_bgr(WHISPER)
    ws.Cells.Locked = True

    col_widths = {
        "A": 3, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16,
        "G": 3, "H": 18, "I": 18, "J": 18, "K": 18, "L": 14,
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    # Row 1 Banner (A1:L1)
    banner = ws.Range("A1:L1")
    banner.Merge()
    banner.Value = "ABOUT BUILDX OTM TENDER EVALUATION SYSTEM"
    banner.Font.Name = "Calibri"
    banner.Font.Size = 14
    banner.Font.Bold = True
    banner.Font.Color = rgb_to_bgr(WHITE)
    banner.Interior.Color = rgb_to_bgr(STEEL_NAVY)
    banner.HorizontalAlignment = -4131  # xlLeft
    banner.VerticalAlignment = -4108
    banner.IndentLevel = 1
    banner.Borders(9).LineStyle = 1
    banner.Borders(9).Weight = -4138
    banner.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)

    ws.Rows(2).RowHeight = 12
    for r in range(3, 20):
        ws.Rows(r).RowHeight = 20
    ws.Rows(20).RowHeight = 10
    ws.Rows(21).RowHeight = 22

    # ------------------------------------------------------------------
    # Left Executive Card (B3:F19) — Company & Software Overview
    # ------------------------------------------------------------------
    left_card = ws.Range("B3:F19")
    left_card.Interior.Color = rgb_to_bgr(WHITE)
    set_outer_border(left_card, SUBTLE_BORDER, 2)

    # Space for Logo at B3:D6 (height ~ 80pt)
    if LOGO_PATH.exists():
        anchor_logo = ws.Range("B3:C6")
        pic_logo = ws.Shapes.AddPicture(
            str(LOGO_PATH.resolve()), False, True,
            anchor_logo.Left + 10, anchor_logo.Top + 8, -1, -1
        )
        pic_logo.LockAspectRatio = -1
        if pic_logo.Height > 55:
            pic_logo.Height = 55
        pic_logo.Placement = 3
        try:
            pic_logo.ControlFormat.PrintObject = False
        except Exception:
            pass

    # Software Title & Version (B7:F8)
    sw_title = ws.Range("B7:F7")
    sw_title.Merge()
    sw_title.Value = "BuildX OTM Tender Evaluation System — PRO Edition (250 Bidders)"
    sw_title.Font.Name = "Calibri"
    sw_title.Font.Size = 12
    sw_title.Font.Bold = True
    sw_title.Font.Color = rgb_to_bgr(STEEL_NAVY)
    sw_title.IndentLevel = 1
    sw_title.VerticalAlignment = -4108

    sw_ver = ws.Range("B8:F8")
    sw_ver.Merge()
    sw_ver.Value = "Version 2.5 (Licensed)"
    sw_ver.Font.Name = "Calibri"
    sw_ver.Font.Size = 10
    sw_ver.Font.Bold = True
    sw_ver.Font.Color = rgb_to_bgr(BUILDX_ORANGE)
    sw_ver.IndentLevel = 1
    sw_ver.VerticalAlignment = -4108

    # Section Divider B10:F10
    hl_hdr = ws.Range("B10:F10")
    hl_hdr.Merge()
    hl_hdr.Value = "KEY CAPABILITIES & COMPLIANCE"
    hl_hdr.Font.Name = "Calibri"
    hl_hdr.Font.Size = 9.5
    hl_hdr.Font.Bold = True
    hl_hdr.Font.Color = rgb_to_bgr(STEEL_NAVY)
    hl_hdr.Interior.Color = rgb_to_bgr(SLATE_HDR)
    hl_hdr.IndentLevel = 1
    hl_hdr.VerticalAlignment = -4108

    bullets = [
        (11, "•  100% Compliant with Bangladesh e-GP OTM / SLT Standards (9.99% Cap, 50/20/30 Weightage)."),
        (12, "•  1-Click e-GP Opening Report PDF Auto-Importer & Built-in Saved Tenders Database."),
        (13, "•  Executive Top 15 Lowest Dashboard & Print-Ready A4 Landscape Reports."),
    ]
    for r, text in bullets:
        rng = ws.Range(f"B{r}:F{r}")
        rng.Merge()
        rng.Value = text
        rng.Font.Name = "Calibri"
        rng.Font.Size = 9.5
        rng.Font.Color = rgb_to_bgr(STEEL_NAVY)
        rng.IndentLevel = 1
        rng.WrapText = True
        rng.VerticalAlignment = -4108
        ws.Rows(r).RowHeight = 26

    # Organization (B15:F18)
    org_hdr = ws.Range("B15:F15")
    org_hdr.Merge()
    org_hdr.Value = "ORGANIZATION"
    org_hdr.Font.Name = "Calibri"
    org_hdr.Font.Size = 9.5
    org_hdr.Font.Bold = True
    org_hdr.Font.Color = rgb_to_bgr(STEEL_NAVY)
    org_hdr.Interior.Color = rgb_to_bgr(SLATE_HDR)
    org_hdr.IndentLevel = 1
    org_hdr.VerticalAlignment = -4108

    org_name = ws.Range("B16:F16")
    org_name.Merge()
    org_name.Value = "BuildX Engineering Ltd."
    org_name.Font.Name = "Calibri"
    org_name.Font.Size = 11
    org_name.Font.Bold = True
    org_name.Font.Color = rgb_to_bgr(STEEL_NAVY)
    org_name.IndentLevel = 1
    org_name.VerticalAlignment = -4108

    org_desc = ws.Range("B17:F18")
    org_desc.Merge()
    org_desc.Value = "Construction, Steel Buildings, Engineering Consultancy & IT Solutions."
    org_desc.Font.Name = "Calibri"
    org_desc.Font.Size = 9.5
    org_desc.Font.Color = rgb_to_bgr(MUTED_SLATE)
    org_desc.IndentLevel = 1
    org_desc.WrapText = True
    org_desc.VerticalAlignment = -4160  # xlTop

    # ------------------------------------------------------------------
    # Right Executive Card (H3:K19) — Developer Profile
    # ------------------------------------------------------------------
    right_card = ws.Range("H3:K19")
    right_card.Interior.Color = rgb_to_bgr(WHITE)
    set_outer_border(right_card, SUBTLE_BORDER, 2)

    dev_hdr = ws.Range("H3:K3")
    dev_hdr.Merge()
    dev_hdr.Value = "DEVELOPER PROFILE"
    dev_hdr.Font.Name = "Calibri"
    dev_hdr.Font.Size = 9.5
    dev_hdr.Font.Bold = True
    dev_hdr.Font.Color = rgb_to_bgr(STEEL_NAVY)
    dev_hdr.Interior.Color = rgb_to_bgr(SLATE_HDR)
    dev_hdr.IndentLevel = 1
    dev_hdr.VerticalAlignment = -4108

    # Framed Developer Photo (100pt x 115pt) at H4:I9
    if PHOTO_PATH.exists():
        anchor_ph = ws.Range("H4:I9")
        frame = ws.Shapes.AddShape(1, anchor_ph.Left + 12, anchor_ph.Top + 6, 100.0, 115.0)
        frame.Name = "frmDevPhoto"
        frame.Fill.Visible = True
        frame.Fill.Solid()
        frame.Fill.ForeColor.RGB = rgb_to_bgr(WHISPER)
        frame.Line.Visible = True
        frame.Line.ForeColor.RGB = rgb_to_bgr(BUILDX_ORANGE)
        frame.Line.Weight = 1.5
        frame.Placement = 3

        pic_dev = ws.Shapes.AddPicture(
            str(PHOTO_PATH.resolve()), False, True,
            anchor_ph.Left + 14, anchor_ph.Top + 8, -1, -1
        )
        pic_dev.LockAspectRatio = -1
        # Scale to fit inside 96x111
        scale = min(96.0 / pic_dev.Width, 111.0 / pic_dev.Height)
        pic_dev.Width = pic_dev.Width * scale
        pic_dev.Left = frame.Left + (frame.Width - pic_dev.Width) / 2.0
        pic_dev.Top = frame.Top + (frame.Height - pic_dev.Height) / 2.0
        pic_dev.Placement = 3
        try:
            pic_dev.ControlFormat.PrintObject = False
            frame.ControlFormat.PrintObject = False
        except Exception:
            pass

    dev_name = ws.Range("H10:K10")
    dev_name.Merge()
    dev_name.Value = "Mohammad Sohel Rana"
    dev_name.Font.Name = "Calibri"
    dev_name.Font.Size = 12
    dev_name.Font.Bold = True
    dev_name.Font.Color = rgb_to_bgr(STEEL_NAVY)
    dev_name.IndentLevel = 1
    dev_name.VerticalAlignment = -4108

    dev_title = ws.Range("H11:K11")
    dev_title.Merge()
    dev_title.Value = "Lead Architect & Developer — BuildX Engineering Ltd."
    dev_title.Font.Name = "Calibri"
    dev_title.Font.Size = 9.5
    dev_title.Font.Bold = True
    dev_title.Font.Color = rgb_to_bgr(BUILDX_ORANGE)
    dev_title.IndentLevel = 1
    dev_title.VerticalAlignment = -4108

    dev_bio = ws.Range("H12:K14")
    dev_bio.Merge()
    dev_bio.Value = (
        "Building automated engineering, procurement (e-GP), and enterprise software "
        "solutions for Bangladesh's construction sector."
    )
    dev_bio.Font.Name = "Calibri"
    dev_bio.Font.Size = 9.5
    dev_bio.Font.Color = rgb_to_bgr(MUTED_SLATE)
    dev_bio.IndentLevel = 1
    dev_bio.WrapText = True
    dev_bio.VerticalAlignment = -4160

    c_hdr = ws.Range("H15:K15")
    c_hdr.Merge()
    c_hdr.Value = "DIRECT CONTACT"
    c_hdr.Font.Name = "Calibri"
    c_hdr.Font.Size = 9.5
    c_hdr.Font.Bold = True
    c_hdr.Font.Color = rgb_to_bgr(STEEL_NAVY)
    c_hdr.Interior.Color = rgb_to_bgr(SLATE_HDR)
    c_hdr.IndentLevel = 1
    c_hdr.VerticalAlignment = -4108

    wa_rng = ws.Range("H16:K16")
    wa_rng.Merge()
    ws.Hyperlinks.Add(
        Anchor=ws.Range("H16"),
        Address="https://wa.me/8801711370852",
        TextToDisplay="WhatsApp: 01711-370852",
    )
    wa_rng.Font.Name = "Calibri"
    wa_rng.Font.Size = 10
    wa_rng.Font.Bold = True
    wa_rng.Font.Underline = 2
    wa_rng.Font.Color = rgb_to_bgr(BUILDX_ORANGE)
    wa_rng.IndentLevel = 1
    wa_rng.VerticalAlignment = -4108

    em_rng = ws.Range("H17:K17")
    em_rng.Merge()
    ws.Hyperlinks.Add(
        Anchor=ws.Range("H17"),
        Address="mailto:hmsiohlbd@gmail.com",
        TextToDisplay="Email: hmsiohlbd@gmail.com",
    )
    em_rng.Font.Name = "Calibri"
    em_rng.Font.Size = 10
    em_rng.Font.Bold = True
    em_rng.Font.Underline = 2
    em_rng.Font.Color = rgb_to_bgr(STEEL_NAVY)
    em_rng.IndentLevel = 1
    em_rng.VerticalAlignment = -4108

    # ------------------------------------------------------------------
    # Bottom Footer Bar (B21:K21)
    # ------------------------------------------------------------------
    ftr = ws.Range("B21:K21")
    ftr.Merge()
    ftr.Value = "© 2026 BuildX Engineering Ltd. All Rights Reserved. | Unauthorized redistribution or reverse engineering is prohibited."
    ftr.Font.Name = "Calibri"
    ftr.Font.Size = 8.5
    ftr.Font.Color = rgb_to_bgr(MUTED_SLATE)
    ftr.Interior.Color = rgb_to_bgr(SLATE_HDR)
    ftr.HorizontalAlignment = -4108
    ftr.VerticalAlignment = -4108
    set_outer_border(ftr, SUBTLE_BORDER, 2)

    return ws


def main():
    if not PRO_XLSM.exists():
        raise FileNotFoundError(f"Missing {PRO_XLSM}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # 1. Re-import updated modBuildX_OTM.bas & modBuildX_License.bas
        for mod_name, path in (("modBuildX_OTM", BAS_OTM), ("modBuildX_License", BAS_LIC)):
            for comp in list(vb_proj.VBComponents):
                if comp.Name == mod_name:
                    vb_proj.VBComponents.Remove(comp)
            vb_proj.VBComponents.Import(str(path.resolve()))

        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_act = wb.Worksheets("Activation")

        dash_vis = ws_dash.Visible
        data_vis = ws_data.Visible
        ws_dash.Visible = -1
        ws_data.Visible = -1

        # 2. Clean Dashboard old J1:L3 nav box & left-align A1
        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")
        ws_dash.Range("J1:L3").UnMerge()
        ws_dash.Range("J1:L3").Clear()
        ws_dash.Range("A1").HorizontalAlignment = -4131  # xlLeft
        ws_dash.Range("A1").IndentLevel = 1
        add_top_nav_bar(ws_dash, "Dashboard")
        ws_dash.PageSetup.PrintArea = "$A$1:$H$40"
        ws_dash.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # 3. Clean Data Sheet old Row 6 nav box & left-align A1
        if ws_data.ProtectContents:
            ws_data.Unprotect("")
        ws_data.Rows(6).RowHeight = 22
        ws_data.Range("P6:S6").Clear()
        ws_data.Range("A1").HorizontalAlignment = -4131  # xlLeft
        ws_data.Range("A1").IndentLevel = 1
        add_top_nav_bar(ws_data, "Data Sheet")
        ws_data.PageSetup.PrintArea = "$A$1:$L$261"
        ws_data.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=True, AllowSorting=False,
        )

        # 4. Update Activation Row 1 banner (A1:E1 left-aligned) + unified top nav bar
        if ws_act.ProtectContents:
            ws_act.Unprotect("")
        act_b1 = ws_act.Range("A1:E1")
        act_b1.Merge()
        act_b1.Value = "BuildX OTM Tender Evaluation System — License & Activation"
        act_b1.Font.Name = "Calibri"
        act_b1.Font.Size = 14
        act_b1.Font.Bold = True
        act_b1.Font.Color = rgb_to_bgr(STEEL_NAVY)
        act_b1.Interior.Color = rgb_to_bgr(WHITE)
        act_b1.HorizontalAlignment = -4131
        act_b1.VerticalAlignment = -4108
        act_b1.IndentLevel = 1
        act_b1.Borders(9).LineStyle = 1
        act_b1.Borders(9).Weight = -4138
        act_b1.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)

        # Clear old B2:E2 banner so it doesn't duplicate A1:E1
        ws_act.Range("B2:E2").UnMerge()
        ws_act.Range("B2:E2").Clear()
        ws_act.Rows(2).RowHeight = 10

        add_top_nav_bar(ws_act, "Activation")
        ws_act.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # 5. Build About Us sheet + unified top nav bar + protect
        ws_about = build_about_sheet(wb, excel)
        add_top_nav_bar(ws_about, "About Us")
        ws_about.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # 6. Restore visibility, hide tabs, save
        ws_dash.Visible = dash_vis
        ws_data.Visible = data_vis
        ws_act.Visible = -1
        ws_about.Visible = -1
        ws_act.Activate()
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # 7. Verification
        expected_lefts = [520.0, 612.0, 704.0, 796.0]
        for sname in ("Dashboard", "Data Sheet", "Activation", "About Us"):
            ws_chk = wb.Worksheets(sname)
            nav_btns = sorted(
                [s for s in ws_chk.Shapes if s.Name.startswith("btnNav_")],
                key=lambda s: s.Left,
            )
            assert len(nav_btns) == 4, f"{sname} nav count != 4"
            assert [round(s.Left, 1) for s in nav_btns] == expected_lefts, f"{sname} lefts mismatch"
            assert all(round(s.Top, 1) == 7.0 and round(s.Height, 1) == 24.0 and round(s.Width, 1) == 86.0 for s in nav_btns)

        pics_about = [s for s in ws_about.Shapes if s.Type == 13]  # msoPicture
        assert len(pics_about) == 2, f"Expected 2 pictures on About Us, found {len(pics_about)}"
        assert ws_dash.PageSetup.PrintArea == "$A$1:$H$40"
        assert ws_data.PageSetup.PrintArea == "$A$1:$L$261"
        assert excel.ActiveWindow.DisplayWorkbookTabs is False
        print("[VERIFY] 4-sheet unified top nav (520,612,704,796 @ Top=7), About Us + 2 images, tabs hidden, Print Areas intact.")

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
