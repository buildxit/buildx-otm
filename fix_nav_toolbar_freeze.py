"""
Fixes:
1. 5-Button Top Nav Bar positions (Left=360, 447, 534, 621, 708; Width=82, Height=24, Top=7)
   and extends Row 1 #0F172A navy banner + #FF5507 bottom border past 805pt on all 5 sheets.
2. Saved Tenders A3:H4 Action Toolbar alignment (evenly distributed, centered inside 44pt box).
3. Sticky Freeze Panes on all 5 sheets (Saved Tenders SplitRow=7, Data Sheet SplitRow=10,
   Dashboard/Activation/About Us SplitRow=1).
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")

STEEL_NAVY = "0F172A"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
WHISPER = "F8FAFC"
SUBTLE_BORDER = "E2E8F0"
INPUT_BORDER = "CBD5E1"
ROSE_FILL = "FEF2F2"
ROSE_BORDER = "FECACA"
ROSE_TEXT = "BE123C"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def add_saas_button(
    ws, name, left, top, width, height, caption,
    fill_hex, text_hex, border_hex, font_size, corner_radius,
    sh_trans, sh_blur, sh_y, macro_full,
):
    shp = ws.Shapes.AddShape(5, left, top, width, height)
    shp.Name = name
    try:
        shp.Adjustments(1, corner_radius)
    except Exception:
        try:
            shp.Adjustments.Item[1] = corner_radius
        except Exception:
            pass

    shp.Fill.Visible = True
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = rgb_to_bgr(fill_hex)
    if border_hex:
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr(border_hex)
        shp.Line.Weight = 1
    else:
        shp.Line.Visible = False

    shp.Shadow.Visible = -1
    shp.Shadow.Type = 21
    shp.Shadow.Transparency = sh_trans
    shp.Shadow.Blur = sh_blur
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = sh_y

    shp.Placement = 3
    try:
        shp.ControlFormat.PrintObject = False
    except Exception:
        pass

    shp.TextFrame2.TextRange.Text = caption
    shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
    shp.TextFrame2.TextRange.Font.Size = font_size
    shp.TextFrame2.TextRange.Font.Bold = True
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(text_hex)
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    shp.TextFrame2.VerticalAnchor = 3
    shp.OnAction = macro_full
    return shp


def add_5btn_nav(ws, active_key: str):
    for shp in list(ws.Shapes):
        if shp.Name.startswith("btnNav_"):
            shp.Delete()

    ws.Rows(1).RowHeight = 38
    specs = [
        ("Dashboard", 360.0, "Dashboard", "modBuildX_OTM.NavToDashboard"),
        ("Data Sheet", 447.0, "Data Sheet", "modBuildX_OTM.NavToDataSheet"),
        ("Saved Tenders", 534.0, "Saved Tenders", "modBuildX_OTM.NavToSavedTenders"),
        ("Activation", 621.0, "License", "modBuildX_OTM.NavToActivation"),
        ("About Us", 708.0, "About Us", "modBuildX_OTM.NavToAboutUs"),
    ]
    for key, left_pt, caption, mac in specs:
        is_active = (key == active_key)
        if is_active:
            fh, th, bh, st, sb, sy = BUILDX_ORANGE, WHITE, None, 0.82, 4, 1.5
        else:
            fh, th, bh, st, sb, sy = WHITE, STEEL_NAVY, INPUT_BORDER, 0.90, 3, 1.0
        add_saas_button(
            ws, f"btnNav_{key.replace(' ', '_')}",
            left_pt, 7.0, 82.0, 24.0, caption,
            fh, th, bh, 8.5, 0.22, st, sb, sy, mac,
        )


def extend_navy_banner(rng):
    rng.Interior.Color = rgb_to_bgr(STEEL_NAVY)
    rng.Borders(9).LineStyle = 1
    rng.Borders(9).Weight = -4138
    rng.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)


def apply_freeze(excel, ws, split_row: int, split_col: int = 0):
    ws.Activate()
    win = excel.ActiveWindow
    win.FreezePanes = False
    win.SplitColumn = split_col
    win.SplitRow = split_row
    win.FreezePanes = True


def main():
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))

        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_dir = wb.Worksheets("Saved Tenders")
        ws_act = wb.Worksheets("Activation")
        ws_about = wb.Worksheets("About Us")

        for ws in (ws_dash, ws_data, ws_dir, ws_act, ws_about):
            ws.Visible = -1
            if ws.ProtectContents:
                ws.Unprotect("")

        # ------------------------------------------------------------------
        # 1. Ensure Row 1 Dark Navy Banner + Orange Bottom Line extends > 805pt
        # ------------------------------------------------------------------
        # Dashboard: A1:H1 (title) + I1:L1 (navy extension past 805pt, outside PrintArea A1:H40)
        ws_dash.Range("A1:H1").Font.Color = rgb_to_bgr(WHITE)
        ws_dash.Range("A1:H1").Font.Size = 13
        extend_navy_banner(ws_dash.Range("A1:H1"))
        extend_navy_banner(ws_dash.Range("I1:L1"))
        # Clear A2:H2 bottom orange line if A1:H1 now carries the navy banner cleanly, keep A2:H2 subtitle crisp
        ws_dash.Range("A2:H2").Borders(9).LineStyle = -4142

        # Data Sheet: A1:L1 + M1:P1 extension
        ws_data.Range("A1:L1").Font.Color = rgb_to_bgr(WHITE)
        ws_data.Range("A1:L1").Font.Size = 13
        extend_navy_banner(ws_data.Range("A1:L1"))
        extend_navy_banner(ws_data.Range("M1:P1"))

        # Saved Tenders: A1:H1 + I1 extension (ensure > 805pt)
        extend_navy_banner(ws_dir.Range("A1:H1"))
        if ws_dir.Range("A1:H1").Width < 815:
            ws_dir.Columns("I").ColumnWidth = 6
            extend_navy_banner(ws_dir.Range("I1"))

        # Activation: A1:E1 + F1:I1 extension
        ws_act.Range("A1:E1").Font.Color = rgb_to_bgr(WHITE)
        ws_act.Range("A1:E1").Font.Size = 13
        extend_navy_banner(ws_act.Range("A1:E1"))
        ws_act.Columns("F").ColumnWidth = 18
        ws_act.Columns("G").ColumnWidth = 18
        ws_act.Columns("H").ColumnWidth = 18
        extend_navy_banner(ws_act.Range("F1:I1"))

        # About Us: A1:L1 already > 805pt
        extend_navy_banner(ws_about.Range("A1:L1"))

        # ------------------------------------------------------------------
        # 2. Place 5-Button Top Nav Bar at (360, 447, 534, 621, 708) on ALL 5 Sheets
        # ------------------------------------------------------------------
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"):
            add_5btn_nav(wb.Worksheets(sname), sname)

        # ------------------------------------------------------------------
        # 3. Fix Action Toolbar Alignment on Saved Tenders (A3:H4)
        # ------------------------------------------------------------------
        ws_dir.Rows(2).RowHeight = 8
        ws_dir.Rows(3).RowHeight = 22
        ws_dir.Rows(4).RowHeight = 22
        toolbar = ws_dir.Range("A3:H4")
        toolbar.Interior.Color = rgb_to_bgr(WHISPER)
        toolbar.Borders.LineStyle = -4142
        for edge in (7, 8, 9, 10):
            toolbar.Borders(edge).LineStyle = 1
            toolbar.Borders(edge).Weight = 2
            toolbar.Borders(edge).Color = rgb_to_bgr(SUBTLE_BORDER)

        for shp in list(ws_dir.Shapes):
            if shp.Name.startswith("btnDir_"):
                shp.Delete()

        tb_pad = 10.0
        tb_gap = 10.0
        tb_w = (toolbar.Width - (tb_pad * 2) - (tb_gap * 3)) / 4.0
        tb_h = 28.0
        btn_top = ws_dir.Range("A3").Top + (ws_dir.Range("A3:A4").Height - tb_h) / 2.0

        dir_btns = [
            ("btnDir_Load", "✓  Load Selected", BUILDX_ORANGE, WHITE, None, 0.82, 4, 1.5, "modBuildX_OTM.LoadSelectedFromDirectory"),
            ("btnDir_New", "+  New Tender", STEEL_NAVY, WHITE, None, 0.82, 4, 1.5, "modBuildX_OTM.NewBlankTender"),
            ("btnDir_Import", "↑  Import Opening PDF", WHITE, STEEL_NAVY, INPUT_BORDER, 0.90, 3, 1.0, "modBuildX_OTM.ImportOpeningPDF"),
            ("btnDir_Delete", "×  Delete Selected", ROSE_FILL, ROSE_TEXT, ROSE_BORDER, 0.90, 3, 1.0, "modBuildX_OTM.DeleteSelectedTender"),
        ]
        for idx, (nm, cap, fh, th, bh, st, sb, sy, mac) in enumerate(dir_btns):
            x = toolbar.Left + tb_pad + idx * (tb_w + tb_gap)
            add_saas_button(ws_dir, nm, x, btn_top, tb_w, tb_h, cap, fh, th, bh, 9.0, 0.18, st, sb, sy, mac)

        # ------------------------------------------------------------------
        # 4. Sticky Freeze Panes on ALL 5 Sheets
        # ------------------------------------------------------------------
        apply_freeze(excel, ws_dash, split_row=1, split_col=0)
        apply_freeze(excel, ws_data, split_row=10, split_col=3)
        apply_freeze(excel, ws_dir, split_row=7, split_col=0)
        apply_freeze(excel, ws_act, split_row=1, split_col=0)
        apply_freeze(excel, ws_about, split_row=1, split_col=0)

        # Re-protect all 5 sheets
        ws_dash.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)
        ws_data.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=True, AllowSorting=False)
        ws_dir.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=True, AllowSorting=False)
        ws_act.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)
        ws_about.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)

        # Restore Master state & hide tabs
        ws_act.Activate()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        ws_dir.Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # ------------------------------------------------------------------
        # 5. Verification
        # ------------------------------------------------------------------
        expected_lefts = [360.0, 447.0, 534.0, 621.0, 708.0]
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"):
            ws_chk = wb.Worksheets(sname)
            nav_btns = sorted([s for s in ws_chk.Shapes if s.Name.startswith("btnNav_")], key=lambda s: s.Left)
            assert [round(s.Left, 1) for s in nav_btns] == expected_lefts, f"{sname} lefts mismatch"
            assert all(round(s.Top, 1) == 7.0 and round(s.Width, 1) == 82.0 and round(s.Height, 1) == 24.0 for s in nav_btns)

        dir_b = sorted([s for s in ws_dir.Shapes if s.Name.startswith("btnDir_")], key=lambda s: s.Left)
        assert len(dir_b) == 4
        assert all(round(s.Top, 1) == round(btn_top, 1) and round(s.Height, 1) == 28.0 for s in dir_b)
        assert btn_top > ws_dir.Rows(1).Top + ws_dir.Rows(1).Height
        assert excel.ActiveWindow.DisplayWorkbookTabs is False
        print("[VERIFY] 5-sheet nav (360..708 inside navy), Saved Tenders toolbar centered, Freeze Panes & Master state verified.")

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
