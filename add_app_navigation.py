"""
Adds tab-free Desktop App Navigation Menu across Dashboard, Data Sheet, and Activation
in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, hides bottom Excel sheet tabs, and
updates modBuildX_OTM.bas + ThisWorkbook_Events.cls via Excel COM.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_FILE = Path("modBuildX_OTM.bas")
TWB_CLS = Path("ThisWorkbook_Events.cls")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def add_nav_button(ws, name, left, top, width, height, caption, is_active, macro_full):
    """Create a sleek non-printing SaaS navigation button (26pt height)."""
    shp = ws.Shapes.AddShape(5, left, top, width, height)
    shp.Name = name
    try:
        shp.Adjustments(1, 0.18)
    except Exception:
        try:
            shp.Adjustments.Item[1] = 0.18
        except Exception:
            pass

    shp.Fill.Visible = True
    shp.Fill.Solid()
    if is_active:
        shp.Fill.ForeColor.RGB = rgb_to_bgr("FF5507")
        shp.Line.Visible = False
        text_hex = "FFFFFF"
        sh_trans, sh_blur, sh_y = 0.82, 4, 1.5
    else:
        shp.Fill.ForeColor.RGB = rgb_to_bgr("FFFFFF")
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr("CBD5E1")
        shp.Line.Weight = 1
        text_hex = "0F172A"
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
    return shp


def build_app_navigation():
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

        # 1. Update modBuildX_OTM.bas & ThisWorkbook_Events.cls
        for comp in list(vb_proj.VBComponents):
            if comp.Name == "modBuildX_OTM":
                vb_proj.VBComponents.Remove(comp)
        vb_proj.VBComponents.Import(str(BAS_FILE.resolve()))

        twb_mod = vb_proj.VBComponents("ThisWorkbook").CodeModule
        if twb_mod.CountOfLines > 0:
            twb_mod.DeleteLines(1, twb_mod.CountOfLines)
        twb_mod.AddFromString(TWB_CLS.read_text(encoding="utf-8"))

        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_act = wb.Worksheets("Activation")

        dash_vis = ws_dash.Visible
        data_vis = ws_data.Visible

        # Temporarily show to edit cleanly
        ws_dash.Visible = -1
        ws_data.Visible = -1

        # ------------------------------------------------------------------
        # 2. Dashboard Navigation Menu (J1:L3, outside Print Area A1:H40)
        # ------------------------------------------------------------------
        if ws_dash.ProtectContents:
            ws_dash.Unprotect("")

        ws_dash.Columns("I").ColumnWidth = 3
        ws_dash.Columns("J").ColumnWidth = 15
        ws_dash.Columns("K").ColumnWidth = 15
        ws_dash.Columns("L").ColumnWidth = 15

        for shp in list(ws_dash.Shapes):
            if shp.Name.startswith("btnNav_"):
                shp.Delete()

        hdr_dash = ws_dash.Range("J1:L1")
        hdr_dash.Merge()
        hdr_dash.Value = "APP NAVIGATION"
        hdr_dash.Font.Name = "Segoe UI"
        hdr_dash.Font.Size = 9.5
        hdr_dash.Font.Bold = True
        hdr_dash.Font.Color = rgb_to_bgr("FFFFFF")
        hdr_dash.Interior.Color = rgb_to_bgr("0F172A")
        hdr_dash.HorizontalAlignment = -4108
        hdr_dash.VerticalAlignment = -4108
        hdr_dash.Borders(9).LineStyle = 1
        hdr_dash.Borders(9).Weight = -4138
        hdr_dash.Borders(9).Color = rgb_to_bgr("FF5507")

        nav_box_dash = ws_dash.Range("J2:L3")
        nav_box_dash.Interior.Color = rgb_to_bgr("F8FAFC")
        nav_box_dash.Borders.LineStyle = -4142
        for edge in (7, 8, 9, 10):
            nav_box_dash.Borders(edge).LineStyle = 1
            nav_box_dash.Borders(edge).Weight = 2
            nav_box_dash.Borders(edge).Color = rgb_to_bgr("E2E8F0")

        # Note: Row 2 (20pt) + Row 3 (10pt) = 30pt -> enough for 26pt button centered (2pt top/bot)
        # Expand Row 3 slightly to 14pt -> 34pt total so 4pt top/bottom padding
        ws_dash.Rows(3).RowHeight = 14
        gap = 6.0
        btn_w = (nav_box_dash.Width - (gap * 4)) / 3.0
        btn_h = 26.0
        top_y = nav_box_dash.Top + (nav_box_dash.Height - btn_h) / 2.0

        dash_tabs = [
            ("btnNav_Dash_Dash", "Dashboard", True, "modBuildX_OTM.NavToDashboard"),
            ("btnNav_Dash_Data", "Data Sheet", False, "modBuildX_OTM.NavToDataSheet"),
            ("btnNav_Dash_Lic", "License", False, "modBuildX_OTM.NavToActivation"),
        ]
        for idx, (nm, cap, active, mac) in enumerate(dash_tabs):
            x = nav_box_dash.Left + gap + idx * (btn_w + gap)
            add_nav_button(ws_dash, nm, x, top_y, btn_w, btn_h, cap, active, mac)

        ws_dash.PageSetup.PrintArea = "$A$1:$H$40"
        ws_dash.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # ------------------------------------------------------------------
        # 3. Data Sheet Navigation Menu (P6:S6, outside Print Area A1:L261)
        # ------------------------------------------------------------------
        if ws_data.ProtectContents:
            ws_data.Unprotect("")

        for shp in list(ws_data.Shapes):
            if shp.Name.startswith("btnNav_"):
                shp.Delete()

        ws_data.Rows(6).RowHeight = 34
        nav_box_data = ws_data.Range("P6:S6")
        nav_box_data.Interior.Color = rgb_to_bgr("F8FAFC")
        nav_box_data.Borders.LineStyle = -4142
        for edge in (7, 8, 9, 10):
            nav_box_data.Borders(edge).LineStyle = 1
            nav_box_data.Borders(edge).Weight = 2
            nav_box_data.Borders(edge).Color = rgb_to_bgr("E2E8F0")

        btn_w_d = (nav_box_data.Width - (gap * 4)) / 3.0
        top_y_d = nav_box_data.Top + (nav_box_data.Height - btn_h) / 2.0
        data_tabs = [
            ("btnNav_Data_Dash", "Dashboard", False, "modBuildX_OTM.NavToDashboard"),
            ("btnNav_Data_Data", "Data Sheet", True, "modBuildX_OTM.NavToDataSheet"),
            ("btnNav_Data_Lic", "License", False, "modBuildX_OTM.NavToActivation"),
        ]
        for idx, (nm, cap, active, mac) in enumerate(data_tabs):
            x = nav_box_data.Left + gap + idx * (btn_w_d + gap)
            add_nav_button(ws_data, nm, x, top_y_d, btn_w_d, btn_h, cap, active, mac)

        ws_data.PageSetup.PrintArea = "$A$1:$L$261"
        ws_data.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=True, AllowSorting=False,
        )

        # ------------------------------------------------------------------
        # 4. Activation Sheet Navigation Buttons (B17:E18)
        # ------------------------------------------------------------------
        if ws_act.ProtectContents:
            ws_act.Unprotect("")

        for shp in list(ws_act.Shapes):
            if shp.Name.startswith("btnNav_"):
                shp.Delete()

        ws_act.Rows(16).RowHeight = 10
        ws_act.Rows(17).RowHeight = 18
        ws_act.Rows(18).RowHeight = 18

        r_open_data = ws_act.Range("B17:B18")
        r_open_dash = ws_act.Range("C17:C18")
        add_nav_button(
            ws_act, "btnNav_Act_Data",
            r_open_data.Left + 4, r_open_data.Top + (r_open_data.Height - btn_h) / 2.0,
            r_open_data.Width - 8, btn_h, "Open Data Sheet", False, "modBuildX_OTM.NavToDataSheet",
        )
        add_nav_button(
            ws_act, "btnNav_Act_Dash",
            r_open_dash.Left + 4, r_open_dash.Top + (r_open_dash.Height - btn_h) / 2.0,
            r_open_dash.Width - 8, btn_h, "Open Dashboard", False, "modBuildX_OTM.NavToDashboard",
        )

        ws_act.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # 5. Restore visibility & hide bottom workbook tabs
        ws_dash.Visible = dash_vis
        ws_data.Visible = data_vis
        ws_act.Activate()
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # 6. Verification
        assert excel.ActiveWindow.DisplayWorkbookTabs is False
        assert ws_dash.PageSetup.PrintArea == "$A$1:$H$40"
        assert ws_data.PageSetup.PrintArea == "$A$1:$L$261"
        assert len([s for s in ws_dash.Shapes if s.Name.startswith("btnNav_")]) == 3
        assert len([s for s in ws_data.Shapes if s.Name.startswith("btnNav_")]) == 3
        assert len([s for s in ws_act.Shapes if s.Name.startswith("btnNav_")]) == 2
        print("[VERIFY] Sheet tabs hidden | Nav menus added: Dashboard(3), Data Sheet(3), Activation(2) | Print Areas intact.")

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
    build_app_navigation()
