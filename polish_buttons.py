"""
Executive SaaS Button Redesign for BuildX_OTM_Tender_Evaluation_PRO_250.xlsm.
Applies pixel-perfect 2x2 symmetry on Data Sheet!P2:S5 and matching SaaS styling
on Activation!B12:E13, preserving all data, formulas, licensing, and macros.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def style_saas_button(
    ws,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    caption: str,
    fill_hex: str,
    text_hex: str,
    border_hex: str | None,
    shadow_trans: float,
    shadow_blur: float,
    shadow_y: float,
    macro_full: str,
):
    """Create a uniform modern SaaS rounded-rectangle button with soft shadow."""
    shp = ws.Shapes.AddShape(5, left, top, width, height)  # msoShapeRoundedRectangle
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
    shp.Fill.ForeColor.RGB = rgb_to_bgr(fill_hex)

    if border_hex:
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr(border_hex)
        shp.Line.Weight = 1
    else:
        shp.Line.Visible = False

    shp.Shadow.Visible = -1  # msoTrue
    shp.Shadow.Type = 21     # msoShadow21
    shp.Shadow.Transparency = shadow_trans
    shp.Shadow.Blur = shadow_blur
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = shadow_y

    shp.Placement = 3  # xlFreeFloating
    try:
        shp.ControlFormat.PrintObject = False
    except Exception:
        pass

    shp.TextFrame2.TextRange.Text = caption
    shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
    shp.TextFrame2.TextRange.Font.Size = 9.5
    shp.TextFrame2.TextRange.Font.Bold = True
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(text_hex)
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2  # msoAlignCenter
    shp.TextFrame2.VerticalAnchor = 3  # msoAnchorMiddle
    shp.OnAction = macro_full
    return shp


def polish_workbook_buttons():
    if not PRO_XLSM.exists():
        raise FileNotFoundError(f"Missing {PRO_XLSM}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))

        # ------------------------------------------------------------------
        # 1. Data Sheet: Uniform 2x2 Grid inside P2:S5
        # ------------------------------------------------------------------
        ws_data = wb.Worksheets("Data Sheet")
        data_was_hidden = ws_data.Visible
        ws_data.Visible = -1
        if ws_data.ProtectContents:
            ws_data.Unprotect("")

        # Balance Rows 2-5 total height = 80pt (14 + 22 + 22 + 22) -> 8 + 28 + 8 + 28 + 8 = 80pt
        ws_data.Rows(2).RowHeight = 14
        ws_data.Rows(3).RowHeight = 22
        ws_data.Rows(4).RowHeight = 22
        ws_data.Rows(5).RowHeight = 22

        # Clean #F8FAFC card background with #E2E8F0 outer border only
        card_rng = ws_data.Range("P2:S5")
        card_rng.Interior.Color = rgb_to_bgr("F8FAFC")
        card_rng.Borders.LineStyle = -4142  # xlLineStyleNone
        for edge in (7, 8, 9, 10):
            card_rng.Borders(edge).LineStyle = 1
            card_rng.Borders(edge).Weight = 2  # xlThin
            card_rng.Borders(edge).Color = rgb_to_bgr("E2E8F0")

        # Remove old buttons
        for shp in list(ws_data.Shapes):
            if shp.Name.startswith("btnBuildX_"):
                shp.Delete()

        panel_left = card_rng.Left
        panel_top = card_rng.Top
        panel_width = card_rng.Width

        pad = 8.0
        gap = 8.0
        btn_w = (panel_width - 24.0) / 2.0
        btn_h = 28.0

        col1_x = panel_left + pad
        col2_x = panel_left + pad + btn_w + gap
        row1_y = panel_top + pad
        row2_y = panel_top + pad + btn_h + gap

        style_saas_button(
            ws_data, "btnBuildX_Save", col1_x, row1_y, btn_w, btn_h,
            "✓  Save / Update", "FF5507", "FFFFFF", None, 0.82, 4, 1.5,
            "modBuildX_OTM.SaveOrUpdateTender",
        )
        style_saas_button(
            ws_data, "btnBuildX_ImportPDF", col2_x, row1_y, btn_w, btn_h,
            "↑  Import Opening PDF", "0F172A", "FFFFFF", None, 0.82, 4, 1.5,
            "modBuildX_OTM.ImportOpeningPDF",
        )
        style_saas_button(
            ws_data, "btnBuildX_New", col1_x, row2_y, btn_w, btn_h,
            "+  New Tender", "FFFFFF", "0F172A", "CBD5E1", 0.90, 3, 1.0,
            "modBuildX_OTM.NewBlankTender",
        )
        style_saas_button(
            ws_data, "btnBuildX_Delete", col2_x, row2_y, btn_w, btn_h,
            "×  Delete Selected", "FEF2F2", "BE123C", "FECACA", 0.90, 3, 1.0,
            "modBuildX_OTM.DeleteSelectedTender",
        )

        ws_data.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=True,
            AllowSorting=False,
        )
        ws_data.Visible = data_was_hidden

        # ------------------------------------------------------------------
        # 2. Activation Sheet: Matching SaaS Polish on 3 Action Buttons
        # ------------------------------------------------------------------
        ws_act = wb.Worksheets("Activation")
        if ws_act.ProtectContents:
            ws_act.Unprotect("")

        for shp in list(ws_act.Shapes):
            if shp.Name.startswith("btnLic_"):
                shp.Delete()

        act_specs = [
            ("btnLic_Activate", ws_act.Range("B12:B13"), "✓  Activate / Renew License", "FF5507", "FFFFFF", None, 0.82, 4, 1.5, "modBuildX_License.ActivateLicense"),
            ("btnLic_Trial", ws_act.Range("C12:C13"), "Start 10-Day Free Trial", "0F172A", "FFFFFF", None, 0.82, 4, 1.5, "modBuildX_License.StartFreeTrial"),
            ("btnLic_CopyID", ws_act.Range("D12:E13"), "Copy Device ID", "FFFFFF", "0F172A", "CBD5E1", 0.90, 3, 1.0, "modBuildX_License.CopyDeviceID"),
        ]
        for name, rng, cap, f_hex, t_hex, b_hex, st, sb, sy, mac in act_specs:
            top_centered = rng.Top + (rng.Height - 28.0) / 2.0
            style_saas_button(
                ws_act, name, rng.Left + 4, top_centered, rng.Width - 8, 28.0,
                cap, f_hex, t_hex, b_hex, st, sb, sy, mac,
            )

        ws_act.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=False,
            AllowSorting=False,
        )

        wb.Save()

        # ------------------------------------------------------------------
        # 3. Verification
        # ------------------------------------------------------------------
        data_btns = [s for s in ws_data.Shapes if s.Name.startswith("btnBuildX_")]
        assert len(data_btns) == 4
        widths = {round(s.Width, 1) for s in data_btns}
        heights = {round(s.Height, 1) for s in data_btns}
        assert len(widths) == 1, f"Widths not equal: {widths}"
        assert heights == {28.0}, f"Heights not 28pt: {heights}"
        print("[VERIFY] Data Sheet 4 buttons:", [(s.Name, round(s.Width, 2), round(s.Height, 2), s.OnAction) for s in data_btns])

        act_btns = [s for s in ws_act.Shapes if s.Name.startswith("btnLic_")]
        assert len(act_btns) == 3
        assert {round(s.Height, 2) for s in act_btns} == {28.0}
        print("[VERIFY] Activation 3 buttons:", [(s.Name, round(s.Width, 2), round(s.Height, 2), s.OnAction) for s in act_btns])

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
    polish_workbook_buttons()
