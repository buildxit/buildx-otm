"""
Applies the Swiss Light Minimalist + Soft 3D Elevation theme across ALL 5 sheets
of BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, replacing all heavy dark/black fills
while keeping formulas, data, licensing, Freeze Panes, button coordinates,
Print Areas, footers, and macros 100% intact.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")

ALABASTER = "F8FAFC"
COOL_MIST = "E2E8F0"
SUBHEADER_SLATE = "F1F5F9"
DEEP_SLATE = "0F172A"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
SLATE_BORDER = "CBD5E1"
HEADER_BOTTOM = "94A3B8"
ROSE_FILL = "FEF2F2"
ROSE_BORDER = "FECACA"
ROSE_TEXT = "BE123C"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def restyle_button(shp, style_kind: str):
    """Apply Soft 3D Floating Elevation to an existing button shape."""
    shp.Fill.Visible = True
    shp.Fill.Solid()

    if style_kind == "primary":
        shp.Fill.ForeColor.RGB = rgb_to_bgr(BUILDX_ORANGE)
        shp.Line.Visible = False
        text_hex = WHITE
        sh_trans, sh_blur, sh_y = 0.78, 5.0, 2.0
    elif style_kind == "danger":
        shp.Fill.ForeColor.RGB = rgb_to_bgr(ROSE_FILL)
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr(ROSE_BORDER)
        shp.Line.Weight = 1
        text_hex = ROSE_TEXT
        sh_trans, sh_blur, sh_y = 0.90, 3.0, 1.0
    else:  # secondary / inactive white
        shp.Fill.ForeColor.RGB = rgb_to_bgr(WHITE)
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr(SLATE_BORDER)
        shp.Line.Weight = 1
        text_hex = DEEP_SLATE
        sh_trans, sh_blur, sh_y = 0.88, 4.0, 1.5

    shp.Shadow.Visible = -1
    shp.Shadow.Type = 21
    shp.Shadow.Transparency = sh_trans
    shp.Shadow.Blur = sh_blur
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = sh_y
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(text_hex)


def style_light_table_header(rng):
    rng.Interior.Color = rgb_to_bgr(COOL_MIST)
    rng.Font.Color = rgb_to_bgr(DEEP_SLATE)
    rng.Font.Bold = True
    rng.Borders(9).LineStyle = 1  # xlEdgeBottom
    rng.Borders(9).Weight = 2     # xlThin (1pt)
    rng.Borders(9).Color = rgb_to_bgr(HEADER_BOTTOM)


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

        sheet_configs = [
            (ws_dash, "Dashboard", "A1:L1", False),
            (ws_data, "Data Sheet", "A1:P1", True),
            (ws_dir, "Saved Tenders", "A1:I1", True),
            (ws_act, "Activation", "A1:I1", False),
            (ws_about, "About Us", "A1:L1", False),
        ]

        # 1. Light Row 1 Top Banner + Soft 3D Top Nav Pills on ALL 5 Sheets
        for ws, active_key, rng_addr, _ in sheet_configs:
            ws.Visible = -1
            if ws.ProtectContents:
                ws.Unprotect("")

            banner = ws.Range(rng_addr)
            banner.Interior.Color = rgb_to_bgr(ALABASTER)
            banner.Borders(9).LineStyle = 1
            banner.Borders(9).Weight = -4138  # xlMedium (~1.5pt)
            banner.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)

            a1 = ws.Range("A1")
            a1.Font.Name = "Segoe UI"
            a1.Font.Size = 12
            a1.Font.Bold = True
            a1.Font.Color = rgb_to_bgr(DEEP_SLATE)

            # Restyle 5 top nav pill buttons
            active_btn_name = f"btnNav_{active_key.replace(' ', '_')}"
            for shp in ws.Shapes:
                if shp.Name.startswith("btnNav_"):
                    restyle_button(shp, "primary" if shp.Name == active_btn_name else "secondary")

        # 2. Light Architectural Table Headers (#E2E8F0 fill, #0F172A bold, #94A3B8 bottom)
        style_light_table_header(ws_dir.Range("A7:H7"))
        style_light_table_header(ws_data.Range("A10:L10"))
        style_light_table_header(ws_dash.Range("A8:H8"))
        style_light_table_header(ws_dash.Range("A18:H18"))
        style_light_table_header(ws_dash.Range("A19:H19"))

        # 3. Soft 3D Floating Action Buttons (Remove heavy black/navy solid buttons)
        button_map = {
            "btnQuick_Save": "primary",
            "btnQuick_ImportPDF": "secondary",
            "btnDir_Load": "primary",
            "btnDir_New": "secondary",
            "btnDir_Import": "secondary",
            "btnDir_Delete": "danger",
            "btnLic_Activate": "primary",
            "btnLic_Trial": "secondary",
            "btnLic_CopyID": "secondary",
        }
        for ws in (ws_data, ws_dir, ws_act):
            for shp in ws.Shapes:
                if shp.Name in button_map:
                    restyle_button(shp, button_map[shp.Name])

        # Re-protect all 5 sheets
        for ws, _, _, allow_filter in sheet_configs:
            ws.Protect(
                Password="",
                DrawingObjects=True,
                Contents=True,
                Scenarios=True,
                AllowFiltering=allow_filter,
                AllowSorting=False,
            )

        # Restore clean Master state & hide tabs
        ws_act.Activate()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        ws_dir.Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # Verification
        alabaster_bgr = rgb_to_bgr(ALABASTER)
        mist_bgr = rgb_to_bgr(COOL_MIST)
        for ws, _, _, _ in sheet_configs:
            assert int(ws.Range("A1").Interior.Color) == alabaster_bgr
            assert int(ws.Range("A1").Font.Color) == rgb_to_bgr(DEEP_SLATE)
            for shp in ws.Shapes:
                if shp.Name.startswith(("btnNav_", "btnDir_", "btnQuick_", "btnLic_")):
                    assert int(shp.Fill.ForeColor.RGB) != rgb_to_bgr(DEEP_SLATE), f"Dark button remains: {ws.Name}!{shp.Name}"

        assert int(ws_dir.Range("A7").Interior.Color) == mist_bgr
        assert int(ws_data.Range("A10").Interior.Color) == mist_bgr
        assert int(ws_dash.Range("A19").Interior.Color) == mist_bgr
        print("[VERIFY] Swiss Light Minimalist + Soft 3D Elevation theme applied & verified across all 5 sheets.")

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
