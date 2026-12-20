"""
Upgrades BuildX_OTM_Tender_Evaluation_PRO_250.xlsm to the Hybrid Dedicated Saved Tenders
Architecture with a 5-Button Fixed Top Navigation Bar across all 5 sheets.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_XLSM = Path("BACKUP_PRO_Before_SavedTendersSheet.xlsm")
BAS_OTM = Path("modBuildX_OTM.bas")
BAS_LIC = Path("modBuildX_License.bas")
SAVED_CLS = Path("SavedTenders_Events.cls")

STEEL_NAVY = "0F172A"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
WHISPER = "F8FAFC"
SLATE_HDR = "F1F5F9"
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
    font_size: float,
    corner_radius: float,
    sh_trans: float,
    sh_blur: float,
    sh_y: float,
    macro_full: str,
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

    shp.Placement = 3  # xlFreeFloating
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


def add_5btn_top_nav(ws, active_key: str):
    """Place 5 identical non-printing pill buttons at exact same coordinates in Row 1."""
    for shp in list(ws.Shapes):
        if shp.Name.startswith("btnNav_"):
            shp.Delete()

    ws.Rows(1).RowHeight = 38

    specs = [
        ("Dashboard", 450.0, "Dashboard", "modBuildX_OTM.NavToDashboard"),
        ("Data Sheet", 539.0, "Data Sheet", "modBuildX_OTM.NavToDataSheet"),
        ("Saved Tenders", 628.0, "Saved Tenders", "modBuildX_OTM.NavToSavedTenders"),
        ("Activation", 717.0, "License", "modBuildX_OTM.NavToActivation"),
        ("About Us", 806.0, "About Us", "modBuildX_OTM.NavToAboutUs"),
    ]
    for key, left_pt, caption, macro_full in specs:
        is_active = (key == active_key)
        if is_active:
            fill_h, txt_h, brd_h = BUILDX_ORANGE, WHITE, None
            st, sb, sy = 0.82, 4, 1.5
        else:
            fill_h, txt_h, brd_h = WHITE, STEEL_NAVY, INPUT_BORDER
            st, sb, sy = 0.90, 3, 1.0
        add_saas_button(
            ws,
            f"btnNav_{key.replace(' ', '_')}",
            left_pt,
            7.0,
            84.0,
            24.0,
            caption,
            fill_h,
            txt_h,
            brd_h,
            8.5,
            0.22,
            st,
            sb,
            sy,
            macro_full,
        )


def build_saved_tenders_sheet(wb, excel):
    """Step 2: Create dedicated full-width Saved Tenders sheet right after Data Sheet."""
    for ws in list(wb.Worksheets):
        if ws.Name == "Saved Tenders":
            ws.Visible = -1
            ws.Delete()

    ws_data = wb.Worksheets("Data Sheet")
    ws = wb.Worksheets.Add(After=ws_data)
    ws.Name = "Saved Tenders"
    ws.Tab.Color = rgb_to_bgr(BUILDX_ORANGE)
    ws.Activate()
    excel.ActiveWindow.DisplayGridlines = False
    ws.Cells.Interior.Color = rgb_to_bgr(WHISPER)
    ws.Cells.Locked = True

    col_widths = {
        "A": 14,  # Tender ID
        "B": 34,  # Work Name / Description
        "C": 18,  # Official Estimate
        "D": 9,   # NPPI
        "E": 10,  # Bidders
        "F": 28,  # 1st Lowest Firm
        "G": 18,  # 1st Lowest Amount
        "H": 18,  # Last Updated
    }
    for col, w in col_widths.items():
        ws.Columns(col).ColumnWidth = w

    # Row 1 Banner (A1:H1)
    banner = ws.Range("A1:H1")
    banner.Merge()
    banner.Value = "SAVED TENDERS DIRECTORY"
    banner.Font.Name = "Calibri"
    banner.Font.Size = 14
    banner.Font.Bold = True
    banner.Font.Color = rgb_to_bgr(WHITE)
    banner.Interior.Color = rgb_to_bgr(STEEL_NAVY)
    banner.HorizontalAlignment = -4131
    banner.VerticalAlignment = -4108
    banner.IndentLevel = 1
    banner.Borders(9).LineStyle = 1
    banner.Borders(9).Weight = -4138
    banner.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)

    ws.Rows(2).RowHeight = 8
    ws.Rows(3).RowHeight = 22
    ws.Rows(4).RowHeight = 22
    ws.Rows(5).RowHeight = 8
    ws.Rows(6).RowHeight = 22
    ws.Rows(7).RowHeight = 24

    # Rows 3-4 Action Toolbar Card (A3:H4)
    toolbar = ws.Range("A3:H4")
    toolbar.Interior.Color = rgb_to_bgr(WHISPER)
    toolbar.Borders.LineStyle = -4142
    for edge in (7, 8, 9, 10):
        toolbar.Borders(edge).LineStyle = 1
        toolbar.Borders(edge).Weight = 2
        toolbar.Borders(edge).Color = rgb_to_bgr(SUBTLE_BORDER)

    btn_specs = [
        ("btnDir_Load", "✓  Load Selected", BUILDX_ORANGE, WHITE, None, 0.82, 4, 1.5, "modBuildX_OTM.LoadSelectedFromDirectory"),
        ("btnDir_New", "+  New Tender", STEEL_NAVY, WHITE, None, 0.82, 4, 1.5, "modBuildX_OTM.NewBlankTender"),
        ("btnDir_Import", "↑  Import Opening PDF", WHITE, STEEL_NAVY, INPUT_BORDER, 0.90, 3, 1.0, "modBuildX_OTM.ImportOpeningPDF"),
        ("btnDir_Delete", "×  Delete Selected", ROSE_FILL, ROSE_TEXT, ROSE_BORDER, 0.90, 3, 1.0, "modBuildX_OTM.DeleteSelectedTender"),
    ]
    tb_pad = 10.0
    tb_gap = 10.0
    tb_w = 152.0
    tb_h = 28.0
    tb_y = toolbar.Top + (toolbar.Height - tb_h) / 2.0
    for idx, (nm, cap, fh, th, bh, st, sb, sy, mac) in enumerate(btn_specs):
        x = toolbar.Left + tb_pad + idx * (tb_w + tb_gap)
        add_saas_button(ws, nm, x, tb_y, tb_w, tb_h, cap, fh, th, bh, 9.0, 0.18, st, sb, sy, mac)

    # Row 6 Subheader (A6:H6)
    sub = ws.Range("A6:H6")
    sub.Merge()
    sub.Value = "ALL SAVED TENDERS (Double-Click any row or click 'Load Selected' to open in Data Sheet)"
    sub.Font.Name = "Calibri"
    sub.Font.Size = 9.5
    sub.Font.Bold = True
    sub.Font.Color = rgb_to_bgr(STEEL_NAVY)
    sub.Interior.Color = rgb_to_bgr(SLATE_HDR)
    sub.HorizontalAlignment = -4131
    sub.VerticalAlignment = -4108
    sub.IndentLevel = 1
    sub.Borders(7).LineStyle = 1
    sub.Borders(7).Weight = -4138
    sub.Borders(7).Color = rgb_to_bgr(BUILDX_ORANGE)

    # Row 7 Table Headers (A7:H7)
    headers = [
        "Tender ID",
        "Work Name / Description",
        "Official Estimate",
        "NPPI",
        "Bidders",
        "1st Lowest Firm",
        "1st Lowest Amount",
        "Last Updated",
    ]
    for col_idx, text in enumerate(headers, start=1):
        c = ws.Cells(7, col_idx)
        c.Value = text
        c.Font.Name = "Calibri"
        c.Font.Size = 10
        c.Font.Bold = True
        c.Font.Color = rgb_to_bgr(WHITE)
        c.Interior.Color = rgb_to_bgr(STEEL_NAVY)
        c.HorizontalAlignment = -4108
        c.VerticalAlignment = -4108
        c.Borders(9).LineStyle = 1
        c.Borders(9).Weight = -4138
        c.Borders(9).Color = rgb_to_bgr(BUILDX_ORANGE)

    # Rows 8-107 Zebra-Striped Directory Rows (A8:H107)
    for r in range(8, 108):
        ws.Rows(r).RowHeight = 21
        row_rng = ws.Range(f"A{r}:H{r}")
        row_rng.Interior.Color = rgb_to_bgr(WHITE if r % 2 == 0 else WHISPER)
        row_rng.Font.Name = "Calibri"
        row_rng.Font.Size = 9.5
        row_rng.Font.Color = rgb_to_bgr(STEEL_NAVY)
        row_rng.VerticalAlignment = -4108
        for edge in (7, 8, 9, 10, 11):
            row_rng.Borders(edge).LineStyle = 1
            row_rng.Borders(edge).Weight = 2
            row_rng.Borders(edge).Color = rgb_to_bgr(SUBTLE_BORDER)

    # Column alignments & number formats on A8:H107
    ws.Range("A8:A107").HorizontalAlignment = -4108
    ws.Range("A8:A107").Font.Bold = True
    ws.Range("B8:B107").HorizontalAlignment = -4131
    ws.Range("B8:B107").IndentLevel = 1
    ws.Range("C8:C107").HorizontalAlignment = -4152  # xlRight
    ws.Range("C8:C107").NumberFormat = "#,##0.00"
    ws.Range("D8:D107").HorizontalAlignment = -4108
    ws.Range("D8:D107").NumberFormat = "0.00"
    ws.Range("E8:E107").HorizontalAlignment = -4108
    ws.Range("F8:F107").HorizontalAlignment = -4131
    ws.Range("F8:F107").IndentLevel = 1
    ws.Range("G8:G107").HorizontalAlignment = -4152
    ws.Range("G8:G107").NumberFormat = "#,##0.00"
    ws.Range("H8:H107").HorizontalAlignment = -4108
    ws.Range("H8:H107").NumberFormat = "dd-mmm-yy hh:mm"

    return ws


def get_sheet_codemodule(vb_proj, ws):
    """Find a worksheet's VBA CodeModule reliably even for newly added sheets."""
    if ws.CodeName:
        try:
            return vb_proj.VBComponents(ws.CodeName).CodeModule
        except Exception:
            pass
    for comp in vb_proj.VBComponents:
        if comp.Type == 100:  # vbext_ct_Document
            try:
                if comp.Properties("Name").Value == ws.Name:
                    return comp.CodeModule
            except Exception:
                pass
    raise KeyError(f"Could not find CodeModule for worksheet {ws.Name}")


def main():
    if not PRO_XLSM.exists():
        raise FileNotFoundError(f"Missing {PRO_XLSM}")

    # Step 1: Mandatory Backup (preserve original untouched)
    if not BACKUP_XLSM.exists():
        shutil.copy2(PRO_XLSM, BACKUP_XLSM)
        print(f"[STEP 1] Backup created: {BACKUP_XLSM}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_XLSM}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # Re-import updated modBuildX_OTM.bas & modBuildX_License.bas
        for mod_name, path in (("modBuildX_OTM", BAS_OTM), ("modBuildX_License", BAS_LIC)):
            for comp in list(vb_proj.VBComponents):
                if comp.Name == mod_name:
                    vb_proj.VBComponents.Remove(comp)
            vb_proj.VBComponents.Import(str(path.resolve()))

        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_act = wb.Worksheets("Activation")
        ws_about = wb.Worksheets("About Us")
        ws_db = wb.Worksheets("Database")
        ws_lic = wb.Worksheets("LicenseData")

        ws_dash.Visible = -1
        ws_data.Visible = -1

        # Update Database Master header H1
        ws_db.Cells(1, 8).Value = "FirstLowestAmount"

        # Step 2: Create Saved Tenders sheet
        ws_dir = build_saved_tenders_sheet(wb, excel)

        # Save and reopen once so Excel registers the new sheet's VBComponent CodeName
        wb.Save()
        wb.Close(SaveChanges=False)
        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject
        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_dir = wb.Worksheets("Saved Tenders")
        ws_act = wb.Worksheets("Activation")
        ws_about = wb.Worksheets("About Us")
        ws_db = wb.Worksheets("Database")
        ws_lic = wb.Worksheets("LicenseData")

        # Inject SavedTenders_Events.cls into Saved Tenders CodeModule
        dir_cm = get_sheet_codemodule(vb_proj, ws_dir)
        if dir_cm.CountOfLines > 0:
            dir_cm.DeleteLines(1, dir_cm.CountOfLines)
        dir_cm.AddFromString(SAVED_CLS.read_text(encoding="utf-8"))

        # Step 3: Clean Data Sheet (remove P1:S40, old buttons, old event code) & add 2 Quick Action buttons
        if ws_data.ProtectContents:
            ws_data.Unprotect("")

        data_cm = get_sheet_codemodule(vb_proj, ws_data)
        if data_cm.CountOfLines > 0:
            data_cm.DeleteLines(1, data_cm.CountOfLines)

        for shp in list(ws_data.Shapes):
            if shp.Name.startswith("btnBuildX_") or shp.Name.startswith("btnNav_") or shp.Name.startswith("btnQuick_"):
                shp.Delete()

        ws_data.Range("P1:S40").UnMerge()
        ws_data.Range("P1:S40").Clear()
        ws_data.Columns("O").ColumnWidth = 2
        ws_data.Columns("P").ColumnWidth = 24
        for col_clr in ("Q", "R", "S"):
            ws_data.Columns(col_clr).ColumnWidth = 8.43

        # 2 Stacked Quick Action Buttons in O2:P5 (155pt x 28pt, 8pt gap)
        ws_data.Rows(2).RowHeight = 14
        ws_data.Rows(3).RowHeight = 22
        ws_data.Rows(4).RowHeight = 22
        ws_data.Rows(5).RowHeight = 22

        qa_anchor = ws_data.Range("P2:P5")
        qa_left = qa_anchor.Left + 4.0
        qa_top = qa_anchor.Top + 8.0
        add_saas_button(
            ws_data, "btnQuick_Save", qa_left, qa_top, 155.0, 28.0,
            "✓  Save / Update", BUILDX_ORANGE, WHITE, None, 9.5, 0.18, 0.82, 4, 1.5,
            "modBuildX_OTM.SaveOrUpdateTender",
        )
        add_saas_button(
            ws_data, "btnQuick_ImportPDF", qa_left, qa_top + 28.0 + 8.0, 155.0, 28.0,
            "↑  Import Opening PDF", STEEL_NAVY, WHITE, None, 9.5, 0.18, 0.82, 4, 1.5,
            "modBuildX_OTM.ImportOpeningPDF",
        )

        ws_data.PageSetup.PrintArea = "$A$1:$L$261"
        ws_data.Columns("N").Hidden = True

        # Step 4: 5-Button Fixed Top Navigation Bar on ALL 5 Sheets
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"):
            ws_t = wb.Worksheets(sname)
            if ws_t.ProtectContents:
                ws_t.Unprotect("")
            add_5btn_top_nav(ws_t, sname)

        # Re-protect all 5 sheets cleanly
        ws_dash.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)
        ws_data.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=True, AllowSorting=False)
        ws_dir.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=True, AllowSorting=False)
        ws_act.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)
        ws_about.Protect(Password="", DrawingObjects=True, Contents=True, Scenarios=True, AllowFiltering=False, AllowSorting=False)

        # Step 6: Clean Master State (Dashboard, Data Sheet, Saved Tenders veryHidden; LicenseData blank)
        ws_lic.Range("B1:B5").Value = ""
        ws_act.Visible = -1
        ws_about.Visible = -1
        ws_act.Activate()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        ws_dir.Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # Verification Assertions
        expected_lefts = [450.0, 539.0, 628.0, 717.0, 806.0]
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"):
            ws_chk = wb.Worksheets(sname)
            nav_btns = sorted(
                [s for s in ws_chk.Shapes if s.Name.startswith("btnNav_")],
                key=lambda s: s.Left,
            )
            assert len(nav_btns) == 5, f"{sname} nav count != 5"
            assert [round(s.Left, 1) for s in nav_btns] == expected_lefts, f"{sname} lefts mismatch"
            assert all(round(s.Top, 1) == 7.0 and round(s.Width, 1) == 84.0 and round(s.Height, 1) == 24.0 for s in nav_btns)

        qa_btns = [s for s in ws_data.Shapes if s.Name.startswith("btnQuick_")]
        assert len(qa_btns) == 2
        assert ws_data.PageSetup.PrintArea == "$A$1:$L$261"
        assert ws_dash.PageSetup.PrintArea == "$A$1:$H$40"
        assert ws_dir.Range("A7").Value == "Tender ID" and ws_dir.Range("H7").Value == "Last Updated"
        assert get_sheet_codemodule(vb_proj, ws_dir).CountOfLines > 0
        assert get_sheet_codemodule(vb_proj, ws_data).CountOfLines == 0
        assert excel.ActiveWindow.DisplayWorkbookTabs is False
        assert BACKUP_XLSM.exists()

        print("[VERIFY] 5-sheet fixed top nav (450,539,628,717,806 @ Top=7), Saved Tenders A:H, Data Sheet 2 quick buttons, Master state & backup verified.")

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
