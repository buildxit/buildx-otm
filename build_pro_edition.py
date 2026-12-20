"""
BuildX OTM Tender Evaluation PRO (250 Bidders) Builder
1. Backs up BD_OTM_Tender_Evaluation_250_Bidders.xlsx -> BACKUP_BD_OTM_Tender_Evaluation_250_Bidders.xlsx
2. Adds hidden Database sheet + Data Sheet Right-Side Saved Tenders Panel (P1:S40) to STAGED_BuildX_OTM_PRO_250.xlsx
   (keeping Dashboard 100% clean executive report A1:H40)
3. Uses Excel COM (win32com.client) to inject modBuildX_OTM.bas, DataSheet_Events.cls onto Data Sheet,
   and 4 Shape buttons in Data Sheet!P2:S5, saving as BuildX_OTM_Tender_Evaluation_PRO_250.xlsm.
"""

import shutil
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.protection import SheetProtection


SOURCE_XLSX = Path("BD_OTM_Tender_Evaluation_250_Bidders.xlsx")
BACKUP_XLSX = Path("BACKUP_BD_OTM_Tender_Evaluation_250_Bidders.xlsx")
STAGED_XLSX = Path("STAGED_BuildX_OTM_PRO_250.xlsx")
OUTPUT_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_FILE = Path("modBuildX_OTM.bas")
CLS_FILE = Path("DataSheet_Events.cls")

FONT_FAMILY = "Calibri"
STEEL_NAVY = "0F172A"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
WHISPER_SLATE = "F8FAFC"
SOFT_SLATE_HEADER = "F1F5F9"
SUBTLE_BORDER_HEX = "E2E8F0"
INPUT_BORDER_HEX = "CBD5E1"

SIDE_SUBTLE = Side(style="thin", color=SUBTLE_BORDER_HEX)
SIDE_INPUT = Side(style="thin", color=INPUT_BORDER_HEX)
SIDE_ORANGE_MED = Side(style="medium", color=BUILDX_ORANGE)

BORDER_SUBTLE = Border(left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=SIDE_SUBTLE, bottom=SIDE_SUBTLE)
BORDER_SUBHEADER = Border(left=SIDE_ORANGE_MED, right=SIDE_SUBTLE, top=SIDE_SUBTLE, bottom=SIDE_INPUT)
BORDER_TABLE_HDR = Border(left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=SIDE_INPUT, bottom=SIDE_INPUT)

FILL_NAVY = PatternFill("solid", fgColor=STEEL_NAVY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)
FILL_WHISPER = PatternFill("solid", fgColor=WHISPER_SLATE)
FILL_SLATE_HEADER = PatternFill("solid", fgColor=SOFT_SLATE_HEADER)
PROT_LOCKED = Protection(locked=True)


def style_range(ws, cell_range, font=None, fill=None, border=None, alignment=None):
    for row in ws[cell_range]:
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if border:
                cell.border = border
            if alignment:
                cell.alignment = alignment
            cell.protection = PROT_LOCKED


def rgb_to_excel_bgr(hex_rgb: str) -> int:
    """Convert RRGGBB hex string to Excel BGR integer color."""
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def stage_workbook():
    """Step 1 & 2: Backup original, add Database sheet and Data Sheet P1:S40 panel."""
    if not SOURCE_XLSX.exists():
        raise FileNotFoundError(f"Source workbook not found: {SOURCE_XLSX}")

    if not BACKUP_XLSX.exists():
        shutil.copy2(SOURCE_XLSX, BACKUP_XLSX)
        print(f"[STEP 1] Backup created: {BACKUP_XLSX}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_XLSX}")

    wb = openpyxl.load_workbook(SOURCE_XLSX)

    if "Database" in wb.sheetnames:
        del wb["Database"]

    # 1. Hidden Database Sheet
    ws_db = wb.create_sheet("Database")
    ws_db.sheet_state = "veryHidden"

    master_headers = [
        "TenderID",
        "WorkName",
        "OfficialEstimate",
        "NPPI",
        "BidderCount",
        "FirstLowestName",
        "LastUpdated",
    ]
    for col_idx, text in enumerate(master_headers, start=1):
        c = ws_db.cell(1, col_idx, text)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY)
        c.fill = FILL_SLATE_HEADER
        c.border = BORDER_TABLE_HDR

    detail_headers = ["TenderID", "RowIndex", "BidderName", "QuotedAmount", "TechStatus"]
    for offset, text in enumerate(detail_headers):
        c = ws_db.cell(1, 9 + offset, text)
        c.font = Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY)
        c.fill = FILL_SLATE_HEADER
        c.border = BORDER_TABLE_HDR

    # 2. Keep Dashboard 100% clean (Print Area A1:H40)
    ws_dash = wb["Dashboard"]
    ws_dash.print_area = "A1:H40"

    # 3. Right-Side Saved Tenders Panel on Data Sheet (Cols P:S, outside Print Area A1:L261)
    ws_data = wb["Data Sheet"]
    ws_data.column_dimensions["N"].hidden = True
    ws_data.column_dimensions["O"].width = 3   # Blank spacer
    ws_data.column_dimensions["P"].width = 14  # Tender ID
    ws_data.column_dimensions["Q"].width = 9   # Bidders
    ws_data.column_dimensions["R"].width = 26  # 1st Lowest
    ws_data.column_dimensions["S"].width = 18  # Updated (wide enough for dd-mmm-yy hh:mm)

    # P1:S1 Header
    ws_data.merge_cells("P1:S1")
    ws_data["P1"] = "SAVED TENDERS MANAGER"
    style_range(
        ws_data,
        "P1:S1",
        font=Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE),
        fill=FILL_NAVY,
        border=Border(bottom=SIDE_ORANGE_MED),
        alignment=Alignment(horizontal="center", vertical="center"),
    )

    # P2:S5 Reserved Button Area
    style_range(
        ws_data,
        "P2:S5",
        fill=FILL_WHISPER,
        border=BORDER_SUBTLE,
    )

    # P7:S7 Subheader
    ws_data.merge_cells("P7:S7")
    ws_data["P7"] = "SAVED TENDER LIST (Double-Click ID to Load)"
    style_range(
        ws_data,
        "P7:S7",
        font=Font(name=FONT_FAMILY, size=9.5, bold=True, color=STEEL_NAVY),
        fill=FILL_SLATE_HEADER,
        border=BORDER_SUBHEADER,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
    )

    # P8:S8 Table Headers
    panel_headers = ["Tender ID", "Bidders", "1st Lowest", "Updated"]
    for idx, title in enumerate(panel_headers):
        col_letter = chr(ord("P") + idx)
        cell = ws_data[f"{col_letter}8"]
        cell.value = title
        cell.font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=STEEL_NAVY)
        cell.fill = FILL_SLATE_HEADER
        cell.border = BORDER_TABLE_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.protection = PROT_LOCKED

    # P9:S40 Clean White Bordered List Rows
    for r in range(9, 41):
        style_range(
            ws_data,
            f"P{r}:S{r}",
            font=Font(name=FONT_FAMILY, size=9.5, color=STEEL_NAVY),
            fill=FILL_WHITE,
            border=BORDER_SUBTLE,
        )
        ws_data[f"P{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_data[f"P{r}"].font = Font(name=FONT_FAMILY, size=9.5, bold=True, color=STEEL_NAVY)
        ws_data[f"Q{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_data[f"R{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_data[f"S{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_data[f"S{r}"].number_format = "dd-mmm-yy hh:mm"

    # Enforce Data Sheet Print Area strictly A1:L261
    ws_data.print_area = "A1:L261"

    # Normalize sheet protection on staged PRO workbook to blank password
    for ws_p in (ws_dash, ws_data):
        old_p = ws_p.protection
        ws_p.protection = SheetProtection(
            sheet=True,
            selectLockedCells=old_p.selectLockedCells,
            selectUnlockedCells=old_p.selectUnlockedCells,
            autoFilter=old_p.autoFilter,
            sort=old_p.sort,
            insertRows=old_p.insertRows,
            deleteRows=old_p.deleteRows,
            insertColumns=old_p.insertColumns,
            deleteColumns=old_p.deleteColumns,
        )

    wb.save(STAGED_XLSX)
    print(f"[STEP 2] Staged workbook saved: {STAGED_XLSX}")


def compile_xlsm_via_com():
    """Step 3 & 4: Inject VBA modules and 4 Shape buttons on Data Sheet via Excel COM."""
    import win32com.client  # noqa: WPS433

    excel = None
    wb_com = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb_com = excel.Workbooks.Open(str(STAGED_XLSX.resolve()))
        vb_proj = wb_com.VBProject

        # 1. Import standard module modBuildX_OTM.bas
        vb_proj.VBComponents.Import(str(BAS_FILE.resolve()))

        # 2. Inject Worksheet_BeforeDoubleClick into Data Sheet CodeModule
        ws_data_com = wb_com.Worksheets("Data Sheet")
        data_codename = ws_data_com.CodeName
        data_mod = vb_proj.VBComponents(data_codename).CodeModule
        if data_mod.CountOfLines > 0:
            data_mod.DeleteLines(1, data_mod.CountOfLines)
        data_mod.AddFromString(CLS_FILE.read_text(encoding="utf-8"))

        # 3. Unprotect Data Sheet temporarily to add 4 rounded-rectangle Shape buttons in P2:S5
        if ws_data_com.ProtectContents:
            ws_data_com.Unprotect("")

        for shp in list(ws_data_com.Shapes):
            if shp.Name.startswith("btnBuildX_"):
                shp.Delete()

        p2_q3 = ws_data_com.Range("P2:Q3")
        r2_s3 = ws_data_com.Range("R2:S3")
        p4_q5 = ws_data_com.Range("P4:Q5")
        r4_s5 = ws_data_com.Range("R4:S5")

        buttons = [
            ("btnBuildX_Save", p2_q3, "Save / Update", BUILDX_ORANGE, "SaveOrUpdateTender"),
            ("btnBuildX_ImportPDF", r2_s3, "Import Opening PDF", STEEL_NAVY, "ImportOpeningPDF"),
            ("btnBuildX_New", p4_q5, "New Tender", "334155", "NewBlankTender"),
            ("btnBuildX_Delete", r4_s5, "Delete Selected", "E11D48", "DeleteSelectedTender"),
        ]

        pad_x = 4
        pad_y = 3
        for name, rng, caption, hex_color, macro_name in buttons:
            shp = ws_data_com.Shapes.AddShape(
                5,  # msoShapeRoundedRectangle
                rng.Left + pad_x,
                rng.Top + pad_y,
                rng.Width - (pad_x * 2),
                rng.Height - (pad_y * 2),
            )
            shp.Name = name
            shp.Fill.Visible = True
            shp.Fill.Solid()
            shp.Fill.ForeColor.RGB = rgb_to_excel_bgr(hex_color)
            shp.Line.Visible = False
            shp.Placement = 3  # xlFreeFloating
            shp.TextFrame2.TextRange.Text = caption
            shp.TextFrame2.TextRange.Font.Name = FONT_FAMILY
            shp.TextFrame2.TextRange.Font.Size = 9.5
            shp.TextFrame2.TextRange.Font.Bold = True
            shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_excel_bgr(WHITE)
            shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2  # msoAlignCenter
            shp.TextFrame2.VerticalAnchor = 3  # msoAnchorMiddle
            shp.OnAction = f"modBuildX_OTM.{macro_name}"

        # Re-protect Data Sheet with AllowFiltering:=True
        ws_data_com.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=True,
            AllowSorting=False,
        )

        # Save as .xlsm (FileFormat = 52)
        if OUTPUT_XLSM.exists():
            OUTPUT_XLSM.unlink()
        wb_com.SaveAs(str(OUTPUT_XLSM.resolve()), FileFormat=52)
        print(f"[STEP 4] Macro-enabled PRO workbook compiled: {OUTPUT_XLSM.resolve()}")
        return True

    except Exception as exc:
        print("\n[WARNING] Excel COM VBA injection was blocked or failed:")
        print(f"          {exc}")
        return False

    finally:
        if wb_com is not None:
            try:
                wb_com.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def verify_pro_outputs(com_ok: bool):
    """Verify clean Dashboard, Data Sheet P1:S40 panel, Print Areas, and OLE-safe VBA."""
    assert BACKUP_XLSX.exists(), "Backup file missing!"
    assert com_ok and OUTPUT_XLSM.exists(), "PRO .xlsm file not generated!"

    wb_pro = openpyxl.load_workbook(OUTPUT_XLSM, data_only=False, keep_vba=True)
    assert set(wb_pro.sheetnames) == {"Dashboard", "Data Sheet", "Database"}
    assert wb_pro["Database"].sheet_state == "veryHidden"

    ws_dash = wb_pro["Dashboard"]
    ws_data = wb_pro["Data Sheet"]

    assert "A1:H40" in str(ws_dash.print_area).replace("$", "")
    assert ws_dash["J1"].value is None
    assert ws_dash.protection.sheet is True

    assert "A1:L261" in str(ws_data.print_area).replace("$", "")
    assert (ws_data.page_setup.fitToWidth in (None, 1, "1")) and int(ws_data.page_setup.fitToHeight) == 8
    assert ws_data["P1"].value == "SAVED TENDERS MANAGER"
    assert ws_data.column_dimensions["S"].width == 18
    assert ws_data.protection.sheet is True

    bas_txt = BAS_FILE.read_text(encoding="utf-8")
    assert "Application.DisplayAlerts = False" in bas_txt
    assert "wordApp.DisplayAlerts = 0" in bas_txt
    assert "NoEncodingDialog:=True" in bas_txt

    print("[VERIFY] Dashboard clean (A1:H40), Data Sheet P1:S40 ready (Col S=18, A1:L261 1x8), OLE-safe VBA verified.")


def main():
    stage_workbook()
    com_ok = compile_xlsm_via_com()
    verify_pro_outputs(com_ok)


if __name__ == "__main__":
    main()
