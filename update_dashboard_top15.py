"""
In-place updater for BD_OTM_Tender_Evaluation_250_Bidders.xlsx.
Preserves Data Sheet 100% untouched (all user bidder data, formulas, and protection),
and expands Dashboard ranking table from Top 10 to Top 15 Lowest Responsive Bidders.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side


WORKBOOK_PATH = Path("BD_OTM_Tender_Evaluation_250_Bidders.xlsx")

FONT_FAMILY = "Calibri"
STEEL_NAVY = "0F172A"
BUILDX_ORANGE = "FF5507"
MUTED_SLATE = "64748B"
WHISPER_SLATE = "F8FAFC"
SUBTLE_BORDER_HEX = "E2E8F0"

SIDE_SUBTLE = Side(style="thin", color=SUBTLE_BORDER_HEX)
BORDER_FORMULA = Border(
    left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=SIDE_SUBTLE, bottom=SIDE_SUBTLE
)
FILL_WHISPER = PatternFill("solid", fgColor=WHISPER_SLATE)
PROT_LOCKED = Protection(locked=True)


def style_range(ws, cell_range, font=None, fill=None, border=None, alignment=None, num_format=None):
    """Apply consistent styling and locked protection to a cell range."""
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
            if num_format:
                cell.number_format = num_format
            cell.protection = PROT_LOCKED


def update_dashboard_in_place(filepath: Path):
    """Load workbook in-place, update only Dashboard to Top 15, leave Data Sheet untouched."""
    wb = openpyxl.load_workbook(filepath)
    ws_dash = wb["Dashboard"]
    ws_data = wb["Data Sheet"]

    # Snapshot Data Sheet values & protection to prove 0 modifications
    data_snapshot = [
        (cell.coordinate, cell.value, cell.protection.locked)
        for row in ws_data.iter_rows()
        for cell in row
        if cell.value is not None or not cell.protection.locked
    ]

    # 1. Update Section Header A18
    ws_dash["A18"] = "TOP 15 LOWEST RESPONSIVE BIDDERS (FINAL RANKING)"

    # 2. Unmerge and clear old Rows 30-37
    ranges_to_unmerge = [
        str(mr)
        for mr in list(ws_dash.merged_cells.ranges)
        if mr.max_row >= 30 and mr.min_row <= 37
    ]
    for mr_str in ranges_to_unmerge:
        ws_dash.unmerge_cells(mr_str)

    for r in range(30, 38):
        for c in range(1, 9):
            cell = ws_dash.cell(r, c)
            cell.value = None
            cell.hyperlink = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            cell.number_format = "General"
            cell.protection = PROT_LOCKED

    # 3. Tighten row heights for Rows 20-29 to 18.5pt
    for r in range(20, 30):
        ws_dash.row_dimensions[r].height = 18.5

    # 4. Add Rows 30-34 (11th Lowest to 15th Lowest)
    extra_ordinals = [
        "11th Lowest",
        "12th Lowest",
        "13th Lowest",
        "14th Lowest",
        "15th Lowest",
    ]
    for idx, pos_label in enumerate(extra_ordinals):
        r = 30 + idx
        ws_dash.merge_cells(f"B{r}:D{r}")
        ws_dash.merge_cells(f"E{r}:F{r}")

        ws_dash[f"A{r}"] = pos_label
        ws_dash[f"B{r}"] = (
            f'=IFERROR(INDEX(\'Data Sheet\'!$B$11:$B$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),"-")'
        )
        ws_dash[f"E{r}"] = (
            f'=IFERROR(INDEX(\'Data Sheet\'!$K$11:$K$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),"")'
        )
        ws_dash[f"G{r}"] = (
            f'=IFERROR(INDEX(\'Data Sheet\'!$D$11:$D$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),"")'
        )
        ws_dash[f"H{r}"] = f'=IF(B{r}="-","","Responsive")'

        style_range(
            ws_dash,
            f"A{r}:H{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=False, color=STEEL_NAVY),
            fill=FILL_WHISPER,
            border=BORDER_FORMULA,
        )
        ws_dash[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"B{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash[f"E{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"E{r}"].number_format = "#,##0.00"
        ws_dash[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"G{r}"].number_format = '0.00"%"'
        ws_dash[f"H{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.row_dimensions[r].height = 18.5

    # 5. Spacers at Rows 35-37
    ws_dash.row_dimensions[35].height = 8
    ws_dash.row_dimensions[36].height = 12
    ws_dash.row_dimensions[37].height = 14

    # 6. TEC Signature Block at Rows 38-39
    sig_blocks = [
        ("A", "B", "Prepared By"),
        ("D", "E", "Member, TEC"),
        ("G", "H", "Chairperson, TEC"),
    ]
    ws_dash.row_dimensions[38].height = 18
    ws_dash.row_dimensions[39].height = 16
    top_line = Border(top=Side(style="thin", color=STEEL_NAVY))
    for c_start, c_end, title in sig_blocks:
        ws_dash.merge_cells(f"{c_start}38:{c_end}38")
        ws_dash.merge_cells(f"{c_start}39:{c_end}39")
        ws_dash[f"{c_start}38"] = title
        ws_dash[f"{c_start}39"] = "Signature & Date"
        style_range(
            ws_dash,
            f"{c_start}38:{c_end}38",
            font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
            border=top_line,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        style_range(
            ws_dash,
            f"{c_start}39:{c_end}39",
            font=Font(name=FONT_FAMILY, size=8.5, italic=True, color=MUTED_SLATE),
            alignment=Alignment(horizontal="center", vertical="center"),
        )

    # 7. Clickable WhatsApp Support Link at Row 41 (Row 40 spacer)
    ws_dash.row_dimensions[40].height = 10
    ws_dash.row_dimensions[41].height = 18
    ws_dash.merge_cells("A41:H41")
    ws_dash["A41"] = "Click to Contact Support on WhatsApp: 01711-370852"
    ws_dash["A41"].hyperlink = "https://wa.me/8801711370852"
    style_range(
        ws_dash,
        "A41:H41",
        font=Font(name=FONT_FAMILY, size=8.5, bold=True, underline="single", color=BUILDX_ORANGE),
        fill=FILL_WHISPER,
        border=BORDER_FORMULA,
        alignment=Alignment(horizontal="center", vertical="center"),
    )

    # 8. Keep 1-Page A4 Landscape Print Setup & Print Area A1:H40 (oddFooter untouched)
    ws_dash.print_area = "A1:H40"
    ws_dash.sheet_properties.pageSetUpPr.fitToPage = True
    ws_dash.page_setup.paperSize = ws_dash.PAPERSIZE_A4
    ws_dash.page_setup.orientation = ws_dash.ORIENTATION_LANDSCAPE
    ws_dash.page_setup.fitToWidth = 1
    ws_dash.page_setup.fitToHeight = 1
    ws_dash.print_options.horizontalCentered = True

    # Ensure Dashboard protection remains active
    ws_dash.protection.sheet = True
    ws_dash.protection.selectLockedCells = False
    ws_dash.protection.selectUnlockedCells = False
    ws_dash.protection.sort = True

    wb.save(filepath)

    # 9. Verification after reload
    wb_check = openpyxl.load_workbook(filepath, data_only=False)
    ws_dash_c = wb_check["Dashboard"]
    ws_data_c = wb_check["Data Sheet"]

    data_after = [
        (cell.coordinate, cell.value, cell.protection.locked)
        for row in ws_data_c.iter_rows()
        for cell in row
        if cell.value is not None or not cell.protection.locked
    ]
    assert data_after == data_snapshot, "Data Sheet was modified unexpectedly!"
    assert ws_data_c.protection.sheet is True

    assert ws_dash_c["A18"].value == "TOP 15 LOWEST RESPONSIVE BIDDERS (FINAL RANKING)"
    assert ws_dash_c["A20"].value == "1st Lowest"
    assert ws_dash_c["A34"].value == "15th Lowest"
    assert ws_dash_c["A38"].value == "Prepared By"
    assert ws_dash_c["D38"].value == "Member, TEC"
    assert ws_dash_c["G38"].value == "Chairperson, TEC"
    assert ws_dash_c["A41"].hyperlink is not None
    assert ws_dash_c["A41"].hyperlink.target == "https://wa.me/8801711370852"
    assert "A1:H40" in str(ws_dash_c.print_area).replace("$", "")
    assert int(ws_dash_c.page_setup.fitToWidth) == 1 and int(ws_dash_c.page_setup.fitToHeight) == 1
    assert ws_dash_c.page_setup.orientation == ws_dash_c.ORIENTATION_LANDSCAPE
    assert str(ws_dash_c.page_setup.paperSize) == str(ws_dash_c.PAPERSIZE_A4)
    assert ws_dash_c.print_options.horizontalCentered is True
    assert ws_dash_c.protection.sheet is True

    print("=== IN-PLACE UPDATE VERIFIED ===")
    print(f"Workbook       : {filepath.resolve()}")
    print("Data Sheet     : 100% untouched (all user data, formulas & protection preserved)")
    print("Dashboard      : Top 15 Lowest (Rows 20-34 @ 18.5pt), Signatures (38-39), WhatsApp (41)")
    print("Print Setup    : A4 Landscape 1x1 | Print Area A1:H40 | Native 2-line oddFooter intact")


if __name__ == "__main__":
    update_dashboard_in_place(WORKBOOK_PATH)
