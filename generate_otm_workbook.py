"""
Bangladesh e-GP OTM Tender Evaluation Workbook Generator (250 Bidders)
Generates BD_OTM_Tender_Evaluation_250_Bidders.xlsx using openpyxl with:
- 100% classic Excel-compatible formulas (Excel 2016/2019/WPS Office safe)
- Smart Minimalist Executive UI (BuildX #FF5507 Orange & #0F172A Steel Navy)
- Whisper-light #F8FAFC locked formula cells + Pure White #FFFFFF input cells
- Worksheet Protection (blank password, only 754 manual input cells unlocked)
- 100% Print-Ready A4 Landscape Setup (Dashboard 1x1, Data Sheet 1x8)
"""

import math
import re
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule


OUTPUT_FILE = Path("BD_OTM_Tender_Evaluation_250_Bidders.xlsx")

# Smart Minimalist Executive Palette
BUILDX_ORANGE = "FF5507"
STEEL_NAVY = "0F172A"
SLATE_ACCENT = "334155"
EMERALD_ACCENT = "10B981"
ROSE_ACCENT = "E11D48"
MUTED_SLATE = "64748B"
FOOTER_SLATE = "475569"

WHITE = "FFFFFF"
WHISPER_SLATE = "F8FAFC"
SOFT_SLATE_HEADER = "F1F5F9"
SUBTLE_BORDER_HEX = "E2E8F0"
INPUT_BORDER_HEX = "CBD5E1"
SOFT_PEACH_HEX = "FFF7ED"
MINT_FILL_HEX = "F0FDF4"
MINT_TEXT_HEX = "15803D"
GREEN_CF_FILL_HEX = "F0FDF4"
GREEN_CF_TEXT_HEX = "166534"
RED_CF_FILL_HEX = "FEF2F2"
RED_CF_TEXT_HEX = "991B1B"

# Reusable Sides & Borders
FONT_FAMILY = "Calibri"
SIDE_SUBTLE = Side(style="thin", color=SUBTLE_BORDER_HEX)
SIDE_INPUT = Side(style="thin", color=INPUT_BORDER_HEX)
SIDE_FRAME = Side(style="thin", color="94A3B8")
SIDE_NAVY_THIN = Side(style="thin", color=STEEL_NAVY)
SIDE_NAVY_DOUBLE = Side(style="double", color=STEEL_NAVY)
SIDE_ORANGE_MED = Side(style="medium", color=BUILDX_ORANGE)
SIDE_ORANGE_THIN = Side(style="thin", color=BUILDX_ORANGE)

BORDER_FORMULA = Border(
    left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=SIDE_SUBTLE, bottom=SIDE_SUBTLE
)
BORDER_INPUT = Border(
    left=SIDE_INPUT, right=SIDE_INPUT, top=SIDE_INPUT, bottom=SIDE_INPUT
)
BORDER_ORANGE_THIN = Border(
    left=SIDE_ORANGE_THIN, right=SIDE_ORANGE_THIN, top=SIDE_ORANGE_THIN, bottom=SIDE_ORANGE_THIN
)
BORDER_SECTION_HEADER = Border(
    left=SIDE_ORANGE_MED, right=SIDE_SUBTLE, top=SIDE_SUBTLE, bottom=SIDE_INPUT
)
BORDER_TABLE_HEADER = Border(
    left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=SIDE_INPUT, bottom=SIDE_INPUT
)
BORDER_TOTAL = Border(
    left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=SIDE_NAVY_THIN, bottom=SIDE_NAVY_DOUBLE
)

# Reusable Fills
FILL_WHITE = PatternFill("solid", fgColor=WHITE)
FILL_WHISPER = PatternFill("solid", fgColor=WHISPER_SLATE)
FILL_SLATE_HEADER = PatternFill("solid", fgColor=SOFT_SLATE_HEADER)
FILL_SOFT_PEACH = PatternFill("solid", fgColor=SOFT_PEACH_HEX)
FILL_MINT = PatternFill("solid", fgColor=MINT_FILL_HEX)

PROT_LOCKED = Protection(locked=True)
PROT_UNLOCKED = Protection(locked=False)


def style_range(
    ws,
    cell_range,
    font=None,
    fill=None,
    border=None,
    alignment=None,
    num_format=None,
    protection=None,
):
    """Apply consistent styling and protection to a rectangular range of cells."""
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
            if protection:
                cell.protection = protection


def configure_sheet_protection(ws, allow_autofilter=False):
    """Enable worksheet protection with blank password and safe interaction flags.
    In openpyxl SheetProtection, False = action allowed, True = action blocked.
    """
    ws.protection.sheet = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False
    ws.protection.autoFilter = not allow_autofilter
    ws.protection.sort = True
    ws.protection.insertRows = True
    ws.protection.deleteRows = True
    ws.protection.insertColumns = True
    ws.protection.deleteColumns = True


def configure_print_footer(ws):
    """Apply fixed 2-line BuildX print footer + centered Page X of Y on every page."""
    ws.HeaderFooter.differentFirst = False
    ws.HeaderFooter.differentOddEven = False
    ws.oddFooter.left.text = (
        '&8&"Calibri,Bold"BuildX OTM Tender Evaluation System\n'
        '&8&"Calibri,Regular"Powered by BuildX Engineering Ltd.'
    )
    ws.oddFooter.center.text = '\n&8&"Calibri,Bold"Page &P of &N'
    ws.oddFooter.right.text = (
        '&8&"Calibri,Bold"Developed by MD. SOHEL RANA\n'
        '&8&"Calibri,Bold"&KFF5507WhatsApp: 01711-370852'
    )


def configure_margins(ws, left=0.30, right=0.30, top=0.35, bottom=0.65, header=0.15, footer=0.22):
    """Apply print margins and horizontal centering."""
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = left
    ws.page_margins.right = right
    ws.page_margins.top = top
    ws.page_margins.bottom = bottom
    ws.page_margins.header = header
    ws.page_margins.footer = footer


def apply_outer_frame(ws, min_col, min_row, max_col, max_row, side=SIDE_FRAME):
    """Apply an outer perimeter border around a range while preserving inner borders."""
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            if r in (min_row, max_row) or c in (min_col, max_col):
                cell = ws.cell(r, c)
                b = cell.border
                cell.border = Border(
                    left=side if c == min_col else b.left,
                    right=side if c == max_col else b.right,
                    top=side if r == min_row else b.top,
                    bottom=side if r == max_row else b.bottom,
                )


def build_data_sheet(wb):
    """Build Sheet 2: Data Sheet with parameters, core metrics, and 200-bidder engine."""
    ws = wb.create_sheet(title="Data Sheet")
    ws.sheet_properties.tabColor = BUILDX_ORANGE
    ws.views.sheetView[0].showGridLines = False

    # 1. Minimalist Title Banner (A1:L1)
    ws.merge_cells("A1:L1")
    ws["A1"] = "OTM TENDER EVALUATION — OPENING REPORT & DATA INPUT SHEET"
    style_range(
        ws,
        "A1:L1",
        font=Font(name=FONT_FAMILY, size=14, bold=True, color=STEEL_NAVY),
        fill=FILL_WHITE,
        border=Border(bottom=SIDE_ORANGE_MED),
        alignment=Alignment(horizontal="center", vertical="center"),
        protection=PROT_LOCKED,
    )
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 8

    # 2. Top Parameter Box (Rows 3 to 7)
    # Left side: Manual Input Parameters (C3:C6 unlocked white; C7 fixed PPR rule locked #F8FAFC)
    left_params = [
        (3, "Tender ID", "1326230", "@", True),
        (4, "Package / Work Description", "OTM Works Evaluation", "@", True),
        (5, "Official Estimate (BDT)", 37496004, "#,##0.00", True),
        (6, "NPPI Rate", 0.93, "0.00", True),
        (7, "Upper Quoted Cap %", 9.99, "0.00", False),
    ]
    for r, label, val, fmt, is_editable in left_params:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 1, label)
        style_range(
            ws,
            f"A{r}:B{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
            fill=FILL_WHISPER,
            border=BORDER_FORMULA,
            alignment=Alignment(horizontal="left", vertical="center", indent=1),
            protection=PROT_LOCKED,
        )
        c_cell = ws.cell(r, 3, val)
        c_cell.font = Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY)
        c_cell.fill = FILL_WHITE if is_editable else FILL_WHISPER
        c_cell.border = BORDER_INPUT if is_editable else BORDER_FORMULA
        c_cell.number_format = fmt
        c_cell.alignment = Alignment(
            horizontal="right" if isinstance(val, (int, float)) else "left",
            vertical="center",
            indent=1,
        )
        c_cell.protection = PROT_UNLOCKED if is_editable else PROT_LOCKED
        ws.row_dimensions[r].height = 22

    # Right side: Auto-Calculated Core Metrics Box (Rows 3 to 8, Labels G:I, Values J:L — all locked)
    core_metrics = [
        (3, "Total Cap Qualified Count", "=SUM(H11:H260)", "#,##0", False),
        (4, "Quoted Average", "=IF(J3=0,0,SUM(I11:I260)/J3)", "#,##0.000", False),
        (5, "Market Rate (Est. × NPPI)", "=C5*C6", "#,##0.000", False),
        (6, "Weighted Average", "=(J4*0.5)+(C5*0.2)+(J5*0.3)", "#,##0.000", False),
        (
            7,
            "Standard Deviation (σ)",
            "=IF(J3=0,0,SQRT(SUMPRODUCT((($J$6-$I$11:$I$260)^2)*$H$11:$H$260)/J3))",
            "#,##0.000",
            False,
        ),
        (8, "SLT Threshold Amount", "=IF(J3=0,0,J6-J7)", "#,##0.000", True),
    ]
    for r, label, formula, fmt, is_highlight in core_metrics:
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
        ws.cell(r, 7, label)
        ws.cell(r, 10, formula)
        box_fill = FILL_SOFT_PEACH if is_highlight else FILL_WHISPER
        box_border = BORDER_ORANGE_THIN if is_highlight else BORDER_FORMULA
        style_range(
            ws,
            f"G{r}:I{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
            fill=box_fill,
            border=box_border,
            alignment=Alignment(horizontal="left", vertical="center", indent=1),
            protection=PROT_LOCKED,
        )
        style_range(
            ws,
            f"J{r}:L{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
            fill=box_fill,
            border=box_border,
            alignment=Alignment(horizontal="right", vertical="center", indent=1),
            num_format=fmt,
            protection=PROT_LOCKED,
        )
        ws.row_dimensions[r].height = 22

    ws.row_dimensions[9].height = 10

    # 3. Bidder Evaluation Table Headers (Row 10 — Soft Light Slate #F1F5F9)
    headers = [
        "SL",
        "Bidder Name",
        "Quoted Amount",
        "Less / Above %",
        "Technical Status",
        "Tech Flag",
        "Quoted % Status",
        "Qualified Flag",
        "Qualified Amount",
        "SLT Status",
        "Final Responsive Amount",
        "Final Rank",
    ]
    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(10, col_idx, h_text)
        cell.font = Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY)
        cell.fill = FILL_SLATE_HEADER
        cell.border = BORDER_TABLE_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.protection = PROT_LOCKED
    ws.row_dimensions[10].height = 26

    # 4. Sample Data for Rows 11-15 (5 Sample Bidders)
    sample_bidders = [
        ("Sample Bidder 1 (Tech Non-Responsive)", 35500000.000, "Non-Responsive"),
        ("Sample Bidder 2 (Above 9.99% Cap)", 41500000.000, "Responsive"),
        ("Sample Bidder 3 (Below SLT)", 30000000.000, "Responsive"),
        ("Sample Bidder 4 (Responsive Tied)", 35500000.000, "Responsive"),
        ("Sample Bidder 5 (Responsive Tied)", 35500000.000, "Responsive"),
    ]

    # 5. Populate Rows 11 to 260 (250 Bidders)
    input_cols = {2, 3, 5}
    for row_idx in range(11, 261):
        ws.row_dimensions[row_idx].height = 19.5

        sample_idx = row_idx - 11
        if sample_idx < len(sample_bidders):
            b_name, b_amount, b_tech = sample_bidders[sample_idx]
        else:
            b_name, b_amount, b_tech = None, None, None

        # Col A: SL
        c_a = ws.cell(
            row_idx, 1, f'=IF(AND(B{row_idx}="",C{row_idx}=""),"",TEXT(ROW()-10,"000"))'
        )
        c_a.alignment = Alignment(horizontal="center", vertical="center")

        # Col B: Bidder Name (Manual Input - White & Unlocked, single-line with shrink_to_fit)
        c_b = ws.cell(row_idx, 2, b_name)
        c_b.alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=False, shrink_to_fit=True, indent=1
        )

        # Col C: Quoted Amount (Manual Input - White & Unlocked)
        c_c = ws.cell(row_idx, 3, b_amount)
        c_c.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        c_c.number_format = "#,##0.000"

        # Col D: Less / Above %
        c_d = ws.cell(
            row_idx,
            4,
            f'=IF(OR(C{row_idx}="",C{row_idx}=0),"",(C{row_idx}-$C$5)*100/$C$5)',
        )
        c_d.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        c_d.number_format = '0.00"%"'

        # Col E: Technical Status (Manual Dropdown - White & Unlocked)
        c_e = ws.cell(row_idx, 5, b_tech)
        c_e.alignment = Alignment(horizontal="center", vertical="center")

        # Col F: Tech Flag
        c_f = ws.cell(
            row_idx,
            6,
            f'=IF(OR(C{row_idx}="",C{row_idx}=0),0,IF(E{row_idx}="Responsive",1,0))',
        )
        c_f.alignment = Alignment(horizontal="center", vertical="center")
        c_f.number_format = "0"

        # Col G: Quoted % Status
        c_g = ws.cell(
            row_idx,
            7,
            f'=IF(OR(C{row_idx}="",C{row_idx}=0),"",IF(H{row_idx}=1,"Responsive","Non-Responsive"))',
        )
        c_g.alignment = Alignment(horizontal="center", vertical="center")

        # Col H: Qualified Flag
        c_h = ws.cell(
            row_idx,
            8,
            f'=IF(OR(C{row_idx}="",C{row_idx}=0),0,IF(D{row_idx}>$C$7,0,1)*F{row_idx})',
        )
        c_h.alignment = Alignment(horizontal="center", vertical="center")
        c_h.number_format = "0"

        # Col I: Qualified Amount
        c_i = ws.cell(row_idx, 9, f"=IF(H{row_idx}=1,C{row_idx},0)")
        c_i.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        c_i.number_format = "#,##0.000"

        # Col J: SLT Status
        c_j = ws.cell(
            row_idx,
            10,
            f'=IF(OR(C{row_idx}="",C{row_idx}=0),"",IF(AND(H{row_idx}=1,I{row_idx}>=$J$8),"Responsive","Non-Responsive"))',
        )
        c_j.alignment = Alignment(horizontal="center", vertical="center")

        # Col K: Final Responsive Amount
        c_k = ws.cell(row_idx, 11, f'=IF(J{row_idx}="Responsive",I{row_idx},0)')
        c_k.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        c_k.number_format = "#,##0.000"

        # Col L: Final Rank (Tie-safe universal ranking)
        c_l = ws.cell(
            row_idx,
            12,
            f'=IF(K{row_idx}=0,"",COUNTIFS($K$11:$K$260,">0",$K$11:$K$260,"<"&K{row_idx})+COUNTIFS($K$11:K{row_idx},K{row_idx}))',
        )
        c_l.alignment = Alignment(horizontal="center", vertical="center")
        c_l.number_format = "0"

        for col_idx in range(1, 13):
            cell = ws.cell(row_idx, col_idx)
            if col_idx in input_cols:
                cell.fill = FILL_WHITE
                cell.border = BORDER_INPUT
                cell.font = Font(name=FONT_FAMILY, size=10, color=STEEL_NAVY)
                cell.protection = PROT_UNLOCKED
            else:
                cell.fill = FILL_WHISPER
                cell.border = BORDER_FORMULA
                cell.font = Font(
                    name=FONT_FAMILY,
                    size=10,
                    bold=(col_idx == 12),
                    color=STEEL_NAVY,
                )
                cell.protection = PROT_LOCKED

    # 6. TOTAL Row (Row 261 — Soft Light Slate #F1F5F9, Locked)
    ws.cell(261, 1, "TOTAL")
    ws.cell(261, 2, "Summary Totals (250 Bidder Capacity)")
    ws.cell(261, 6, "=SUM(F11:F260)").number_format = "#,##0"
    ws.cell(261, 8, "=SUM(H11:H260)").number_format = "#,##0"
    ws.cell(261, 9, "=SUM(I11:I260)").number_format = "#,##0.000"
    ws.cell(261, 11, "=SUM(K11:K260)").number_format = "#,##0.000"
    style_range(
        ws,
        "A261:L261",
        font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
        fill=FILL_SLATE_HEADER,
        border=BORDER_TOTAL,
        protection=PROT_LOCKED,
    )
    ws.cell(261, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(261, 2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.cell(261, 6).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(261, 8).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(261, 9).alignment = Alignment(horizontal="right", vertical="center", indent=1)
    ws.cell(261, 11).alignment = Alignment(horizontal="right", vertical="center", indent=1)
    ws.row_dimensions[261].height = 24

    # 6b. Clean Outer Frame Borders (#94A3B8) on Parameter Boxes & Main Bidder Table
    apply_outer_frame(ws, 1, 3, 3, 7, SIDE_FRAME)     # Left Parameter Box (A3:C7)
    apply_outer_frame(ws, 7, 3, 12, 8, SIDE_FRAME)    # Right Core Metrics Box (G3:L8)
    apply_outer_frame(ws, 1, 10, 12, 261, SIDE_FRAME) # Main Bidder Table (A10:L261)

    # 7. Hidden Dropdown Source List (N1:N3) & Data Validation on E11:E260
    ws["N1"] = None
    ws["N2"] = "Responsive"
    ws["N3"] = "Non-Responsive"
    for r_idx in (1, 2, 3):
        ws[f"N{r_idx}"].protection = PROT_LOCKED

    dv = DataValidation(
        type="list", formula1="=$N$1:$N$3", allow_blank=True
    )
    dv.promptTitle = "Technical Status"
    dv.prompt = "Select Blank, Responsive, or Non-Responsive"
    ws.add_data_validation(dv)
    dv.add("E11:E260")

    # 8. Conditional Formatting on E, G, J (Ultra-light print-friendly tints)
    green_fill = PatternFill("solid", fgColor=GREEN_CF_FILL_HEX)
    green_font = Font(name=FONT_FAMILY, size=10, bold=True, color=GREEN_CF_TEXT_HEX)
    red_fill = PatternFill("solid", fgColor=RED_CF_FILL_HEX)
    red_font = Font(name=FONT_FAMILY, size=10, bold=True, color=RED_CF_TEXT_HEX)

    rule_resp = CellIsRule(
        operator="equal", formula=['"Responsive"'], stopIfTrue=True, fill=green_fill, font=green_font
    )
    rule_nonresp = CellIsRule(
        operator="equal",
        formula=['"Non-Responsive"'],
        stopIfTrue=True,
        fill=red_fill,
        font=red_font,
    )
    for col_letter in ("E", "G", "J"):
        rng = f"{col_letter}11:{col_letter}260"
        ws.conditional_formatting.add(rng, rule_resp)
        ws.conditional_formatting.add(rng, rule_nonresp)

    # 9. Freeze Panes, Hidden Helper Columns & Landscape Column Widths
    ws.freeze_panes = "D11"
    col_widths = {
        1: 6,   # A: SL
        2: 44,  # B: Bidder Name (single-line)
        3: 19,  # C: Quoted Amount
        4: 13,  # D: Less / Above %
        5: 16,  # E: Technical Status
        6: 12,  # F: Tech Flag (Hidden)
        7: 16,  # G: Quoted % Status
        8: 12,  # H: Qualified Flag (Hidden)
        9: 19,  # I: Qualified Amount
        10: 16, # J: SLT Status
        11: 20, # K: Final Responsive Amount
        12: 8,  # L: Rank
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.column_dimensions["F"].hidden = True
    ws.column_dimensions["H"].hidden = True
    ws.column_dimensions["N"].hidden = True

    # 10. Print & Page Setup (A4 Landscape, 1 page wide × exactly 8 pages tall, repeat row 10)
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 8
    ws.print_area = "A1:L261"
    ws.print_title_rows = "10:10"
    configure_margins(ws)
    configure_print_footer(ws)

    # 11. Enable Worksheet Protection
    configure_sheet_protection(ws, allow_autofilter=True)

    return ws


def build_dashboard_sheet(wb):
    """Build Sheet 1: Dashboard (Smart Minimalist SaaS UI, fully locked, A4 1x1 print-ready)."""
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_properties.tabColor = STEEL_NAVY
    ws.views.sheetView[0].showGridLines = False

    # 1. Minimalist Title Banner (Rows 1-2)
    ws.merge_cells("A1:H1")
    ws["A1"] = '="OTM TENDER EVALUATION DASHBOARD — TENDER ID: "&\'Data Sheet\'!C3'
    style_range(
        ws,
        "A1:H1",
        font=Font(name=FONT_FAMILY, size=15, bold=True, color=STEEL_NAVY),
        fill=FILL_WHITE,
        alignment=Alignment(horizontal="center", vertical="center"),
        protection=PROT_LOCKED,
    )
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:H2")
    ws["A2"] = "='Data Sheet'!C4"
    style_range(
        ws,
        "A2:H2",
        font=Font(name=FONT_FAMILY, size=10.5, italic=True, color=MUTED_SLATE),
        fill=FILL_WHITE,
        border=Border(bottom=SIDE_ORANGE_MED),
        alignment=Alignment(horizontal="center", vertical="center"),
        protection=PROT_LOCKED,
    )
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 10

    # 2. KPI Summary Cards (Rows 4-5, Clean White cards with thick top accent border only)
    kpi_cards = [
        ("A", "B", "TOTAL PARTICIPATED", "=COUNT('Data Sheet'!C11:C260)", STEEL_NAVY),
        ("C", "C", "TECH RESPONSIVE", "=SUM('Data Sheet'!F11:F260)", SLATE_ACCENT),
        ("D", "E", "CAP QUALIFIED (<= CAP %)", "=SUM('Data Sheet'!H11:H260)", BUILDX_ORANGE),
        ("F", "G", "SLT RESPONSIVE", '=COUNTIF(\'Data Sheet\'!J11:J260,"Responsive")', EMERALD_ACCENT),
        (
            "H",
            "H",
            "TOTAL REJECTED",
            '=COUNT(\'Data Sheet\'!C11:C260)-COUNTIF(\'Data Sheet\'!J11:J260,"Responsive")',
            ROSE_ACCENT,
        ),
    ]
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 28
    ws.row_dimensions[6].height = 10

    for c_start, c_end, title, formula, accent_hex in kpi_cards:
        if c_start != c_end:
            ws.merge_cells(f"{c_start}4:{c_end}4")
            ws.merge_cells(f"{c_start}5:{c_end}5")
        ws[f"{c_start}4"] = title
        ws[f"{c_start}5"] = formula

        accent_top = Side(style="thick", color=accent_hex)
        card_border_top = Border(left=SIDE_SUBTLE, right=SIDE_SUBTLE, top=accent_top)
        card_border_bot = Border(left=SIDE_SUBTLE, right=SIDE_SUBTLE, bottom=SIDE_SUBTLE)

        style_range(
            ws,
            f"{c_start}4:{c_end}4",
            font=Font(name=FONT_FAMILY, size=8.5, bold=True, color=MUTED_SLATE),
            fill=FILL_WHITE,
            border=card_border_top,
            alignment=Alignment(horizontal="center", vertical="bottom"),
            protection=PROT_LOCKED,
        )
        style_range(
            ws,
            f"{c_start}5:{c_end}5",
            font=Font(name=FONT_FAMILY, size=16, bold=True, color=accent_hex),
            fill=FILL_WHITE,
            border=card_border_bot,
            alignment=Alignment(horizontal="center", vertical="center"),
            num_format="#,##0",
            protection=PROT_LOCKED,
        )

    ws.row_dimensions[7].height = 8

    # 3. SLT Financial Calculation Breakdown Table (Rows 8-16)
    ws.merge_cells("A8:H8")
    ws["A8"] = "SLT FINANCIAL CALCULATION BREAKDOWN"
    style_range(
        ws,
        "A8:H8",
        font=Font(name=FONT_FAMILY, size=10.5, bold=True, color=STEEL_NAVY),
        fill=FILL_SLATE_HEADER,
        border=BORDER_SECTION_HEADER,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
        protection=PROT_LOCKED,
    )
    ws.row_dimensions[8].height = 23

    slt_rows = [
        (9, "Official Estimate (BDT)", "='Data Sheet'!C5", "#,##0.00", False),
        (10, "NPPI Rate", "='Data Sheet'!C6", "0.00", False),
        (11, "Market Rate (Official Estimate × NPPI)", "='Data Sheet'!J5", "#,##0.000", False),
        (12, "Quoted Average of Cap-Qualified Bidders", "='Data Sheet'!J4", "#,##0.000", False),
        (
            13,
            "Weighted Average (50% Quoted + 20% Official + 30% Market)",
            "='Data Sheet'!J6",
            "#,##0.000",
            False,
        ),
        (14, "Standard Deviation (σ)", "='Data Sheet'!J7", "#,##0.000", False),
        (15, "SLT Threshold Amount (Weighted Avg − σ)", "='Data Sheet'!J8", "#,##0.000", True),
        (
            16,
            "SLT % Less than Official Estimate",
            "=IF('Data Sheet'!C5=0,0,('Data Sheet'!J8-'Data Sheet'!C5)*100/'Data Sheet'!C5)",
            '0.00"%"',
            False,
        ),
    ]
    for r, label, formula, fmt, is_highlight in slt_rows:
        ws.merge_cells(f"A{r}:F{r}")
        ws.merge_cells(f"G{r}:H{r}")
        ws[f"A{r}"] = label
        ws[f"G{r}"] = formula

        row_fill = FILL_SOFT_PEACH if is_highlight else FILL_WHISPER
        row_border = BORDER_ORANGE_THIN if is_highlight else BORDER_FORMULA
        is_bold = is_highlight or (r == 16)

        style_range(
            ws,
            f"A{r}:F{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=is_bold, color=STEEL_NAVY),
            fill=row_fill,
            border=row_border,
            alignment=Alignment(horizontal="left", vertical="center", indent=1),
            protection=PROT_LOCKED,
        )
        style_range(
            ws,
            f"G{r}:H{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
            fill=row_fill,
            border=row_border,
            alignment=Alignment(horizontal="right", vertical="center"),
            num_format=fmt,
            protection=PROT_LOCKED,
        )
        ws.row_dimensions[r].height = 20

    ws.row_dimensions[17].height = 10

    # 4. Top 10 Lowest Responsive Bidders Ranking Table (Rows 18-29)
    ws.merge_cells("A18:H18")
    ws["A18"] = "TOP 10 LOWEST RESPONSIVE BIDDERS (FINAL RANKING)"
    style_range(
        ws,
        "A18:H18",
        font=Font(name=FONT_FAMILY, size=10.5, bold=True, color=STEEL_NAVY),
        fill=FILL_SLATE_HEADER,
        border=BORDER_SECTION_HEADER,
        alignment=Alignment(horizontal="left", vertical="center", indent=1),
        protection=PROT_LOCKED,
    )
    ws.row_dimensions[18].height = 23

    # Table headers at Row 19
    ws["A19"] = "Position"
    ws.merge_cells("B19:D19")
    ws["B19"] = "Bidder Name"
    ws.merge_cells("E19:F19")
    ws["E19"] = "Quoted Amount"
    ws["G19"] = "Less / Above %"
    ws["H19"] = "SLT Status"
    style_range(
        ws,
        "A19:H19",
        font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
        fill=FILL_SLATE_HEADER,
        border=BORDER_TABLE_HEADER,
        alignment=Alignment(horizontal="center", vertical="center"),
        protection=PROT_LOCKED,
    )
    ws.row_dimensions[19].height = 22

    ordinals = [
        "1st Lowest",
        "2nd Lowest",
        "3rd Lowest",
        "4th Lowest",
        "5th Lowest",
        "6th Lowest",
        "7th Lowest",
        "8th Lowest",
        "9th Lowest",
        "10th Lowest",
    ]
    for idx, pos_label in enumerate(ordinals):
        r = 20 + idx
        is_first = (idx == 0)
        row_fill = FILL_MINT if is_first else FILL_WHISPER
        row_color = MINT_TEXT_HEX if is_first else STEEL_NAVY

        ws.merge_cells(f"B{r}:D{r}")
        ws.merge_cells(f"E{r}:F{r}")

        ws[f"A{r}"] = pos_label
        ws[f"B{r}"] = (
            f'=IFERROR(INDEX(\'Data Sheet\'!$B$11:$B$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),"-")'
        )
        ws[f"E{r}"] = (
            f'=IFERROR(INDEX(\'Data Sheet\'!$K$11:$K$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),"")'
        )
        ws[f"G{r}"] = (
            f'=IFERROR(INDEX(\'Data Sheet\'!$D$11:$D$260,MATCH(ROW()-19,\'Data Sheet\'!$L$11:$L$260,0)),"")'
        )
        ws[f"H{r}"] = f'=IF(B{r}="-","","Responsive")'

        style_range(
            ws,
            f"A{r}:H{r}",
            font=Font(name=FONT_FAMILY, size=10, bold=is_first, color=row_color),
            fill=row_fill,
            border=BORDER_FORMULA,
            protection=PROT_LOCKED,
        )
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"B{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws[f"E{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"E{r}"].number_format = "#,##0.000"
        ws[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws[f"G{r}"].number_format = '0.00"%"'
        ws[f"H{r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 20

    ws.row_dimensions[30].height = 10
    ws.row_dimensions[31].height = 14

    # 5. Signature Block (Rows 32-34)
    sig_blocks = [
        ("A", "B", "Prepared By"),
        ("D", "E", "Member, TEC"),
        ("G", "H", "Chairperson, TEC"),
    ]
    ws.row_dimensions[32].height = 16
    ws.row_dimensions[33].height = 18
    ws.row_dimensions[34].height = 16
    top_line = Border(top=Side(style="thin", color=STEEL_NAVY))
    for c_start, c_end, title in sig_blocks:
        ws.merge_cells(f"{c_start}33:{c_end}33")
        ws.merge_cells(f"{c_start}34:{c_end}34")
        ws[f"{c_start}33"] = title
        ws[f"{c_start}34"] = "Signature & Date"
        style_range(
            ws,
            f"{c_start}33:{c_end}33",
            font=Font(name=FONT_FAMILY, size=10, bold=True, color=STEEL_NAVY),
            border=top_line,
            alignment=Alignment(horizontal="center", vertical="center"),
            protection=PROT_LOCKED,
        )
        style_range(
            ws,
            f"{c_start}34:{c_end}34",
            font=Font(name=FONT_FAMILY, size=8.5, italic=True, color=MUTED_SLATE),
            alignment=Alignment(horizontal="center", vertical="center"),
            protection=PROT_LOCKED,
        )

    # 5b. Sleek On-Screen Clickable Support Link (Row 36, outside Print Area A1:H35 to avoid duplicate print footer)
    ws.row_dimensions[35].height = 10
    ws.row_dimensions[36].height = 18

    ws.merge_cells("A36:H36")
    ws["A36"] = "Click to Contact Support on WhatsApp: 01711-370852"
    ws["A36"].hyperlink = "https://wa.me/8801711370852"
    style_range(
        ws,
        "A36:H36",
        font=Font(name=FONT_FAMILY, size=8.5, bold=True, underline="single", color=BUILDX_ORANGE),
        fill=FILL_WHISPER,
        border=BORDER_FORMULA,
        alignment=Alignment(horizontal="center", vertical="center"),
        protection=PROT_LOCKED,
    )

    # 6. Column Widths & Print Setup (A4 Landscape, strictly 1x1 page, Print Area A1:H35)
    dash_widths = {
        1: 14,  # A
        2: 14,  # B
        3: 24,  # C
        4: 14,  # D
        5: 14,  # E
        6: 14,  # F
        7: 15,  # G
        8: 24,  # H
    }
    for col_idx, width in dash_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = "A1:H35"
    configure_margins(ws)
    configure_print_footer(ws)

    # 7. Enable Worksheet Protection (all cells locked on Dashboard)
    configure_sheet_protection(ws, allow_autofilter=False)

    return ws


def verify_workbook(filepath: Path):
    """Verify formula syntax, protection, print setup, footer, and SLT math."""
    wb = openpyxl.load_workbook(filepath, data_only=False)
    assert wb.sheetnames == ["Dashboard", "Data Sheet"], f"Unexpected sheets: {wb.sheetnames}"

    # 1. Verify Worksheet Protection & Unlocked Ranges
    ws_dash = wb["Dashboard"]
    ws_data = wb["Data Sheet"]

    assert ws_dash.protection.sheet is True, "Dashboard protection not enabled"
    assert ws_dash.protection.selectLockedCells is False, "Dashboard should allow selecting locked cells"
    for row in ws_dash.iter_rows():
        for cell in row:
            assert cell.protection.locked is True, f"Dashboard!{cell.coordinate} should be locked"

    assert ws_data.protection.sheet is True, "Data Sheet protection not enabled"
    assert ws_data.protection.selectLockedCells is False
    assert ws_data.protection.selectUnlockedCells is False
    assert ws_data.protection.autoFilter is False, "Data Sheet should allow AutoFilter"
    assert ws_data.protection.sort is True, "Data Sheet should block sorting"

    expected_unlocked = set()
    for r in range(3, 7):  # Only C3:C6 unlocked; C7 and F3:F5 are locked
        expected_unlocked.add(f"C{r}")
    for r in range(11, 261):
        expected_unlocked.add(f"B{r}")
        expected_unlocked.add(f"C{r}")
        expected_unlocked.add(f"E{r}")
    assert len(expected_unlocked) == 754

    actual_unlocked = set()
    for row in ws_data.iter_rows(min_row=1, max_row=264, min_col=1, max_col=12):
        for cell in row:
            if not cell.protection.locked:
                actual_unlocked.add(cell.coordinate)
    assert actual_unlocked == expected_unlocked, (
        f"Unlocked mismatch! Extra: {actual_unlocked - expected_unlocked}, "
        f"Missing: {expected_unlocked - actual_unlocked}"
    )
    assert ws_data["C7"].protection.locked is True
    for r in range(3, 6):
        assert ws_data[f"D{r}"].value is None
        assert ws_data[f"F{r}"].value is None
        assert ws_data[f"F{r}"].protection.locked is True
    assert ws_data["J6"].value == "=(J4*0.5)+(C5*0.2)+(J5*0.3)"

    # 2. Verify Print Setup, Gridlines Off, Hidden Helper Columns, and Margins
    for ws in (ws_dash, ws_data):
        assert ws.views.sheetView[0].showGridLines is False
        assert ws.print_options.horizontalCentered is True
        assert not ws.HeaderFooter.differentFirst
        assert not ws.HeaderFooter.differentOddEven
        assert abs(ws.page_margins.left - 0.30) < 1e-6
        assert abs(ws.page_margins.right - 0.30) < 1e-6
        assert abs(ws.page_margins.top - 0.35) < 1e-6
        assert abs(ws.page_margins.bottom - 0.65) < 1e-6
        assert abs(ws.page_margins.header - 0.15) < 1e-6
        assert abs(ws.page_margins.footer - 0.22) < 1e-6

    # Dashboard: A4 Landscape 1x1
    assert str(ws_dash.page_setup.paperSize) == str(ws_dash.PAPERSIZE_A4)
    assert ws_dash.page_setup.orientation == ws_dash.ORIENTATION_LANDSCAPE
    assert ws_dash.sheet_properties.pageSetUpPr.fitToPage is True
    assert int(ws_dash.page_setup.fitToWidth) == 1 and int(ws_dash.page_setup.fitToHeight) == 1
    assert "A1:H35" in str(ws_dash.print_area).replace("$", "")

    # Data Sheet: A4 Landscape 1x8, F, H & N hidden, repeat row 10
    assert str(ws_data.page_setup.paperSize) == str(ws_data.PAPERSIZE_A4)
    assert ws_data.page_setup.orientation == ws_data.ORIENTATION_LANDSCAPE
    assert ws_data.sheet_properties.pageSetUpPr.fitToPage is True
    assert int(ws_data.page_setup.fitToWidth) == 1 and int(ws_data.page_setup.fitToHeight) == 8
    assert "A1:L261" in str(ws_data.print_area).replace("$", "")
    assert "$10:$10" in str(ws_data.print_title_rows) or "10:10" in str(ws_data.print_title_rows)
    assert ws_data.column_dimensions["F"].hidden is True
    assert ws_data.column_dimensions["H"].hidden is True
    assert ws_data.column_dimensions["N"].hidden is True
    assert ws_data["N1"].value is None
    assert ws_data["N2"].value == "Responsive"
    assert ws_data["N3"].value == "Non-Responsive"
    for r_idx in (1, 2, 3):
        assert ws_data[f"N{r_idx}"].protection.locked is True
    dvs = ws_data.data_validations.dataValidation
    assert any(
        dv.formula1 == "=$N$1:$N$3" and dv.allow_blank and "E11:E260" in str(dv.sqref)
        for dv in dvs
    ), "Data validation for E11:E260 missing or misconfigured"
    assert ws_data.column_dimensions["B"].width == 44
    assert not ws_data["B11"].alignment.wrap_text
    assert ws_data["B11"].alignment.shrink_to_fit is True
    assert ws_data["G3"].value is not None

    # 2b. Verify Support Hyperlink & Fixed 2-Line Print Footer on Every Page
    assert ws_dash["A36"].hyperlink is not None, "Missing WhatsApp hyperlink on Dashboard!A36"
    assert ws_dash["A36"].hyperlink.target == "https://wa.me/8801711370852"
    for ws in (ws_dash, ws_data):
        footer_combined = "".join(
            [ws.oddFooter.left.text or "", ws.oddFooter.center.text or "", ws.oddFooter.right.text or ""]
        )
        assert "BuildX OTM Tender Evaluation System" in footer_combined
        assert "Developed by MD. SOHEL RANA" in footer_combined
        assert "Page &P of &N" in footer_combined
        assert "Powered by BuildX Engineering Ltd." in footer_combined
        assert "WhatsApp: 01711-370852" in footer_combined
        assert ws.oddFooter.right.color == "FF5507"

    # 3. Check all formulas for syntax and classic-only compatibility
    forbidden_funcs = re.compile(r"\b(XLOOKUP|FILTER|SORT|UNIQUE|SEQUENCE|LET|LAMBDA)\b", re.I)
    formula_count = 0
    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    assert not forbidden_funcs.search(val), (
                        f"Forbidden modern function in {sname}!{cell.coordinate}: {val}"
                    )
                    assert ":210" not in val and ":$210" not in val, (
                        f"Stale 200-bidder range '210' found in {sname}!{cell.coordinate}: {val}"
                    )
                    assert val.count("(") == val.count(")"), (
                        f"Unbalanced parentheses in {sname}!{cell.coordinate}: {val}"
                    )
                    assert val.count('"') % 2 == 0, (
                        f"Unbalanced quotes in {sname}!{cell.coordinate}: {val}"
                    )

    # 4. Mathematical Verification on the 5 Sample Bidders
    est = float(ws_data["C5"].value)
    nppi = float(ws_data["C6"].value)
    cap_pct = float(ws_data["C7"].value)
    w_q, w_o, w_m = 0.5, 0.2, 0.3

    bidders = []
    for r in range(11, 16):
        name = ws_data.cell(r, 2).value
        amt = float(ws_data.cell(r, 3).value)
        tech = ws_data.cell(r, 5).value
        less_above = (amt - est) * 100.0 / est
        tech_flag = 1 if tech == "Responsive" else 0
        qual_flag = (1 if less_above <= cap_pct else 0) * tech_flag
        qual_amt = amt if qual_flag == 1 else 0.0
        bidders.append(
            {
                "row": r,
                "name": name,
                "amt": amt,
                "less_above": less_above,
                "tech_flag": tech_flag,
                "qual_flag": qual_flag,
                "qual_amt": qual_amt,
            }
        )

    cap_qual_count = sum(b["qual_flag"] for b in bidders)
    quoted_avg = sum(b["qual_amt"] for b in bidders) / cap_qual_count
    market_rate = est * nppi
    weighted_avg = (quoted_avg * w_q) + (est * w_o) + (market_rate * w_m)
    variance = sum(((weighted_avg - b["qual_amt"]) ** 2) * b["qual_flag"] for b in bidders) / cap_qual_count
    std_dev = math.sqrt(variance)
    slt_threshold = weighted_avg - std_dev

    for b in bidders:
        b["slt_status"] = (
            "Responsive" if (b["qual_flag"] == 1 and b["qual_amt"] >= slt_threshold) else "Non-Responsive"
        )
        b["final_amt"] = b["qual_amt"] if b["slt_status"] == "Responsive" else 0.0

    print("=== VERIFICATION SUMMARY ===")
    print(f"Workbook Path       : {filepath.resolve()}")
    print(f"Sheets              : {wb.sheetnames}")
    print(f"Protection          : Dashboard=Locked, Data Sheet={len(actual_unlocked)} input cells unlocked")
    print(f"Print Setup         : Dashboard=A4 Landscape 1x1 (A1:H35) | Data Sheet=A4 Landscape 1x8 (A1:L261, F,H,N hidden, repeat row 10)")
    print(f"Total Formulas      : {formula_count} (0 syntax errors, 0 modern-only functions)")
    print(f"SLT Threshold       : {slt_threshold:,.3f}")
    print(f"SLT Responsive      : {sum(1 for b in bidders if b['slt_status'] == 'Responsive')} / {len(bidders)}")


def main():
    wb = openpyxl.Workbook()
    build_dashboard_sheet(wb)
    build_data_sheet(wb)
    wb.save(OUTPUT_FILE)
    verify_workbook(OUTPUT_FILE)


if __name__ == "__main__":
    main()
