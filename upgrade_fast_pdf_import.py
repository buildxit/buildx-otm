import os
import time
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_PATH = os.path.join(PROJECT_DIR, "modBuildX_OTM.bas")
TEST_PDF = r"C:\Users\sarke\Downloads\opening dumki.pdf"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
VBEXT_CT_MSFORM = 3

FRM_CODE = '''Option Explicit
Public Cancelled As Boolean
Public PastedText As String

Private Sub UserForm_Initialize()
    Cancelled = True
    PastedText = ""
End Sub

Private Sub btnImport_Click()
    PastedText = Me.txtPaste.Text
    Cancelled = False
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Cancelled = True
    Me.Hide
End Sub
'''


def load_bas_code(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def ensure_frm_pdf_paste(vb_proj) -> None:
    for comp in list(vb_proj.VBComponents):
        if comp.Name == "frmPdfPaste":
            return

    uf = vb_proj.VBComponents.Add(VBEXT_CT_MSFORM)
    uf.Name = "frmPdfPaste"
    uf.Properties("Caption").Value = "Quick Paste e-GP Opening Report"
    uf.Properties("Width").Value = 460
    uf.Properties("Height").Value = 320
    uf.Properties("BackColor").Value = 0xF8FAFC  # Light slate

    designer = uf.Designer
    lbl = designer.Controls.Add("Forms.Label.1", "lblInfo", True)
    lbl.Caption = "Python was not detected. Paste e-GP Opening Report text below (Ctrl+A then Ctrl+C in PDF, Ctrl+V here):"
    lbl.Left = 14
    lbl.Top = 10
    lbl.Width = 424
    lbl.Height = 28
    lbl.WordWrap = True
    lbl.BackStyle = 0

    tb = designer.Controls.Add("Forms.TextBox.1", "txtPaste", True)
    tb.Left = 14
    tb.Top = 42
    tb.Width = 424
    tb.Height = 200
    tb.MultiLine = True
    tb.EnterKeyBehavior = True
    tb.ScrollBars = 2  # fmScrollBarsVertical

    btn_ok = designer.Controls.Add("Forms.CommandButton.1", "btnImport", True)
    btn_ok.Caption = "Import"
    btn_ok.Left = 266
    btn_ok.Top = 252
    btn_ok.Width = 84
    btn_ok.Height = 26
    btn_ok.Default = True

    btn_cancel = designer.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    btn_cancel.Caption = "Cancel"
    btn_cancel.Left = 354
    btn_cancel.Top = 252
    btn_cancel.Width = 84
    btn_cancel.Height = 26
    btn_cancel.Cancel = True

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(FRM_CODE)


def main() -> None:
    bas_code = load_bas_code(BAS_PATH)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)
        vb_proj = wb.VBProject

        ensure_frm_pdf_paste(vb_proj)

        comp = vb_proj.VBComponents("modBuildX_OTM")
        cm = comp.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(bas_code)
        print(f"Updated modBuildX_OTM ({cm.CountOfLines} lines) and frmPdfPaste.")

        ws_data = wb.Worksheets("Data Sheet")
        ws_data.Visible = XL_SHEET_VISIBLE

        # Snapshot pre-test Data Sheet values and headers so Master state remains clean
        snap_c3 = ws_data.Range("C3").Value
        snap_c4 = ws_data.Range("C4").Value
        snap_b_e = ws_data.Range("B11:E260").Value
        hdr_before = (
            ws_data.Range("A1").Value,
            ws_data.Range("A3").Value,
            ws_data.Range("A4").Value,
            tuple(ws_data.Range("A10:G10").Value[0]),
        )

        # Live test against opening dumki.pdf
        t0 = time.perf_counter()
        res = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ImportOpeningPDFCore", TEST_PDF, True)
        dt = time.perf_counter() - t0
        print(f"ImportOpeningPDFCore result ({dt:.3f}s): {res}")

        hdr_after = (
            ws_data.Range("A1").Value,
            ws_data.Range("A3").Value,
            ws_data.Range("A4").Value,
            tuple(ws_data.Range("A10:G10").Value[0]),
        )
        if hdr_before != hdr_after:
            raise RuntimeError(f"Headers changed! before={hdr_before}, after={hdr_after}")
        print("Headers intact:", hdr_after)

        tid = ws_data.Range("C3").Value
        wdesc = ws_data.Range("C4").Value
        print(f"Data Sheet C3 (Tender ID): {tid}")
        print(f"Data Sheet C4 (Work Desc): {wdesc}")

        rows = []
        for r in range(11, 261):
            nm = ws_data.Cells(r, 2).Value
            am = ws_data.Cells(r, 3).Value
            st = ws_data.Cells(r, 5).Value
            if nm is None and am is None:
                break
            rows.append((r, nm, am, st))
            print(f"  Row {r}: {nm} | {am} | {st}")

        if str(tid) != "1360863":
            raise RuntimeError(f"Expected Tender ID 1360863, got {tid}")
        if len(rows) != 13:
            raise RuntimeError(f"Expected 13 bidders, got {len(rows)}")

        # Restore pre-test Data Sheet snapshot
        if ws_data.ProtectContents:
            ws_data.Unprotect("")
        ws_data.Range("C3").Value = snap_c3
        ws_data.Range("C4").Value = snap_c4
        ws_data.Range("B11:E260").Value = snap_b_e
        ws_data.Protect("", True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # Restore clean Master state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Data Sheet").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print(
            "Master state saved:",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
            f"DataSheet={wb.Worksheets('Data Sheet').Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
            f"Tabs={win.DisplayWorkbookTabs}",
            f"Headings={win.DisplayHeadings}",
        )
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
