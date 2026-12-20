import os
import shutil
import tempfile
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = os.path.join(PROJECT_DIR, "Backups")
BACKUP_PATH = os.path.join(BACKUP_DIR, "BuildX_OTM_PRO_v3.3_PdfFilename_Backup_2026-12-07.xlsm")
BAS_PATH = os.path.join(PROJECT_DIR, "modBuildX_PdfExport.bas")

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1


def load_bas_code(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    filtered = [line for line in lines if not line.strip().startswith("Attribute VB_Name")]
    return "".join(filtered)


def main() -> None:
    os.makedirs(BACKUP_DIR, exist_ok=True)
    shutil.copy2(XLSM_PATH, BACKUP_PATH)
    print(f"Backup created: {BACKUP_PATH} (exists={os.path.exists(BACKUP_PATH)}, size={os.path.getsize(BACKUP_PATH)})")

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
        comp = vb_proj.VBComponents("modBuildX_PdfExport")
        cm = comp.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(bas_code)

        updated_code = cm.Lines(1, cm.CountOfLines)
        has_dash_name = '"\Tender Evaluation sheet "' in updated_code and '"\Tender Evaluation sheet.pdf"' in updated_code
        has_data_name = '"\Tender Evaluation data sheet "' in updated_code and '"\Tender Evaluation data sheet.pdf"' in updated_code
        print(f"VBA modBuildX_PdfExport updated: lines={cm.CountOfLines}, has_dash_name={has_dash_name}, has_data_name={has_data_name}")
        if not (has_dash_name and has_data_name):
            raise RuntimeError("Expected default PDF filenames were not found in modBuildX_PdfExport!")

        # Test live ExportAsFixedFormat to temp directory (<300 KB check)
        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_dash.Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VISIBLE

        with tempfile.TemporaryDirectory() as tmpdir:
            dash_pdf = os.path.join(tmpdir, "Tender Evaluation sheet.pdf")
            data_pdf = os.path.join(tmpdir, "Tender Evaluation data sheet.pdf")

            ws_dash.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=dash_pdf,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )
            ws_data.ExportAsFixedFormat(
                Type=XL_TYPE_PDF,
                Filename=data_pdf,
                Quality=XL_QUALITY_MINIMUM,
                IncludeDocProperties=False,
                IgnorePrintAreas=False,
                OpenAfterPublish=False,
            )

            dash_kb = os.path.getsize(dash_pdf) / 1024.0
            data_kb = os.path.getsize(data_pdf) / 1024.0
            print(f"PDF export test: Dashboard={dash_kb:.1f} KB, Data Sheet={data_kb:.1f} KB")
            if dash_kb >= 300.0 or data_kb >= 300.0:
                raise RuntimeError(f"PDF exceeded 300 KB limit: Dashboard={dash_kb:.1f} KB, Data Sheet={data_kb:.1f} KB")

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
