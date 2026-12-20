import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def load_bas_code(filename: str) -> str:
    path = os.path.join(PROJECT_DIR, filename)
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def unprotect_any(ws) -> None:
    if not ws.ProtectContents:
        return
    for pwd in ("", SHEET_PW):
        try:
            ws.Unprotect(pwd)
            if not ws.ProtectContents:
                return
        except Exception:
            pass
    raise RuntimeError(f"Could not unprotect sheet: {ws.Name}")


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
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

        for mod_name, fname in [
            ("modBuildX_License", "modBuildX_License.bas"),
            ("modBuildX_OTM", "modBuildX_OTM.bas"),
            ("modBuildX_PdfExport", "modBuildX_PdfExport.bas"),
        ]:
            cm = vb_proj.VBComponents(mod_name).CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(load_bas_code(fname))
            print(f"Updated {mod_name} ({cm.CountOfLines} lines)")

        sheet_names = ["Data Sheet", "Dashboard", "Saved Tenders", "Activation", "About Us", "LicenseData"]
        for name in sheet_names:
            ws = wb.Worksheets(name)
            unprotect_any(ws)
            allow_filter = (name == "Data Sheet")
            ws.Protect(
                Password=SHEET_PW,
                DrawingObjects=True,
                Contents=True,
                Scenarios=True,
                UserInterfaceOnly=True,
                AllowFiltering=allow_filter,
                AllowSorting=False,
            )
            if not ws.ProtectContents:
                raise RuntimeError(f"Failed to protect {name}")

        # Verify unlocked input cells remain editable
        ws_act = wb.Worksheets("Activation")
        ws_data = wb.Worksheets("Data Sheet")
        print(
            "Unlocked input check:",
            f"Activation!D14.Locked={ws_act.Range('D14').Locked}",
            f"DataSheet!C3.Locked={ws_data.Range('C3').Locked}",
            f"DataSheet!B11.Locked={ws_data.Range('B11').Locked}",
            f"DataSheet!C11.Locked={ws_data.Range('C11').Locked}",
            f"DataSheet!E11.Locked={ws_data.Range('E11').Locked}",
        )

        # Full recalc & error check
        excel.CalculateFull()
        errors = []
        errors.extend(scan_sheet_errors(ws_data, 260, 12))
        errors.extend(scan_sheet_errors(wb.Worksheets("Dashboard"), 42, 8))
        errors.extend(scan_sheet_errors(wb.Worksheets("Saved Tenders"), 110, 8))
        errors.extend(scan_sheet_errors(ws_act, 40, 10))
        errors.extend(scan_sheet_errors(wb.Worksheets("About Us"), 40, 12))
        errors.extend(scan_sheet_errors(wb.Worksheets("LicenseData"), 25, 4))
        if errors:
            raise RuntimeError(f"Formula errors detected: {errors[:5]}")
        print("Formula error scan: 0 errors across all 6 sheets.")

        # Set Master visibility & App Mode
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Data Sheet").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("LicenseData").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        prot_summary = {n: wb.Worksheets(n).ProtectContents for n in sheet_names}
        print("All sheets protected with S@3700:", prot_summary)
        print(
            "Master state:",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
            f"DataSheet={wb.Worksheets('Data Sheet').Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
            f"LicenseData={wb.Worksheets('LicenseData').Visible}",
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
