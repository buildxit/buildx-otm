import os
import winreg
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_PATH = os.path.join(PROJECT_DIR, "modBuildX_License.bas")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2


def load_bas_code(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def clear_reg_license() -> None:
    sub = r"Software\VB and VBA Program Settings\BuildX_OTM_Pro\License"
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
    except FileNotFoundError:
        pass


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
        cm = wb.VBProject.VBComponents("modBuildX_License").CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(bas_code)
        print(f"Updated modBuildX_License ({cm.CountOfLines} lines)")

        ws_lic = wb.Worksheets("LicenseData")
        ws_data = wb.Worksheets("Data Sheet")
        ws_act = wb.Worksheets("Activation")

        dev_id = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!GetDeviceID")
        test_key = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ComputeActivationKey", dev_id, "20271231", 1)
        other_key = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ComputeActivationKey", "OTHER-PC-9999", "20271231", 1)
        print(f"DeviceID={dev_id}, S01Key={test_key}, OtherPcMatches={test_key == other_key}")
        if test_key == other_key:
            raise RuntimeError("Key did not bind to Device ID!")

        # Simulate activated state on this PC, then LockSheetsOnClose -> CheckLicenseOnOpen
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B1").Value = dev_id
        ws_lic.Range("B2").Value = test_key
        ws_lic.Range("B3").Value = "20271231"
        ws_lic.Range("B4").Value = "20261207"
        ws_lic.Range("B12").Value = 1
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # Simulate closing (hides Data Sheet) then re-opening (CheckLicenseOnOpen)
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!LockSheetsOnClose")
        print(f"After LockSheetsOnClose: DataSheet.Visible={ws_data.Visible}")
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!CheckLicenseOnOpen")
        print(f"After CheckLicenseOnOpen (same PC): DataSheet.Visible={ws_data.Visible}")
        if ws_data.Visible != XL_SHEET_VISIBLE:
            raise RuntimeError("Same-PC CheckLicenseOnOpen did NOT unlock Data Sheet!")

        # Reset LicenseData & Registry to clean Master state
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B1:B5").ClearContents
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN
        clear_reg_license()

        # Restore Master UI state
        if ws_act.ProtectContents:
            ws_act.Unprotect(SHEET_PW)
        ws_act.Range("C10").ClearContents
        ws_act.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        ws_act.Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        ws_act.Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        excel.CalculateFull()
        wb.Save()
        print(
            "Clean Master state saved:",
            f"B10={ws_lic.Range('B10').Value!r}",
            f"B12={ws_lic.Range('B12').Value!r}",
            f"B13={ws_lic.Range('B13').Value!r}",
            f"Activation={ws_act.Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
            f"DataSheet={ws_data.Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
            f"LicenseData={ws_lic.Visible}",
        )
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
