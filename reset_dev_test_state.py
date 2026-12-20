"""
Resets local test trial/license state on the developer PC for
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm:
1. Backs up to Backups/BuildX_OTM_PRO_v3.3_DevReset_Backup_2026-12-07.xlsm
2. Clears test Registry entries under HKCU\Software\VB and VBA Program Settings\BuildX_OTM_Pro\License
   and HKCU\Software\BuildX\OTM_PRO
3. Resets LicenseData!B1:B5="", B10="buildx", B11="1234", B12=0, B13=0, B14=""
   and saves in clean Master state.
"""

import shutil
import winreg
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_DevReset_Backup_2026-12-07.xlsm"


def delete_reg_values(subkey_path: str, names: list[str]):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, subkey_path, 0, winreg.KEY_ALL_ACCESS) as k:
            for name in names:
                try:
                    winreg.DeleteValue(k, name)
                    print(f"[REG] Deleted HKCU\\{subkey_path}\\{name}")
                except FileNotFoundError:
                    pass
    except FileNotFoundError:
        print(f"[REG] Key not present (clean): HKCU\\{subkey_path}")


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if not BACKUP_FILE.exists():
        shutil.copy2(PRO_XLSM, BACKUP_FILE)
        print(f"[STEP 1] Backup saved: {BACKUP_FILE}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_FILE}")

    # Clear Registry test state
    delete_reg_values(
        r"Software\VB and VBA Program Settings\BuildX_OTM_Pro\License",
        ["TrialStart", "TrialExpiry", "LastDate", "ActiveKeySeq"],
    )
    delete_reg_values(
        r"Software\BuildX\OTM_PRO",
        ["Username", "UsernameChangedFlag", "BoundDeviceID"],
    )

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            try:
                ws_lic.Unprotect("")
            except Exception:
                pass

        ws_lic.Range("B1:B5").Value = ""
        ws_lic.Range("B10:B11").NumberFormat = "@"
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14").Value = ""

        # Clean Master state
        ws_act = wb.Worksheets("Activation")
        ws_act.Activate()
        ws_act.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        assert BACKUP_FILE.exists()
        assert ws_lic.Range("B1").Value is None
        assert ws_lic.Range("B5").Value is None
        assert ws_lic.Range("B10").Value == "buildx"
        assert str(ws_lic.Range("B11").Value) == "1234"
        assert ws_lic.Range("B12").Value == 0
        assert ws_lic.Range("B13").Value == 0
        print("[VERIFY] Local test trial/license state reset cleanly in Registry & LicenseData; Master state saved.")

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
