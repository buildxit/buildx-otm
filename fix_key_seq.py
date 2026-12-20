"""
Backs up BuildX_OTM_Tender_Evaluation_PRO_250.xlsm to
Backups/BuildX_OTM_PRO_v3.3_KeySeqFix_Backup_2026-12-07.xlsm, resets
LicenseData!B1:B5="" and B12=0 (ActiveKeySeq), resets Registry ActiveKeySeq=0,
and injects updated modBuildX_License.bas if VBAProject is unlocked.
"""

import shutil
import winreg
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_KeySeqFix_Backup_2026-12-07.xlsm"
LIC_BAS = Path("modBuildX_License.bas")


def reset_registry_seq():
    reg_path = r"Software\VB and VBA Program Settings\BuildX_OTM_Pro\License"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path, 0, winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, "ActiveKeySeq", 0, winreg.REG_SZ, "0")
            print("[REG] Reset HKCU\\...\\BuildX_OTM_Pro\\License\\ActiveKeySeq = '0'")
    except FileNotFoundError:
        print("[REG] No existing BuildX_OTM_Pro\\License registry key; clean.")


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if not BACKUP_FILE.exists():
        shutil.copy2(PRO_XLSM, BACKUP_FILE)
        print(f"[STEP 1] Backup saved: {BACKUP_FILE}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_FILE}")

    reset_registry_seq()

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))

        # Reset LicenseData B1:B5 and B12=0
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            try:
                ws_lic.Unprotect("")
            except Exception:
                pass
        ws_lic.Range("B1:B5").Value = ""
        ws_lic.Range("B12").Value = 0

        # Inject modBuildX_License.bas only if VBAProject is unlocked
        vba_injected = False
        if wb.VBProject.Protection == 0:
            cm = wb.VBProject.VBComponents("modBuildX_License").CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            lines = [
                ln for ln in LIC_BAS.read_text(encoding="utf-8").splitlines()
                if not ln.startswith("Attribute VB_Name")
            ]
            cm.AddFromString("\n".join(lines))
            vba_injected = True
        else:
            print("[BLOCKED] VBAProject is password-protected (Protection=1); modBuildX_License.bas could not be injected.")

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
        assert ws_lic.Range("B12").Value == 0
        print(f"[VERIFY] LicenseData!B12=0, Registry ActiveKeySeq=0, Master state saved | VBA injected={vba_injected}")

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
