"""
Backs up BuildX_OTM_Tender_Evaluation_PRO_250.xlsm to
Backups/BuildX_OTM_PRO_v3.3_ProtectFix_Backup_2026-12-07.xlsm, updates
modBuildX_License in-place with UserInterfaceOnly:=True and safe Activation/LicenseData
protection handling, and saves in clean Master state.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_ProtectFix_Backup_2026-12-07.xlsm"
LIC_BAS = Path("modBuildX_License.bas")


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if not BACKUP_FILE.exists():
        shutil.copy2(PRO_XLSM, BACKUP_FILE)
        print(f"[STEP 1] Backup saved: {BACKUP_FILE}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_FILE}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # Update modBuildX_License in-place
        cm = vb_proj.VBComponents("modBuildX_License").CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        lines = [
            ln for ln in LIC_BAS.read_text(encoding="utf-8").splitlines()
            if not ln.startswith("Attribute VB_Name")
        ]
        cm.AddFromString("\n".join(lines))

        # Protect LicenseData cleanly with UserInterfaceOnly=True
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            try:
                ws_lic.Unprotect("")
            except Exception:
                pass
        if not ws_lic.ProtectContents:
            ws_lic.Protect(
                Password="", DrawingObjects=True, Contents=True, Scenarios=True,
                UserInterfaceOnly=True, AllowFiltering=False, AllowSorting=False,
            )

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

        src = cm.Lines(1, cm.CountOfLines)
        assert "UserInterfaceOnly:=True" in src
        assert BACKUP_FILE.exists()
        print("[VERIFY] modBuildX_License updated with UserInterfaceOnly:=True + safe Activation/LicenseData handling.")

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
