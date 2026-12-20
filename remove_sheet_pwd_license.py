"""
Removes sheet-protection passwords on Activation and LicenseData while keeping
passwordless protection + UserInterfaceOnly:=True active, updates modBuildX_License.bas,
ensures Activation!C10 is unlocked, and saves BuildX_OTM_Tender_Evaluation_PRO_250.xlsm
in clean Master state.
"""

import shutil
from pathlib import Path
import openpyxl
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_NoSheetPwd_Backup_2026-12-07.xlsm"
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
        assert vb_proj.Protection == 0, "VBAProject must be unlocked!"

        # 1. Re-import modBuildX_License in-place
        cm = vb_proj.VBComponents("modBuildX_License").CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        lines = [
            ln for ln in LIC_BAS.read_text(encoding="utf-8").splitlines()
            if not ln.startswith("Attribute VB_Name")
        ]
        cm.AddFromString("\n".join(lines))

        # 2. Passwordless protect Activation & LicenseData with UserInterfaceOnly=True
        ws_act = wb.Worksheets("Activation")
        ws_lic = wb.Worksheets("LicenseData")

        for ws in (ws_act, ws_lic):
            if ws.ProtectContents:
                ws.Unprotect()

        ws_act.Range("C10").Locked = False

        for ws in (ws_act, ws_lic):
            ws.Protect(
                DrawingObjects=True,
                Contents=True,
                Scenarios=True,
                UserInterfaceOnly=True,
                AllowFormattingCells=False,
                AllowFiltering=False,
                AllowSorting=False,
            )

        # 3. Clean Master state
        ws_act.Activate()
        ws_act.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()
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

    # 4. Verify via openpyxl (hashValue is None, sheet=True, C10 unlocked)
    wb_chk = openpyxl.load_workbook(PRO_XLSM, keep_vba=True)
    for sname in ("Activation", "LicenseData"):
        p = wb_chk[sname].protection
        assert p.sheet is True, f"{sname} protection not enabled!"
        assert p.hashValue is None, f"{sname} still has password hash!"
    assert wb_chk["Activation"]["C10"].protection.locked is False, "Activation!C10 should be unlocked!"
    assert BACKUP_FILE.exists()
    print("[VERIFY] Activation & LicenseData protected with NO password (hashValue=None), C10 unlocked, Master state verified.")


if __name__ == "__main__":
    main()
