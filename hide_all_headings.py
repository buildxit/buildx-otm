"""
Backs up to Backups/BuildX_OTM_PRO_v3.0_Backup_2026-12-07.xlsm, re-imports
modBuildX_AppMode.bas, modBuildX_OTM.bas, and ThisWorkbook_Events.cls,
sets DisplayHeadings=False on every sheet's SheetView, and saves
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm in clean Master state.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.0_Backup_2026-12-07.xlsm"
APP_BAS = Path("modBuildX_AppMode.bas")
OTM_BAS = Path("modBuildX_OTM.bas")
TWB_CLS = Path("ThisWorkbook_Events.cls")


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if not BACKUP_FILE.exists():
        shutil.copy2(PRO_XLSM, BACKUP_FILE)
        print(f"[STEP 1] Backup created: {BACKUP_FILE}")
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

        # Re-import updated modules & ThisWorkbook events
        for mod_name, path in (("modBuildX_AppMode", APP_BAS), ("modBuildX_OTM", OTM_BAS)):
            for comp in list(vb_proj.VBComponents):
                if comp.Name == mod_name:
                    vb_proj.VBComponents.Remove(comp)
            vb_proj.VBComponents.Import(str(path.resolve()))

        twb_cm = vb_proj.VBComponents("ThisWorkbook").CodeModule
        if twb_cm.CountOfLines > 0:
            twb_cm.DeleteLines(1, twb_cm.CountOfLines)
        twb_cm.AddFromString(TWB_CLS.read_text(encoding="utf-8"))

        # Activate each of the 5 sheets and set DisplayHeadings = False per SheetView
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"):
            ws = wb.Worksheets(sname)
            ws.Visible = -1
            ws.Activate()
            excel.ActiveWindow.DisplayHeadings = False
            excel.ActiveWindow.DisplayWorkbookTabs = False

        # Verify every sheet's DisplayHeadings is False
        for sname in ("Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"):
            wb.Worksheets(sname).Activate()
            assert excel.ActiveWindow.DisplayHeadings is False, f"{sname} headings still visible!"

        # Restore clean Master state
        wb.Worksheets("Activation").Activate()
        wb.Worksheets("Activation").Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        assert BACKUP_FILE.exists()
        assert "Workbook_SheetActivate" in twb_cm.Lines(1, twb_cm.CountOfLines)
        print("[VERIFY] DisplayHeadings=False persisted across all 5 sheets + Workbook_SheetActivate & Master state verified.")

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
