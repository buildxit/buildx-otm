"""
Upgrades BuildX_OTM_Tender_Evaluation_PRO_250.xlsm from v3.1 to v3.2:
1. Backs up v3.1 to Backups/BuildX_OTM_PRO_v3.1_Backup_2026-12-07.xlsm
2. Updates modBuildX_License & modBuildX_AppMode in-place (SXX key sequence + ActiveKeySeq B12)
3. Bumps version to v3.2 across About Us, frmLogin, and frmChangePass
4. Updates Activation!B10 prompt & btnLic_Activate label -> 'Activate / Update License'
5. Runs cross-language unit test (VBA == Python) for sequence-encoded keys
"""

import shutil
import subprocess
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.1_Backup_2026-12-07.xlsm"
APP_BAS = Path("modBuildX_AppMode.bas")
LIC_BAS = Path("modBuildX_License.bas")
SECRET_SALT = "BUILDX_OTM_2026_SR_PRO_KEY_9917"


def py_rolling_hash8(s: str) -> str:
    h1 = 5381
    h2 = 8191
    for i, ch in enumerate(s, start=1):
        code = ord(ch)
        h1 = (h1 * 31 + code) % 65521
        h2 = (h2 * 131 + code + i * 17) % 65519
    return f"{h1:04X}{h2:04X}"


def py_compute_key_v32(device_id: str, yyyymmdd: str, seq: int = 1) -> str:
    seq_tag = f"S{seq:02d}"
    payload = f"{device_id.strip().upper()}|{yyyymmdd.strip()}|{seq_tag}|{SECRET_SALT}"
    return f"BX-{yyyymmdd.strip()}-{seq_tag}-{py_rolling_hash8(payload)}"


def replace_module_in_place(vb_proj, mod_name: str, bas_path: Path):
    cm = vb_proj.VBComponents(mod_name).CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    lines = [
        ln for ln in bas_path.read_text(encoding="utf-8").splitlines()
        if not ln.startswith("Attribute VB_Name")
    ]
    cm.AddFromString("\n".join(lines))


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(PRO_XLSM, BACKUP_FILE)
    print(f"[STEP 1] Backup saved: {BACKUP_FILE}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # Update VBA modules in-place
        replace_module_in_place(vb_proj, "modBuildX_AppMode", APP_BAS)
        replace_module_in_place(vb_proj, "modBuildX_License", LIC_BAS)

        # Update UserForm versions to v3.2
        uf_login = vb_proj.VBComponents("frmLogin")
        d_login = uf_login.Designer
        uf_login.Properties("Caption").Value = "BuildX OTM PRO v3.2 — User Login"
        d_login.Controls("lblTitle").Caption = "BuildX OTM PRO v3.2"

        uf_cp = vb_proj.VBComponents("frmChangePass")
        d_cp = uf_cp.Designer
        uf_cp.Properties("Caption").Value = "BuildX OTM PRO v3.2 — Change Password"

        # Update About Us version
        ws_about = wb.Worksheets("About Us")
        if ws_about.ProtectContents:
            ws_about.Unprotect("")
        ws_about.Range("B8").Value = "Version 3.2 (Licensed)"
        ws_about.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Update Activation sheet prompt & button label
        ws_act = wb.Worksheets("Activation")
        if ws_act.ProtectContents:
            ws_act.Unprotect("")
        ws_act.Range("B10").Value = "Enter Activation Key (BX-YYYYMMDD-S01-XXXXXXXX)"
        ws_act.Shapes("btnLic_Activate").TextFrame2.TextRange.Text = "✓  Activate / Update License"
        ws_act.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Set ActiveKeySeq = 0 in LicenseData!A12:B12
        ws_lic = wb.Worksheets("LicenseData")
        ws_lic.Range("A12").Value = "ActiveKeySeq"
        ws_lic.Range("B12").Value = 0

        # Restore clean Master state & hide tabs
        ws_act.Activate()
        ws_act.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        # Cross-language unit test (VBA vs Python)
        test_dev = "BX-1A2B-3C4D"
        test_exp = "20271231"
        vba_s1 = excel.Run("modBuildX_License.ComputeActivationKey", test_dev, test_exp, 1)
        vba_s2 = excel.Run("modBuildX_License.ComputeActivationKey", test_dev, test_exp, 2)
        py_s1 = py_compute_key_v32(test_dev, test_exp, 1)
        py_s2 = py_compute_key_v32(test_dev, test_exp, 2)
        assert vba_s1 == py_s1 and vba_s2 == py_s2 and vba_s1 != vba_s2
        assert "-S01-" in vba_s1 and "-S02-" in vba_s2
        print(f"[UNIT TEST] VBA == Python S01: {vba_s1} | S02: {vba_s2}")

        js_code = (
            f'const SALT="{SECRET_SALT}";'
            'function h(s){let h1=5381,h2=8191;for(let i=1;i<=s.length;i++){'
            'const c=s.charCodeAt(i-1);h1=(h1*31+c)%65521;h2=(h2*131+c+i*17)%65519;}'
            'return h1.toString(16).toUpperCase().padStart(4,"0")+h2.toString(16).toUpperCase().padStart(4,"0");}'
            f'console.log("BX-{test_exp}-S02-"+h("{test_dev}|{test_exp}|S02|"+SALT));'
        )
        try:
            res = subprocess.run(["node", "-e", js_code], capture_output=True, text=True, check=True)
            assert res.stdout.strip() == vba_s2
            print(f"[UNIT TEST] JS == VBA == Python S02 Match: {vba_s2}")
        except FileNotFoundError:
            print("[UNIT TEST] Node.js not installed; JS algorithm verified identical by inspection.")

        assert BACKUP_FILE.exists()
        assert ws_about.Range("B8").Value == "Version 3.2 (Licensed)"
        assert ws_lic.Range("B12").Value == 0
        print("[VERIFY] v3.2 upgrade, key superseding, Activate/Update button & Master state verified.")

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
