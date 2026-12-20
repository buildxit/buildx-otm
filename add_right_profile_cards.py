"""
Places a large BuildX Logo + Executive DEVELOPER PROFILE Card (matching About Us)
on the open right side of Dashboard, Data Sheet, and Saved Tenders in
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm, with PrintObject=False on every element
and mandatory backup to Backups/BuildX_OTM_PRO_v3.3_RightProfile_Backup_2026-12-07.xlsm.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.3_RightProfile_Backup_2026-12-07.xlsm"

LOGO_PATH = Path("buildx_logo.png")
PHOTO_PATH = Path("developer_photo.jpeg")
ICON_WA = Path("icon_whatsapp.png")
ICON_FB = Path("icon_facebook.png")
ICON_EM = Path("icon_email.png")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def make_non_printing(shp):
    shp.Placement = 3  # xlFreeFloating
    try:
        shp.DrawingObject.PrintObject = False
    except Exception:
        pass


def build_right_profile_block(ws, prefix: str, block_left: float, logo_top: float, card_top: float):
    """Render Large Logo + DEVELOPER PROFILE Card at exact coordinates."""
    # Remove any old brand/profile shapes on this sheet
    for shp in list(ws.Shapes):
        if shp.Name in ("cardBrand_Dash", "picBrandLogo_Dash") or shp.Name.startswith(
            (f"picLogo_{prefix}", f"cardProf_{prefix}", f"hdrProf_{prefix}", f"picDev_{prefix}",
             f"txtProf_{prefix}", f"txtBio_{prefix}", f"hdrCont_{prefix}", f"icoProf_{prefix}")
        ):
            shp.Delete()

    card_w = 340.0
    card_h = 228.0

    # 1. Prominent / Large BuildX Logo on top (centered over card_w)
    if LOGO_PATH.exists():
        pic_logo = ws.Shapes.AddPicture(
            str(LOGO_PATH.resolve()), False, True, block_left, logo_top, -1, -1
        )
        pic_logo.Name = f"picLogo_{prefix}"
        pic_logo.LockAspectRatio = -1
        pic_logo.Height = 68.0
        pic_logo.Left = block_left + (card_w - pic_logo.Width) / 2.0
        make_non_printing(pic_logo)

    # 2. Outer Card Container (#FFFFFF, #E2E8F0 border, soft shadow)
    card = ws.Shapes.AddShape(5, block_left, card_top, card_w, card_h)
    card.Name = f"cardProf_{prefix}"
    try:
        card.Adjustments(1, 0.04)
    except Exception:
        try:
            card.Adjustments.Item[1] = 0.04
        except Exception:
            pass
    card.Fill.Visible = True
    card.Fill.Solid()
    card.Fill.ForeColor.RGB = rgb_to_bgr("FFFFFF")
    card.Line.Visible = True
    card.Line.ForeColor.RGB = rgb_to_bgr("E2E8F0")
    card.Line.Weight = 1
    card.Shadow.Visible = -1
    card.Shadow.Type = 21
    card.Shadow.Transparency = 0.88
    card.Shadow.Blur = 5.0
    card.Shadow.OffsetX = 0
    card.Shadow.OffsetY = 2.0
    make_non_printing(card)

    # 3. Top Header Strip: DEVELOPER PROFILE
    hdr = ws.Shapes.AddShape(1, block_left + 1.0, card_top + 1.0, card_w - 2.0, 22.0)
    hdr.Name = f"hdrProf_{prefix}"
    hdr.Fill.Visible = True
    hdr.Fill.Solid()
    hdr.Fill.ForeColor.RGB = rgb_to_bgr("F1F5F9")
    hdr.Line.Visible = False
    tf_h = hdr.TextFrame2
    tf_h.MarginLeft = 10
    tf_h.MarginTop = 0
    tf_h.MarginBottom = 0
    tf_h.VerticalAnchor = 3
    tf_h.TextRange.Text = "DEVELOPER PROFILE"
    tf_h.TextRange.Font.Name = "Segoe UI"
    tf_h.TextRange.Font.Size = 9.0
    tf_h.TextRange.Font.Bold = -1
    tf_h.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr("0F172A")
    make_non_printing(hdr)

    # 4. Developer Photo (left side of profile body)
    if PHOTO_PATH.exists():
        pic_dev = ws.Shapes.AddPicture(
            str(PHOTO_PATH.resolve()), False, True, block_left + 12.0, card_top + 30.0, -1, -1
        )
        pic_dev.Name = f"picDev_{prefix}"
        pic_dev.LockAspectRatio = -1
        pic_dev.Height = 86.0
        pic_dev.Line.Visible = True
        pic_dev.Line.ForeColor.RGB = rgb_to_bgr("CBD5E1")
        pic_dev.Line.Weight = 1
        make_non_printing(pic_dev)

    # 5. Profile Details (right side of photo)
    det = ws.Shapes.AddShape(1, block_left + 96.0, card_top + 28.0, card_w - 106.0, 92.0)
    det.Name = f"txtProf_{prefix}"
    det.Fill.Visible = False
    det.Line.Visible = False
    tf_d = det.TextFrame2
    tf_d.MarginLeft = 2
    tf_d.MarginRight = 2
    tf_d.MarginTop = 2
    tf_d.MarginBottom = 2
    tf_d.WordWrap = -1
    tf_d.VerticalAnchor = 1

    det_lines = [
        ("Mohammad Sohel Rana", 11.5, True, "0F172A"),
        ("Managing Director | Lead Architect & Developer", 8.5, True, "FF5507"),
        ("BuildX Engineering Ltd.", 9.5, True, "1E293B"),
        ("Address: Choto Chowrasta, Patuakhali Sadar.", 8.5, False, "475569"),
        ("Contact: 01711-370852", 9.0, True, "0F172A"),
    ]
    tf_d.TextRange.Text = "\r".join(t for t, _, _, _ in det_lines)
    pos = 1
    for txt, sz, is_b, col_h in det_lines:
        ln = tf_d.TextRange.GetCharacters(pos, len(txt))
        ln.Font.Name = "Segoe UI"
        ln.Font.Size = sz
        ln.Font.Bold = -1 if is_b else 0
        ln.Font.Fill.ForeColor.RGB = rgb_to_bgr(col_h)
        ln.ParagraphFormat.Alignment = 1
        pos += len(txt) + 1
    make_non_printing(det)

    # 6. Tagline (italic below photo & details)
    bio = ws.Shapes.AddShape(1, block_left + 10.0, card_top + 122.0, card_w - 20.0, 24.0)
    bio.Name = f"txtBio_{prefix}"
    bio.Fill.Visible = False
    bio.Line.Visible = False
    tf_b = bio.TextFrame2
    tf_b.MarginLeft = 2
    tf_b.MarginTop = 0
    tf_b.MarginBottom = 0
    tf_b.WordWrap = -1
    tf_b.VerticalAnchor = 3
    tf_b.TextRange.Text = "Automated engineering, e-GP procurement & enterprise software solutions."
    tf_b.TextRange.Font.Name = "Segoe UI"
    tf_b.TextRange.Font.Size = 8.0
    tf_b.TextRange.Font.Italic = -1
    tf_b.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr("475569")
    make_non_printing(bio)

    # 7. Bottom Strip: DIRECT CONTACT
    chdr = ws.Shapes.AddShape(1, block_left + 1.0, card_top + 152.0, card_w - 2.0, 20.0)
    chdr.Name = f"hdrCont_{prefix}"
    chdr.Fill.Visible = True
    chdr.Fill.Solid()
    chdr.Fill.ForeColor.RGB = rgb_to_bgr("F1F5F9")
    chdr.Line.Visible = False
    tf_c = chdr.TextFrame2
    tf_c.MarginLeft = 10
    tf_c.MarginTop = 0
    chdr.TextFrame2.MarginBottom = 0
    tf_c.VerticalAnchor = 3
    tf_c.TextRange.Text = "DIRECT CONTACT"
    tf_c.TextRange.Font.Name = "Segoe UI"
    tf_c.TextRange.Font.Size = 8.5
    tf_c.TextRange.Font.Bold = -1
    tf_c.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr("0F172A")
    make_non_printing(chdr)

    # 8. 3 Clickable Circular Brand Icons
    icons_spec = [
        ("WhatsApp", ICON_WA, "https://wa.me/8801711370852", "Chat on WhatsApp: 01711-370852"),
        ("Facebook", ICON_FB, "https://www.facebook.com/sohelbd.ptk", "Visit Facebook: facebook.com/sohelbd.ptk"),
        ("Email", ICON_EM, "mailto:hmsiohlbd@gmail.com", "Send Email: hmsiohlbd@gmail.com"),
    ]
    ico_top = card_top + 182.0
    for idx, (tag, ipath, url, tip) in enumerate(icons_spec):
        if ipath.exists():
            ix = block_left + 12.0 + idx * 40.0
            ico = ws.Shapes.AddPicture(str(ipath.resolve()), False, True, ix, ico_top, 26.0, 26.0)
            ico.Name = f"icoProf_{prefix}_{tag}"
            ico.LockAspectRatio = -1
            make_non_printing(ico)
            ws.Hyperlinks.Add(Anchor=ico, Address=url, ScreenTip=tip)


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

        placements = [
            ("Dashboard", "Dash", 721.8, 80.0, 158.0, False),
            ("Data Sheet", "Data", 948.0, 124.0, 202.0, True),
            ("Saved Tenders", "Dir", 830.0, 50.0, 128.0, True),
        ]

        updated_sheets = []
        skipped_sheets = []
        for sname, prefix, blk_left, l_top, c_top, allow_f in placements:
            ws = wb.Worksheets(sname)
            ws.Visible = -1
            if ws.ProtectContents:
                try:
                    ws.Unprotect("")
                except Exception:
                    skipped_sheets.append(sname)
                    continue
            build_right_profile_block(ws, prefix, blk_left, l_top, c_top)
            ws.Protect(
                Password="", DrawingObjects=True, Contents=True, Scenarios=True,
                AllowFiltering=allow_f, AllowSorting=False,
            )
            updated_sheets.append(sname)

        # Restore clean Master state
        wb.Worksheets("Activation").Activate()
        wb.Worksheets("Activation").Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        # Verification
        assert BACKUP_FILE.exists()
        for sname, prefix, _, _, _, _ in placements:
            if sname not in updated_sheets:
                continue
            ws_c = wb.Worksheets(sname)
            assert ws_c.Shapes(f"picLogo_{prefix}").DrawingObject.PrintObject is False
            assert ws_c.Shapes(f"cardProf_{prefix}").DrawingObject.PrintObject is False
            assert ws_c.Shapes(f"picDev_{prefix}").DrawingObject.PrintObject is False
            icos = [s for s in ws_c.Shapes if s.Name.startswith(f"icoProf_{prefix}_")]
            assert len(icos) == 3

        assert wb.Worksheets("Dashboard").PageSetup.PrintArea == "$A$1:$H$42"
        assert wb.Worksheets("Data Sheet").PageSetup.PrintArea == "$A$1:$L$261"
        print(f"[VERIFY] Updated: {updated_sheets} | Skipped (password-protected): {skipped_sheets}")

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
