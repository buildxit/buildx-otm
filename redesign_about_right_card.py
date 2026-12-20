"""
Redesigns ONLY the Right Card (DEVELOPER PROFILE, H3:K19) on the About Us sheet of
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm into a crisp Executive Business Card layout,
keeping the Left Card, top navigation bar, licensing, formulas, and all other sheets untouched.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
PHOTO_PATH = Path("developer_photo.jpeg")
ICON_WA = Path("icon_whatsapp.png")
ICON_FB = Path("icon_facebook.png")
ICON_EM = Path("icon_email.png")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def set_outer_border(rng, color_hex="E2E8F0", weight=2):
    rng.Borders.LineStyle = -4142
    for edge in (7, 8, 9, 10):
        rng.Borders(edge).LineStyle = 1
        rng.Borders(edge).Weight = weight
        rng.Borders(edge).Color = rgb_to_bgr(color_hex)


def redesign_right_card():
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        ws = wb.Worksheets("About Us")
        if ws.ProtectContents:
            ws.Unprotect("")

        # 1. Remove old developer photo, frame, and contact icons (keep nav & left logo)
        for shp in list(ws.Shapes):
            if shp.Name in ("frmDevPhoto",) or shp.Name.startswith("icoContact_"):
                shp.Delete()
            elif shp.Type == 13 and shp.Left >= ws.Range("H1").Left - 5:
                # Any picture inside Right Card area (photo or old icons)
                shp.Delete()

        # 2. Clear Right Card H3:K19 contents & merges cleanly
        right_card = ws.Range("H3:K19")
        for r in range(3, 20):
            rng_r = ws.Range(f"H{r}:K{r}")
            while rng_r.Hyperlinks.Count > 0:
                rng_r.Hyperlinks(1).Delete()
            rng_r.UnMerge()
        right_card.ClearContents()
        right_card.Interior.Color = rgb_to_bgr("FFFFFF")
        set_outer_border(right_card, "E2E8F0", 2)

        # 3. Header Row H3:K3 (100% visible, unobstructed)
        ws.Rows(3).RowHeight = 22
        hdr = ws.Range("H3:K3")
        hdr.Merge()
        hdr.Value = "DEVELOPER PROFILE"
        hdr.Font.Name = "Segoe UI"
        hdr.Font.Size = 9
        hdr.Font.Bold = True
        hdr.Font.Color = rgb_to_bgr("0F172A")
        hdr.Interior.Color = rgb_to_bgr("F1F5F9")
        hdr.HorizontalAlignment = -4131
        hdr.VerticalAlignment = -4108
        hdr.IndentLevel = 1

        # 4. Place developer_photo.jpeg strictly BELOW header row (Top = hdr.Top + hdr.Height + 10pt)
        ws.Rows(4).RowHeight = 24
        ws.Rows(5).RowHeight = 20
        ws.Rows(6).RowHeight = 20
        ws.Rows(7).RowHeight = 20
        ws.Rows(8).RowHeight = 22
        ws.Rows(9).RowHeight = 14

        photo_top = hdr.Top + hdr.Height + 10.0
        photo_left = right_card.Left + 12.0
        pic_dev = ws.Shapes.AddPicture(
            str(PHOTO_PATH.resolve()), False, True, photo_left, photo_top, -1, -1
        )
        pic_dev.Name = "picDevPhoto"
        pic_dev.LockAspectRatio = -1
        pic_dev.Height = 96.0
        pic_dev.Line.Visible = True
        pic_dev.Line.ForeColor.RGB = rgb_to_bgr("CBD5E1")
        pic_dev.Line.Weight = 1
        pic_dev.Placement = 3
        try:
            pic_dev.ControlFormat.PrintObject = False
        except Exception:
            pass

        # 5. Structured Executive Profile Details beside photo (Cols I:K, Rows 4-8)
        details = [
            (4, "Mohammad Sohel Rana", 13, True, False, "0F172A"),
            (5, "Managing Director | Lead Architect & Developer", 9.5, True, False, "FF5507"),
            (6, "BuildX Engineering Ltd.", 10, True, False, "1E293B"),
            (7, "Address: Choto Chowrasta, Patuakhali Sadar.", 9, False, False, "475569"),
            (8, "Contact: 01711-370852", 9.5, True, False, "0F172A"),
        ]
        for r, txt, sz, is_bold, is_italic, col_hex in details:
            rng = ws.Range(f"I{r}:K{r}")
            rng.Merge()
            rng.Value = txt
            rng.Font.Name = "Segoe UI"
            rng.Font.Size = sz
            rng.Font.Bold = is_bold
            rng.Font.Italic = is_italic
            rng.Font.Color = rgb_to_bgr(col_hex)
            rng.HorizontalAlignment = -4131
            rng.VerticalAlignment = -4108
            rng.IndentLevel = 1

        # 6. Short Bio (1 clean line below photo & details, Row 10)
        ws.Rows(10).RowHeight = 22
        bio = ws.Range("H10:K10")
        bio.Merge()
        bio.Value = "Automated engineering, e-GP procurement & enterprise software solutions."
        bio.Font.Name = "Segoe UI"
        bio.Font.Size = 8.5
        bio.Font.Italic = True
        bio.Font.Color = rgb_to_bgr("64748B")
        bio.HorizontalAlignment = -4131
        bio.VerticalAlignment = -4108
        bio.IndentLevel = 1
        bio.WrapText = True

        # 7. DIRECT CONTACT Subheader (Row 15) + 3 Side-by-Side Icons (H16:K18)
        c_hdr = ws.Range("H15:K15")
        c_hdr.Merge()
        c_hdr.Value = "DIRECT CONTACT"
        c_hdr.Font.Name = "Segoe UI"
        c_hdr.Font.Size = 9
        c_hdr.Font.Bold = True
        c_hdr.Font.Color = rgb_to_bgr("0F172A")
        c_hdr.Interior.Color = rgb_to_bgr("F1F5F9")
        c_hdr.HorizontalAlignment = -4131
        c_hdr.VerticalAlignment = -4108
        c_hdr.IndentLevel = 1

        contact_area = ws.Range("H16:K18")
        base_left = contact_area.Left + 10.0
        base_top = contact_area.Top + 10.0
        size = 26.0
        gap = 14.0

        icons_spec = [
            ("icoContact_WhatsApp", ICON_WA, "https://wa.me/8801711370852", "Chat on WhatsApp: 01711-370852"),
            ("icoContact_Facebook", ICON_FB, "https://www.facebook.com/sohelbd.ptk", "Visit Facebook: facebook.com/sohelbd.ptk"),
            ("icoContact_Email", ICON_EM, "mailto:hmsiohlbd@gmail.com", "Send Email: hmsiohlbd@gmail.com"),
        ]
        for idx, (shp_name, icon_path, url, tip) in enumerate(icons_spec):
            x = base_left + idx * (size + gap)
            pic = ws.Shapes.AddPicture(str(icon_path.resolve()), False, True, x, base_top, size, size)
            pic.Name = shp_name
            pic.LockAspectRatio = -1
            pic.Placement = 3
            try:
                pic.ControlFormat.PrintObject = False
            except Exception:
                pass
            ws.Hyperlinks.Add(Anchor=pic, Address=url, ScreenTip=tip)

        # Re-apply outer border after merges
        set_outer_border(right_card, "E2E8F0", 2)

        ws.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=False,
            AllowSorting=False,
        )
        wb.Save()

        # 8. Verification
        assert pic_dev.Top >= hdr.Top + hdr.Height + 9.5, "Photo overlaps header!"
        assert round(pic_dev.Height, 1) == 96.0
        assert ws.Range("H3").Value == "DEVELOPER PROFILE"
        assert ws.Range("I4").Value == "Mohammad Sohel Rana"
        assert ws.Range("I5").Value == "Managing Director | Lead Architect & Developer"
        assert ws.Range("I6").Value == "BuildX Engineering Ltd."
        assert ws.Range("I7").Value == "Address: Choto Chowrasta, Patuakhali Sadar."
        assert ws.Range("I8").Value == "Contact: 01711-370852"
        assert ws.Range("H16").Value is None and ws.Range("H16").Hyperlinks.Count == 0
        icons = [s for s in ws.Shapes if s.Name.startswith("icoContact_")]
        assert len(icons) == 3
        print("[VERIFY] Executive Business Card redesigned: photo strictly below header, all details & 3 icons verified.")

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
    redesign_right_card()
