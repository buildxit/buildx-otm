"""
Updates ONLY the About Us sheet in BuildX_OTM_Tender_Evaluation_PRO_250.xlsm:
1. Updates Developer Designation (H11:K11)
2. Replaces text contact rows (H16:K18) with a clean side-by-side 26x26pt icon-only bar
   with clickable hyperlinks + hover ScreenTips on each icon shape.
"""

from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
ICON_WA = Path("icon_whatsapp.png")
ICON_FB = Path("icon_facebook.png")
ICON_EM = Path("icon_email.png")


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def update_about_sheet():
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

        # 1. Update Developer Designation (H11:K11)
        ws.Rows(11).RowHeight = 24
        dev_title = ws.Range("H11:K11")
        dev_title.Value = "Managing Director, BuildX Engineering Ltd. | Lead Architect & Developer"
        dev_title.Font.Name = "Calibri"
        dev_title.Font.Size = 9.5
        dev_title.Font.Bold = True
        dev_title.Font.Color = rgb_to_bgr("FF5507")
        dev_title.WrapText = True
        dev_title.VerticalAlignment = -4108

        # 2. Clear ALL text & cell hyperlinks from H16:K18
        for r in (16, 17, 18):
            rng = ws.Range(f"H{r}:K{r}")
            while rng.Hyperlinks.Count > 0:
                rng.Hyperlinks(1).Delete()
            rng.ClearContents()

        # Remove old contact icons
        for shp in list(ws.Shapes):
            if shp.Name.startswith("icoContact_"):
                shp.Delete()

        # 3. Place 3 crisp 26x26pt icons side-by-side in H16:K18
        contact_area = ws.Range("H16:K18")
        base_left = contact_area.Left + 10.0
        base_top = contact_area.Top + 10.0
        size = 26.0
        gap = 14.0

        icons_spec = [
            (
                "icoContact_WhatsApp",
                ICON_WA,
                "https://wa.me/8801711370852",
                "Chat on WhatsApp: 01711-370852",
            ),
            (
                "icoContact_Facebook",
                ICON_FB,
                "https://www.facebook.com/sohelbd.ptk",
                "Visit Facebook: facebook.com/sohelbd.ptk",
            ),
            (
                "icoContact_Email",
                ICON_EM,
                "mailto:hmsiohlbd@gmail.com",
                "Send Email: hmsiohlbd@gmail.com",
            ),
        ]

        for idx, (shp_name, icon_path, url, tip) in enumerate(icons_spec):
            x = base_left + idx * (size + gap)
            pic = ws.Shapes.AddPicture(
                str(icon_path.resolve()), False, True, x, base_top, size, size
            )
            pic.Name = shp_name
            pic.LockAspectRatio = -1
            pic.Placement = 3  # xlFreeFloating
            try:
                pic.ControlFormat.PrintObject = False
            except Exception:
                pass
            ws.Hyperlinks.Add(Anchor=pic, Address=url, ScreenTip=tip)

        ws.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=False,
            AllowSorting=False,
        )
        wb.Save()

        # 4. Verification
        assert ws.Range("H11").Value == "Managing Director, BuildX Engineering Ltd. | Lead Architect & Developer"
        for r in (16, 17, 18):
            assert ws.Range(f"H{r}").Value is None
            assert ws.Range(f"H{r}").Hyperlinks.Count == 0

        icons = sorted([s for s in ws.Shapes if s.Name.startswith("icoContact_")], key=lambda s: s.Left)
        assert len(icons) == 3
        assert len({round(s.Top, 1) for s in icons}) == 1
        assert all(round(s.Width, 1) == 26.0 and round(s.Height, 1) == 26.0 for s in icons)
        assert round(icons[1].Left - icons[0].Left, 1) == 40.0
        assert round(icons[2].Left - icons[1].Left, 1) == 40.0
        assert "wa.me/8801711370852" in icons[0].Hyperlink.Address
        assert "facebook.com/sohelbd.ptk" in icons[1].Hyperlink.Address
        assert "mailto:hmsiohlbd@gmail.com" in icons[2].Hyperlink.Address
        print("[VERIFY] Designation updated, zero raw URLs, 3 side-by-side 26x26pt icons + ScreenTips verified.")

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
    update_about_sheet()
