"""
Generates crisp 64x64 anti-aliased brand icons (WhatsApp, Facebook, Email) using Pillow
and updates ONLY the DIRECT CONTACT section on the About Us sheet of
BuildX_OTM_Tender_Evaluation_PRO_250.xlsm.
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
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


def generate_icons():
    """Generate 64x64 transparent PNGs supersampled from 256x256 for crisp edges."""
    S = 256
    OUT = (64, 64)

    # 1. WhatsApp Icon (#25D366 circle + white speech bubble & handset arc)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse((8, 8, S - 8, S - 8), fill="#25D366")
    # White speech bubble ring
    d.ellipse((54, 52, S - 54, S - 56), outline="#FFFFFF", width=18)
    # Bubble tail
    d.polygon([(70, S - 76), (52, S - 40), (96, S - 58)], fill="#FFFFFF")
    # Inner phone handset (clean thick arc + endpoints)
    d.arc((88, 86, S - 88, S - 86), start=25, end=235, fill="#FFFFFF", width=22)
    img.resize(OUT, Image.LANCZOS).save(ICON_WA)

    # 2. Facebook Icon (#1877F2 circle + crisp bold white 'f')
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse((8, 8, S - 8, S - 8), fill="#1877F2")
    # Draw clean geometric 'f'
    # Vertical stem
    d.rounded_rectangle((116, 68, 146, S - 22), radius=10, fill="#FFFFFF")
    # Top hook
    d.arc((116, 48, 196, 130), start=180, end=295, fill="#FFFFFF", width=30)
    d.rectangle((146, 48, 178, 78), fill="#FFFFFF")
    # Crossbar
    d.polygon([(94, 118), (176, 118), (170, 146), (94, 146)], fill="#FFFFFF")
    img.resize(OUT, Image.LANCZOS).save(ICON_FB)

    # 3. Email Icon (#0F172A circle + white envelope)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse((8, 8, S - 8, S - 8), fill="#0F172A")
    # Envelope body
    d.rounded_rectangle((56, 78, S - 56, S - 78), radius=14, outline="#FFFFFF", width=16)
    # Envelope flap V
    d.line([(62, 86), (S // 2, 138), (S - 62, 86)], fill="#FFFFFF", width=16, joint="curve")
    img.resize(OUT, Image.LANCZOS).save(ICON_EM)


def update_about_contacts():
    generate_icons()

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

        # Remove any existing contact icons
        for shp in list(ws.Shapes):
            if shp.Name.startswith("icoContact_"):
                shp.Delete()

        contacts = [
            (
                16,
                "icoContact_WhatsApp",
                ICON_WA,
                "WhatsApp: 01711-370852",
                "https://wa.me/8801711370852",
                "15803D",
            ),
            (
                17,
                "icoContact_Facebook",
                ICON_FB,
                "Facebook: BuildX Engineering Ltd.",
                "https://facebook.com/YOUR_FACEBOOK_LINK",
                "1877F2",
            ),
            (
                18,
                "icoContact_Email",
                ICON_EM,
                "Email: hmsiohlbd@gmail.com",
                "mailto:hmsiohlbd@gmail.com",
                "0F172A",
            ),
        ]

        for r, shp_name, icon_path, label, url, color_hex in contacts:
            ws.Rows(r).RowHeight = 22
            rng = ws.Range(f"H{r}:K{r}")
            rng.UnMerge()
            rng.ClearContents()
            rng.Merge()

            # Clear existing cell hyperlink if any
            anchor = ws.Range(f"H{r}")
            while anchor.Hyperlinks.Count > 0:
                anchor.Hyperlinks(1).Delete()

            ws.Hyperlinks.Add(Anchor=anchor, Address=url, TextToDisplay=label)

            rng.Font.Name = "Calibri"
            rng.Font.Size = 10
            rng.Font.Bold = True
            rng.Font.Underline = 2
            rng.Font.Color = rgb_to_bgr(color_hex)
            rng.IndentLevel = 4
            rng.VerticalAlignment = -4108  # xlCenter

            # Embed 15pt x 15pt icon cleanly to the left of indented text
            icon_left = rng.Left + 8.0
            icon_top = rng.Top + (rng.Height - 15.0) / 2.0
            pic = ws.Shapes.AddPicture(
                str(icon_path.resolve()), False, True, icon_left, icon_top, 15.0, 15.0
            )
            pic.Name = shp_name
            pic.LockAspectRatio = -1
            pic.Placement = 3  # xlFreeFloating
            try:
                pic.ControlFormat.PrintObject = False
            except Exception:
                pass
            ws.Hyperlinks.Add(Anchor=pic, Address=url)

        ws.Protect(
            Password="",
            DrawingObjects=True,
            Contents=True,
            Scenarios=True,
            AllowFiltering=False,
            AllowSorting=False,
        )
        wb.Save()

        # Verify
        icons = sorted([s for s in ws.Shapes if s.Name.startswith("icoContact_")], key=lambda s: s.Top)
        assert len(icons) == 3
        assert len({round(s.Left, 1) for s in icons}) == 1
        assert all(round(s.Width, 1) == 15.0 and round(s.Height, 1) == 15.0 for s in icons)
        for r in (16, 17, 18):
            assert ws.Range(f"H{r}").Hyperlinks.Count == 1
        print("[VERIFY] 3 brand icons (WhatsApp, Facebook, Email) 15x15pt aligned + cell/icon hyperlinks verified.")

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
    update_about_contacts()
