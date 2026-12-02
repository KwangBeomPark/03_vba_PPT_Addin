"""Installer icon for the PL Tools PowerPoint add-in (design A, chosen 2026-11-25).

Draws an orange tile with a white slide (title bar, orange divider, stamp) at
1024 px and writes assets/icons/PLToolsPPTAddin.ico (16-256 px) and the
1024 px PNG. Usage: python scripts/make_installer_icon.py assets/icons
"""
import math
import os
import sys

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

OUT = sys.argv[1]
S = 1024
FONT_BOLD = r"C:\Windows\Fonts\segoeuib.ttf"


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(len(a)))


def gradient(size, c1, c2, angle_deg=45):
    w, h = size
    g = Image.new("RGBA", size)
    px = g.load()
    a = math.radians(angle_deg)
    dx, dy = math.cos(a), math.sin(a)
    proj = [x * dx + y * dy for x, y in ((0, 0), (w, 0), (0, h), (w, h))]
    lo, hi = min(proj), max(proj)
    for y in range(h):
        for x in range(w):
            t = ((x * dx + y * dy) - lo) / (hi - lo)
            px[x, y] = lerp(c1, c2, t)
    return g


def rounded_mask(size, box, radius):
    m = Image.new("L", size, 0)
    ImageDraw.Draw(m).rounded_rectangle(box, radius=radius, fill=255)
    return m


def paste_fill(base, fill, mask):
    base.alpha_composite(Image.composite(fill, Image.new("RGBA", base.size, (0, 0, 0, 0)), mask))


def shadow(base, mask, offset=(0, 24), blur=40, alpha=110):
    sh = Image.new("RGBA", base.size, (0, 0, 0, 0))
    m = mask.filter(ImageFilter.GaussianBlur(blur))
    m = ImageChops.offset(m, *offset)
    sh.putalpha(m.point(lambda v: v * alpha // 255))
    base.alpha_composite(sh)


def gloss(base, mask, strength=70):
    """Soft top highlight inside mask."""
    # White highlight whose alpha fades linearly from the top to 0 at 60% height.
    w, h = base.size
    fade = Image.new("L", (1, h), 0)
    for y in range(h):
        fade.putpixel((0, y), max(0, int(strength * (1 - y / (h * 0.6)))))
    fade = fade.resize((w, h))
    hl = Image.new("RGBA", base.size, (255, 255, 255, 0))
    hl.putalpha(ImageChops.multiply(fade, mask))
    base.alpha_composite(hl)


ORANGE_1 = (255, 140, 66, 255)
ORANGE_2 = (214, 64, 22, 255)
INK = (52, 58, 70, 255)
GRAY = (176, 182, 192, 255)


def design_a():
    """Slide & Divider: orange tile, white slide with title, divider and stamp."""
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    tile = rounded_mask((S, S), (64, 64, S - 64, S - 64), 210)
    shadow(img, tile, (0, 22), 36, 90)
    paste_fill(img, gradient((S, S), ORANGE_1, ORANGE_2, 55), tile)
    gloss(img, tile, 60)
    card_box = (190, 250, S - 190, S - 250)
    card = rounded_mask((S, S), card_box, 56)
    shadow(img, card, (0, 18), 26, 120)
    paste_fill(img, Image.new("RGBA", (S, S), (255, 255, 255, 255)), card)
    d = ImageDraw.Draw(img)
    x0, y0, x1, y1 = card_box
    # stamp pill (top center)
    d.rounded_rectangle((S / 2 - 70, y0 + 34, S / 2 + 70, y0 + 64), radius=15, fill=GRAY)
    # title bar
    d.rounded_rectangle((x0 + 60, y0 + 108, x0 + 400, y0 + 168), radius=18, fill=INK)
    # divider line (orange)
    d.rounded_rectangle((x0 + 60, y0 + 196, x1 - 60, y0 + 214), radius=9, fill=ORANGE_2)
    # content lines
    for i, w in enumerate((520, 440, 480)):
        yy = y0 + 262 + i * 62
        d.rounded_rectangle((x0 + 60, yy, x0 + 60 + w, yy + 30), radius=15, fill=GRAY)
    return img




if __name__ == "__main__":
    big = design_a()
    big.save(os.path.join(OUT, "PLToolsPPTAddin_1024.png"))
    big.resize((256, 256), Image.LANCZOS).save(os.path.join(OUT, "PLToolsPPTAddin.ico"),
                                              sizes=[(s, s) for s in (256, 128, 64, 48, 32, 24, 16)])
    print("ok")
