"""Draws the add-in icon in Urban Uhlíř's colours: the gold square and white U
of the company's favicon, with a magnifying glass for "search".

    python addin/scripts/make_icons.py   (needs Pillow)

Writes addin/web/assets/icon-{16,32,64,80,128}.png.
"""
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter

OUT = Path(__file__).resolve().parents[1] / 'web' / 'assets'
GOLD, SHADOW, WHITE = (212, 185, 1, 255), (180, 157, 1, 255), (255, 255, 255, 255)  # from the company logo
N = 1024  # draw big, scale down

def rounded_square():
    m = Image.new('L', (N, N), 0)
    ImageDraw.Draw(m).rounded_rectangle((0, 0, N - 1, N - 1), radius=int(N * 0.2), fill=255)
    return m

def u_mask(cx, top, width, height, stroke):
    """A bold U: two bars and a half-ring at the bottom, like the logo's U."""
    m = Image.new('L', (N, N), 0)
    d = ImageDraw.Draw(m)
    x0, x1 = cx - width // 2, cx + width // 2
    r = width // 2
    yb = top + height - r                      # centre of the bottom arc
    d.rectangle((x0, top, x0 + stroke, yb), fill=255)
    d.rectangle((x1 - stroke, top, x1, yb), fill=255)
    d.pieslice((x0, yb - r, x1, yb + r), 0, 180, fill=255)
    d.pieslice((x0 + stroke, yb - r + stroke, x1 - stroke, yb + r - stroke), 0, 180, fill=0)
    return m

def long_shadow(mask, length):
    sh = Image.new('L', (N, N), 0)
    for i in range(1, length, 3):                # shifted copies, no wrap-around
        moved = Image.new('L', (N, N), 0)
        moved.paste(mask, (i, i))
        sh = ImageChops.lighter(sh, moved)
    return sh

def compose(u, extra=None):
    img = Image.new('RGBA', (N, N), (0, 0, 0, 0))
    base = Image.new('RGBA', (N, N), GOLD)
    sh = long_shadow(u if extra is None else ImageChops.lighter(u, extra), N)
    base.paste(Image.new('RGBA', (N, N), SHADOW), (0, 0), sh)
    base.paste(Image.new('RGBA', (N, N), WHITE), (0, 0), u)
    if extra is not None:
        base.paste(Image.new('RGBA', (N, N), WHITE), (0, 0), extra)
    img.paste(base, (0, 0), rounded_square())
    return img

# The company's U (from the urbanuhlir.cz favicon) plus a magnifying glass.
u = u_mask(int(N * 0.40), 190, 400, 470, 120)
mg = Image.new('L', (N, N), 0)
d = ImageDraw.Draw(mg)
cx, cy, r, w = int(N * 0.70), int(N * 0.70), 150, 58
d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=255)
d.ellipse((cx - r + w, cy - r + w, cx + r - w, cy + r - w), fill=0)
d.line((cx + int(r * 0.68), cy + int(r * 0.68), cx + int(r * 1.45), cy + int(r * 1.45)), fill=255, width=78)
gap = mg.point(lambda v: 255 if v else 0).filter(ImageFilter.MaxFilter(41))
u = ImageChops.subtract(u, gap)               # a gold gap where the glass overlaps the U
icon = compose(u, mg)

for s in (16, 32, 64, 80, 128):
    icon.resize((s, s), Image.LANCZOS).save(OUT / f'icon-{s}.png')
print(f'Wrote icon-16..128.png in {OUT}')
