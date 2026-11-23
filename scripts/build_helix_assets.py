"""
One-off builder for the Helix brand PNGs used in Word documents.

Word cannot embed SVG reliably, so the Helix lockups and motif from the
helix-brand skill are rasterised here into static/helix/. Run again only if
the brand assets change:

    python scripts/build_helix_assets.py <path-to-helix-brand/assets>
"""
import os
import shutil
import sys

import fitz  # PyMuPDF
from PIL import Image, ImageFilter

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'static', 'helix')


def render_svg(svg_path, out_path, zoom):
    doc = fitz.open(svg_path)
    pix = doc[0].get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True)
    pix.save(out_path)
    doc.close()


def trim(path, pad=0):
    """Crop transparent edges so the image sits exactly where it is placed."""
    im = Image.open(path).convert('RGBA')
    box = im.getbbox()
    if box:
        l, t, r, b = box
        im = im.crop((max(l - pad, 0), max(t - pad, 0), min(r + pad, im.width), min(b + pad, im.height)))
    im.save(path)


def apply_brand_gradient(path):
    """PyMuPDF ignores SVG gradient strokes, so recolour the shape with the
    brand gradient #8FB4DB -> #4078BD -> #2B5384 (top to bottom), keeping its alpha."""
    im = Image.open(path).convert('RGBA')
    stops = [(0.0, (0x8F, 0xB4, 0xDB)), (0.45, (0x40, 0x78, 0xBD)), (1.0, (0x2B, 0x53, 0x84))]
    grad = Image.new('RGBA', im.size)
    px = grad.load()
    for y in range(im.height):
        t = y / max(im.height - 1, 1)
        for (t0, c0), (t1, c1) in zip(stops, stops[1:]):
            if t0 <= t <= t1:
                k = (t - t0) / (t1 - t0)
                col = tuple(int(c0[i] + (c1[i] - c0[i]) * k) for i in range(3))
                break
        for x in range(im.width):
            px[x, y] = col + (255,)
    grad.putalpha(im.split()[3])
    grad.save(path)


def add_glow(path, radius=10):
    """Soft blue glow behind the motif, for use on Deep Navy (as the brand asks)."""
    im = Image.open(path).convert('RGBA')
    pad = radius * 3
    canvas = Image.new('RGBA', (im.width + pad * 2, im.height + pad * 2), (0, 0, 0, 0))
    canvas.paste(im, (pad, pad), im)
    alpha = canvas.split()[3]
    glow = Image.new('RGBA', canvas.size, (143, 180, 219, 0))  # Blue Light #8FB4DB
    glow.putalpha(alpha.filter(ImageFilter.GaussianBlur(radius)).point(lambda a: int(a * 0.8)))
    out = Image.alpha_composite(glow, canvas)
    out.save(path)


def main(src):
    os.makedirs(OUT_DIR, exist_ok=True)
    # HELIX / BY XTREMELABS lockups (text is outlined, no font needed)
    render_svg(os.path.join(src, 'helix_lockup_dark.svg'), os.path.join(OUT_DIR, 'helix_lockup_dark.png'), 4)
    render_svg(os.path.join(src, 'helix_lockup_light.svg'), os.path.join(OUT_DIR, 'helix_lockup_light.png'), 4)
    trim(os.path.join(OUT_DIR, 'helix_lockup_dark.png'))
    trim(os.path.join(OUT_DIR, 'helix_lockup_light.png'))
    # Double-helix signature for the navy cover
    motif = os.path.join(OUT_DIR, 'helix_motif_glow.png')
    render_svg(os.path.join(src, 'helix_motif.svg'), motif, 6)
    trim(motif)
    apply_brand_gradient(motif)
    add_glow(motif)
    # XtremeLabs master logo: white wordmark for the navy page, colour one for white headers
    shutil.copyfile(os.path.join(src, 'logo_inverse.png'), os.path.join(OUT_DIR, 'logo_inverse.png'))
    shutil.copyfile(os.path.join(src, 'logo_color.png'), os.path.join(OUT_DIR, 'logo_color.png'))
    for f in sorted(os.listdir(OUT_DIR)):
        im = Image.open(os.path.join(OUT_DIR, f))
        print(f, im.size)


if __name__ == '__main__':
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1])
