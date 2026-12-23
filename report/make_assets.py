"""Builds report/assets.json: the two MICS logos and the report font, ready for the web page.

Only needed again if the logo or the font changes. Needs: pip install pillow fonttools
    python report/make_assets.py LOGO_ON_WHITE.png LOGO_ON_NAVY.png Carlito-Regular.ttf Carlito-Bold.ttf
Carlito is the free font with the same letter widths as Calibri, so the PDF (Carlito) and
the PowerPoint (Calibri) break their lines in the same places.
"""
import base64, io, json, os, sys
from fontTools import subset
from fontTools.ttLib import TTFont
from PIL import Image

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))

CHARS = ([*range(0x20, 0x7F), *range(0xA0, 0x180), 0x218, 0x219, 0x21A, 0x21B]
         + [ord(c) for c in '\u2013\u2018\u2019\u201c\u201d\u2022\u2026\u2212\u2264\u2265\u20ac\u2122'])

def logo(path, width):
    im = Image.open(path).convert('RGBA')
    if im.width > width:
        im = im.resize((width, round(im.height * width / im.width)), Image.LANCZOS)
    b = io.BytesIO(); im.save(b, 'PNG', optimize=True)
    return {'png': base64.b64encode(b.getvalue()).decode(), 'ratio': im.height / im.width}

def font(path):
    f = TTFont(path)
    s = subset.Subsetter(subset.Options(layout_features=[], hinting=False, name_IDs=['*'], notdef_outline=True))
    s.populate(unicodes=CHARS); s.subset(f)
    cmap, hmtx, upm = f.getBestCmap(), f['hmtx'], f['head'].unitsPerEm
    b = io.BytesIO(); f.save(b)
    return base64.b64encode(b.getvalue()).decode(), {chr(c): round(hmtx[g][0] / upm, 4) for c, g in cmap.items()}

if __name__ == '__main__':
    white, navy, reg, bold = sys.argv[1:5]
    r, rw = font(reg); b, bw = font(bold)
    out = {'logo': logo(white, 900), 'logoDark': logo(navy, 900),
           'font': {'regular': r, 'bold': b}, 'widths': {'regular': rw, 'bold': bw}}
    p = os.path.join(OUTPUT_DIR, 'assets.json')
    with open(p, 'w', encoding='utf-8') as fh:
        json.dump(out, fh, separators=(',', ':'), ensure_ascii=True)
    print(p, os.path.getsize(p) // 1024, 'KB')
