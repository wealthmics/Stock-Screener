"""Builds report/closing_pdf.js and report/closing_pptx.js: the closing pages of a MICS deck (disclaimer to Thank You), used
unchanged at the end of every investor report.

    python report/make_closing.py DECK.pptx FIRST LAST [DECK.pdf]
    python report/make_closing.py MICS_Tattva_December_2026_V5.pptx 22 34 Tattva.pdf

The PowerPoint report gets the original slides, still editable. The PDF report gets the same
pages from DECK.pdf. Export that PDF from PowerPoint, so the fonts are PowerPoint's own. If no
PDF is given, LibreOffice makes one, and swaps any font this computer does not have.
Run it again whenever the team pages, links or disclaimer change. Needs: pip install python-pptx pypdf pillow
"""
import base64, io, json, os, re, subprocess, sys, tempfile, zipfile
from PIL import Image
from pptx import Presentation
from pypdf import PdfReader, PdfWriter

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))
DPI = 300                      # pictures are stored at print quality, not larger
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'


def shown_widths(deck, numbers):
    """The widest each picture is shown, in inches, so that an oversized one can be stored smaller."""
    out = {}
    for n in numbers:
        for sh in deck.slides[n - 1].shapes:
            if sh.shape_type == 13:
                part = sh.part.related_part(sh._element.blip_rId)
                w = sh.width / 914400 / max(0.05, 1 - sh.crop_left - sh.crop_right)
                name = str(part.partname).lstrip('/')
                out[name] = max(out.get(name, 0), w)
    return out


def shrink(data, inches):
    im = Image.open(io.BytesIO(data))
    w = round(inches * DPI)
    if im.width <= w * 1.15 or im.format not in ('PNG', 'JPEG'):
        return data
    fmt = im.format
    im = im.convert('RGBA') if im.mode in ('P', 'LA') else im
    im = im.resize((w, round(im.height * w / im.width)), Image.LANCZOS)
    b = io.BytesIO()
    im.save(b, fmt, **({'quality': 94} if fmt == 'JPEG' else {'optimize': True}))
    return b.getvalue() if b.tell() < len(data) else data


def rels(z, path):
    d, f = path.rsplit('/', 1)
    return re.findall(r'<Relationship [^>]*?/>', z.read(f'{d}/_rels/{f}.rels').decode('utf-8'))


def attr(tag, k):
    m = re.search(rf'\b{k}="([^"]*)"', tag)
    return m[1] if m else ''


def full(target):
    return 'ppt/' + target.replace('../', '')


def main():
    src, first, last = sys.argv[1], int(sys.argv[2]), int(sys.argv[3])
    numbers = list(range(first, last + 1))
    deck = Presentation(src)
    widths = shown_widths(deck, numbers)
    z = zipfile.ZipFile(src)
    slides = [str(deck.slides[n - 1].part.partname).lstrip('/') for n in numbers]
    media, layouts = {}, {}

    def add_media(target):
        name = full(target)
        if name not in media:
            data = z.read(name)
            media[name] = shrink(data, widths[name]) if name in widths else data
        return '../media/closing_' + name.rsplit('/', 1)[1]

    out = []
    for path in slides:
        keep = []
        for r in rels(z, path):
            kind = attr(r, 'Type').replace(REL, '')
            if kind == 'notesSlide':
                continue
            if kind == 'image':
                r = r.replace(attr(r, 'Target'), add_media(attr(r, 'Target')))
            elif kind == 'slideLayout':
                lay = full(attr(r, 'Target'))
                layouts.setdefault(lay, len(layouts) + 1)
                r = r.replace(attr(r, 'Target'), f'LAYOUT{layouts[lay]}')
            elif attr(r, 'TargetMode') != 'External':
                sys.exit(f'{path}: a link of type {kind} is not supported, remove it from the slide first')
            keep.append(r)
        out.append({'xml': z.read(path).decode('utf-8'), 'rels': keep})

    lay_out, master = [], None
    for lay in layouts:
        keep = []
        for r in rels(z, lay):
            kind = attr(r, 'Type').replace(REL, '')
            if kind == 'slideMaster':
                m = full(attr(r, 'Target'))
                if master not in (None, m):
                    sys.exit('the closing slides use more than one slide master')
                master = m
                r = r.replace(attr(r, 'Target'), 'MASTER')
            elif kind == 'image':
                r = r.replace(attr(r, 'Target'), add_media(attr(r, 'Target')))
            keep.append(r)
        lay_out.append({'xml': z.read(lay).decode('utf-8'), 'rels': keep})

    mx, keep, ids = z.read(master).decode('utf-8'), [], []
    for r in rels(z, master):
        kind = attr(r, 'Type').replace(REL, '')
        if kind == 'slideLayout':
            lay = full(attr(r, 'Target'))
            if lay not in layouts:
                continue
            r = r.replace(attr(r, 'Target'), f'LAYOUT{layouts[lay]}')
            ids.append((layouts[lay], attr(r, 'Id')))
        elif kind == 'theme':
            theme = z.read(full(attr(r, 'Target'))).decode('utf-8')
            r = r.replace(attr(r, 'Target'), 'THEME')
        elif kind == 'slide':                  # the "Back to Index" link: goes to the report's own contents page
            r = r.replace(attr(r, 'Target'), 'CONTENTS')
        elif kind == 'image':
            r = r.replace(attr(r, 'Target'), add_media(attr(r, 'Target')))
        keep.append(r)
    lst = ''.join(f'<p:sldLayoutId id="LAYOUTID{i}" r:id="{rid}"/>' for i, rid in sorted(ids))
    mx = re.sub(r'<p:sldLayoutIdLst>.*?</p:sldLayoutIdLst>', f'<p:sldLayoutIdLst>{lst}</p:sldLayoutIdLst>', mx, flags=re.S)
    foot = re.findall(r'<a:t>([^<]*Global Markets[^<]*|[^<]*MICS Tattva[^<]*)</a:t>', mx)
    if len(foot) != 1:
        sys.exit('the footer text was not found in the slide master, update the search in make_closing.py')
    mx = mx.replace(f'<a:t>{foot[0]}</a:t>', '<a:t>FOOTERTEXT</a:t>')

    # the same pages for the PDF
    with tempfile.TemporaryDirectory() as tmp:
        if len(sys.argv) > 4:
            pdf = sys.argv[4]
        else:
            subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', tmp, src], check=True, stdout=subprocess.DEVNULL)
            pdf = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + '.pdf')
        rd, wr, links = PdfReader(pdf), PdfWriter(), []
        if len(rd.pages) != len(deck.slides):
            sys.exit(f'the PDF has {len(rd.pages)} pages and the deck has {len(deck.slides)} slides, they must match')
        for n in numbers:
            pg = rd.pages[n - 1]
            W, H = float(pg.mediabox.width), float(pg.mediabox.height)
            L = []
            for a in pg.get('/Annots') or []:
                a = a.get_object()
                uri = (a.get('/A') or {}).get('/URI')
                if uri and str(uri).startswith('http'):
                    x0, y0, x1, y1 = [float(v) for v in a['/Rect']]
                    L.append([round(x0 / W, 4), round(1 - max(y0, y1) / H, 4), round(abs(x1 - x0) / W, 4), round(abs(y1 - y0) / H, 4), str(uri)])
            links.append(L)
            wr.add_page(pg)
        for pg in wr.pages:
            pg.pop('/Annots', None)
            pg.compress_content_streams()
        wr.compress_identical_objects()
        b = io.BytesIO()
        wr.write(b)

    e = lambda d: base64.b64encode(d).decode()
    packs = {
        'closing_pdf': {'count': len(numbers), 'links': links, 'pdf': e(b.getvalue())},
        'closing_pptx': {'count': len(numbers), 'slides': out, 'layouts': lay_out, 'master': {'xml': mx, 'rels': keep}, 'theme': theme,
                         'media': {'closing_' + k.rsplit('/', 1)[1]: e(v) for k, v in media.items()}}}
    for name, pack in packs.items():
        p = os.path.join(OUTPUT_DIR, name + '.js')
        with open(p, 'w', encoding='utf-8') as fh:
            fh.write(f'// from {os.path.basename(src)}, slides {first} to {last}. Written by make_closing.py\nwindow.MICS_{name}=' + json.dumps(pack, separators=(',', ':')) + ';\n')
        print(f'{p}: {len(numbers)} pages, {os.path.getsize(p) / 1048576:.1f} MB')


if __name__ == '__main__':
    main()
