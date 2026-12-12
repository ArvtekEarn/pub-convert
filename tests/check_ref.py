"""Compare our PPTX with LibreOffice's own import of the same .pub (libmspub), file by file.
For each file: page size, number of pages, and every LibreOffice text box (page, position, size, text) matched
against our text boxes (same page, position within TOL, same normalised text). A file passes when the page size
matches and >= 90 % of LibreOffice's text boxes are matched one to one.
Also checks that our PPTX and DOCX open with python-pptx / python-docx.
Usage: python3 -I tests/check_ref.py OURDIR REFDIR   (OURDIR from tests/convert.mjs, REFDIR from soffice --convert-to odg)
Prints a table and writes OURDIR/coverage.json."""
import sys, site; sys.path.append(site.getusersitepackages())
import os, re, json, zipfile, glob, unicodedata
import xml.etree.ElementTree as ET
from pptx import Presentation
from pptx.util import Emu
from docx import Document

ours, ref = sys.argv[1], sys.argv[2]
NS = {'draw': 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', 'svg': 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
      'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', 'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
      'style': 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', 'fo': 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0'}
TOL = 0.06  # inch
def inch(v):
    if v is None: return None
    m = re.match(r'(-?[\d.]+)(cm|mm|in|pt)?', v)
    x = float(m.group(1)); u = m.group(2) or 'in'
    return x / 2.54 if u == 'cm' else x / 25.4 if u == 'mm' else x / 72 if u == 'pt' else x
def norm(s):
    s = unicodedata.normalize('NFKC', s).replace('‑', '-')
    s = re.sub(r'(^|\n)#(?=\S)', r'\1', s)  # Publisher hyperlink field marker: we drop it, LibreOffice keeps it
    return re.sub(r'\s+', ' ', s).strip()
def ptext(el):
    out = []
    for p in el.iter('{%s}p' % NS['text']):
        out.append(''.join(p.itertext()))
    return '\n'.join(out)

def ref_boxes(path):
    z = zipfile.ZipFile(path)
    root = ET.fromstring(z.read('content.xml'))
    styles = ET.fromstring(z.read('styles.xml'))
    size = None
    for pl in styles.iter('{%s}page-layout-properties' % NS['style']):
        size = (inch(pl.get('{%s}page-width' % NS['fo'])), inch(pl.get('{%s}page-height' % NS['fo']))); break
    pages = []
    for pg in root.iter('{%s}page' % NS['draw']):
        boxes = []
        def walk(el, rot=False):
            for ch in el:
                tag = ch.tag.split('}')[1]
                if tag == 'g': walk(ch); continue
                if tag in ('frame', 'custom-shape', 'rect'):
                    tb = ch.find('draw:text-box', NS) if tag == 'frame' else ch
                    if tb is None: continue
                    t = norm(ptext(tb))
                    if not t: continue
                    x, y = inch(ch.get('{%s}x' % NS['svg'])), inch(ch.get('{%s}y' % NS['svg']))
                    w, h = inch(ch.get('{%s}width' % NS['svg'])), inch(ch.get('{%s}height' % NS['svg']))
                    tr = ch.get('{%s}transform' % NS['draw'])
                    if tr:  # rotate(a) translate(x y)
                        m = re.search(r'translate\s*\(\s*([-\d.]+\w*)\s+([-\d.]+\w*)\s*\)', tr)
                        if m: x, y = inch(m.group(1)), inch(m.group(2))
                        rot = True
                    boxes.append(dict(x=x, y=y, w=w, h=h, t=t, rot=bool(tr), table=False))
                elif tag == 'frame' or tag == 'table':
                    pass
            for tf in el.findall('draw:frame', NS):
                tbl = tf.find('{urn:oasis:names:tc:opendocument:xmlns:table:1.0}table')
                if tbl is not None:
                    t = norm(' '.join(norm(ptext(c)) for c in tbl.iter('{urn:oasis:names:tc:opendocument:xmlns:table:1.0}table-cell')))
                    boxes.append(dict(x=inch(tf.get('{%s}x' % NS['svg'])), y=inch(tf.get('{%s}y' % NS['svg'])), w=0, h=0, t=t, rot=False, table=True))
        walk(pg)
        pages.append(boxes)
    return size, pages

def our_boxes(path):
    p = Presentation(path)
    size = (p.slide_width / 914400, p.slide_height / 914400)
    pages = []
    for s in p.slides:
        boxes = []
        for sh in s.shapes:
            if sh.has_text_frame:
                t = norm('\n'.join(par.text for par in sh.text_frame.paragraphs))
                if t: boxes.append(dict(x=sh.left / 914400, y=sh.top / 914400, w=sh.width / 914400, h=sh.height / 914400, t=t, table=False))
            elif sh.has_table:
                t = norm(' '.join(norm(c.text) for r in sh.table.rows for c in r.cells if not c.is_spanned))
                boxes.append(dict(x=sh.left / 914400, y=sh.top / 914400, w=0, h=0, t=t, table=True))
        pages.append(boxes)
    return size, pages

rows, summary = [], {}
for odg in sorted(glob.glob(os.path.join(ref, '*.odg'))):
    b = os.path.basename(odg)[:-4]
    info = json.load(open(os.path.join(ours, b + '.json'))) if os.path.exists(os.path.join(ours, b + '.json')) else {'error': 'missing'}
    rsize, rpages = ref_boxes(odg)
    rtotal = sum(len(p) for p in rpages)
    if 'error' in info:
        rows.append((b, 'ERROR ' + info['error'], rtotal, 0, 0, 0, False)); summary[b] = dict(pass_=False, error=info['error'], ref_boxes=rtotal); continue
    osize, opages = our_boxes(os.path.join(ours, b + '.pptx'))
    Document(os.path.join(ours, b + '.docx'))  # must open
    size_ok = rsize and abs(rsize[0] - osize[0]) < 0.02 and abs(rsize[1] - osize[1]) < 0.02
    matched = text_only = 0
    # LibreOffice repeats a linked story in full in each of its boxes; we split it. Such boxes match when our box is
    # at the same place and holds a piece of the story; the pieces together must give the whole story.
    from collections import Counter
    pieces = {}
    # LibreOffice skips empty pages too; align pages by order
    for i, rb in enumerate(rpages):
        ob = list(opages[i]) if i < len(opages) else []
        dup = {t for t, n in Counter(r['t'] for r in rb).items() if n > 1}
        for t in dup: pieces[(i, t)] = []
        for r in rb:
            hit = None
            for o in ob:
                # LibreOffice grows a text frame whose text overflows (around its centre or downwards): accept our box inside it
                grown = r['h'] and o['h'] < r['h'] and o['y'] > r['y'] - TOL and o['y'] + o['h'] < r['y'] + r['h'] + TOL
                same = o['t'] == r['t'] or (r['t'] in dup and o['t'] and o['t'] in r['t'])
                if same and (r['table'] or (abs(o['x'] - r['x']) < TOL and (abs(o['y'] - r['y']) < TOL or grown))):
                    hit = o; break
            if hit:
                matched += 1; ob.remove(hit)
                if r['t'] in dup: pieces[(i, r['t'])].append(hit['t'])
            elif os.environ.get('DEBUG'):
                print(b, i, 'REF', {k: (round(v, 2) if isinstance(v, float) else v) for k, v in r.items() if k != 't'}, repr(r['t'][:60]))
                for o in ob: print('      ours', round(o['x'], 2), round(o['y'], 2), repr(o['t'][:60]))
            elif any(o['t'] == r['t'] for o in ob): text_only += 1
    # (identical boxes that are not linked give pieces equal to the full text; linked ones must add up to it, in any order)
    story_ok = all(all(x == t for x in v) or (all(x in t for x in v) and abs(sum(len(x) for x in v) + len(v) - 1 - len(t)) <= len(v))
                   for (_, t), v in pieces.items() if v)
    ototal = sum(len(p) for p in opages)
    ok = bool(size_ok) and rtotal > 0 and matched >= 0.9 * rtotal and story_ok
    ok = ok or (bool(size_ok) and rtotal == 0 and ototal == 0)
    rows.append((b, f'{len(rpages)}/{len(opages)} pages', rtotal, ototal, matched, text_only, ok))
    summary[b] = dict(pass_=ok, size_ok=bool(size_ok), ref_pages=len(rpages), our_pages=len(opages), ref_boxes=rtotal, our_boxes=ototal, matched=matched, text_only=text_only, linked_stories=len(dup), linked_split_ok=story_ok)
print(f'{"file":34} {"pages ref/ours":16} {"ref":>4} {"ours":>4} {"match":>5} {"txt":>4}  pass')
for r in rows: print(f'{r[0]:34} {r[1]:16} {r[2]:>4} {r[3]:>4} {r[4]:>5} {r[5]:>4}  {"PASS" if r[6] else "fail"}')
n = len(rows); p = sum(1 for r in rows if r[6])
tb = sum(r[2] for r in rows); tm = sum(r[4] for r in rows)
print(f'files passing: {p}/{n} = {100 * p / n:.0f} %; text boxes matched with position: {tm}/{tb} = {100 * tm / max(1, tb):.0f} %')
json.dump(dict(files=summary, files_pass=p, files_total=n, boxes_matched=tm, boxes_ref=tb), open(os.path.join(ours, 'coverage.json'), 'w'), indent=1)
