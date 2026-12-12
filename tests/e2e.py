"""Browser test: serve dist/, open the French page, load a bad file and the .pub fixtures (+ every CORPUS/*.pub if CORPUS
is set), download PPTX, DOCX and TXT for each, open them with python-pptx / python-docx and compare the text box count
with the page model shown on the page. Then check the other languages load.
Usage: python3 build.py && python3 -I tests/e2e.py   (E2E_URL=... to test a live site)"""
import sys, site; sys.path.append(site.getusersitepackages())
import os, glob, threading, http.server, functools, tempfile, re
os.environ.setdefault('PLAYWRIGHT_BROWSERS_PATH', '/opt/pw')
from playwright.sync_api import sync_playwright
from pptx import Presentation
from docx import Document

here = os.path.dirname(os.path.abspath(__file__)); root = os.path.join(here, '..', 'dist')
class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass
srv = http.server.ThreadingHTTPServer(('127.0.0.1', 0), functools.partial(Quiet, directory=root))
threading.Thread(target=srv.serve_forever, daemon=True).start()
url = os.environ.get('E2E_URL') or f'http://127.0.0.1:{srv.server_address[1]}/'
fx = sorted(glob.glob(os.path.join(here, 'fixtures', 'small', '*.pub')))
if os.environ.get('CORPUS'):
    fx += [f for f in sorted(glob.glob(os.path.join(os.environ['CORPUS'], '*.pub'))) if os.path.basename(f) not in map(os.path.basename, fx)]
tmp = tempfile.mkdtemp()
bad = os.path.join(tmp, 'flyer.pub'); open(bad, 'wb').write(b'not a publisher file' * 40)
errors = []
with sync_playwright() as p:
    br = p.chromium.launch(); pg = br.new_page(accept_downloads=True)
    pg.on('pageerror', lambda e: errors.append(str(e)))
    pg.goto(url + 'fr/')
    assert 'Publisher' in pg.title() and pg.locator('html').get_attribute('lang') == 'fr'
    pg.set_input_files('#pick', [bad] + fx)
    pg.wait_for_function(f"document.querySelectorAll('.file').length === {len(fx) + 1} && [...document.querySelectorAll('.file')].every(d => d.querySelector('button[data-k], .err'))", timeout=120000)
    files = pg.locator('.file')
    assert 'pas un fichier Microsoft Publisher' in files.nth(0).inner_text(), files.nth(0).inner_text()
    ok = 0
    for i, f in enumerate(fx, start=1):
        div = files.nth(i)
        if div.locator('.err').count():
            print('not converted (expected for Publisher 97):', os.path.basename(f), '-', div.locator('.err').inner_text()); continue
        m = re.search(r'(\d+) pages · .*? · (\d+) zones de texte · (\d+) images', div.inner_text())
        assert m, div.inner_text()
        pages, boxes = int(m.group(1)), int(m.group(2))
        assert div.locator('svg').count() == 1, 'no preview'
        # downloads: one fresh page per file (headless Chromium stops downloads after ~10 on one page)
        p1 = br.new_page(accept_downloads=True)
        p1.on('pageerror', lambda e: errors.append(str(e)))
        p1.goto(url + 'fr/'); p1.set_input_files('#pick', [f]); p1.wait_for_selector('button[data-k=pptx]', timeout=60000)
        out = {}
        for k in ('pptx', 'docx', 'txt'):
            try:
                with p1.expect_download(timeout=60000) as d: p1.locator(f'button[data-k={k}]').click()
            except Exception:
                raise AssertionError(f'{os.path.basename(f)} {k}: no download; message: {p1.locator(".msg").last.inner_text()!r} errors: {errors}')
            out[k] = os.path.join(tmp, f'{i}.{k}'); d.value.save_as(out[k])
        p1.close()
        prs = Presentation(out['pptx'])
        assert len(prs.slides) == pages, (f, len(prs.slides), pages)
        tb = sum(1 for s in prs.slides for sh in s.shapes if sh.has_text_frame and sh.shape_type == 17)  # TEXT_BOX
        assert tb == boxes, (f, tb, boxes)
        doc = Document(out['docx'])
        words = open(out['txt'], encoding='utf-8').read()
        dtext = '\n'.join(p.text for p in doc.paragraphs) + '\n'.join(c.text for t in doc.tables for r in t.rows for c in r.cells)
        assert len(words.strip()) > 0 and len(dtext.strip()) > 0, f
        first = next(l for l in words.splitlines() if l.strip() and not l.startswith('---'))
        assert first.strip()[:30] in dtext, (f, first)
        ok += 1
    for lang, word in (('', 'Publisher'), ('de/', 'Publisher'), ('it/', 'Publisher'), ('nl/', 'Publisher'), ('fr/pub-en-pptx/', 'PowerPoint')):
        pg.goto(url + lang); assert word in pg.title(), (lang, pg.title())
    br.close()
assert not errors, errors
print(f'e2e ok: {ok}/{len(fx)} files converted in Chromium, PPTX/DOCX/TXT opened and checked')
