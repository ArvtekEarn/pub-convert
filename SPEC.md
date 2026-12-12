# pub-convert: Publisher .pub → editable PowerPoint / Word, in the browser

Status 12 Dec 2026: **v0 built and tested, private** (ArvtekEarn/pub-convert). Not deployed. Lab #73.

## What
A static page (plain JS, no server, nothing uploaded) that reads Microsoft Publisher `.pub` files and gives:
- **PowerPoint (.pptx)**: one slide per page, slide size = page size, every text box one editable PowerPoint text
  box at its place (position, size, rotation, margins, columns, vertical alignment), paragraphs (alignment, spacing,
  indents, line spacing) and runs (font, size, bold, italic, underline, colour, caps, super/subscript), pictures
  (PNG, JPEG, EMF, WMF, BMP, TIFF) at their place, rectangles/ellipses/lines with fill and border, tables as real
  PowerPoint tables (merged cells), master page items, page background colour.
- **Word (.docx)**: text in reading order (bands top→bottom, left→right), same run formatting, pictures inline,
  tables as Word tables, one Publisher page per Word page, Word page size = Publisher page size.
- **Text (.txt)**: all text, page by page.
- A simplified SVG preview of each page, and under each file the list of what is not converted.

Selling point against the online converters: **boxes are not split into lines, nothing is uploaded**, linked text
boxes get their share of the story instead of the whole story repeated in each box (LibreOffice repeats it), and it
works in FR/DE/IT/NL.

## For whom
People and small organisations (schools, churches, clubs, small businesses) with archives of Publisher flyers,
newsletters and cards, now that Publisher left Microsoft 365 (1 Oct 2026) and Microsoft only offers "export to PDF
while you still have Publisher" (Convert-PubFileToPDF.ps1).

## Coverage (measured 12 Dec 2026)
Corpus: 23 public `.pub` files with a clear licence (Apache POI 21, Tika 1, LibreOffice 1; tests/fixtures/SOURCES.md):
Publisher 97 (1), 98 (1), 2000 (1), 2002/2003 (15), 2010 (5). 36 pages, 149 text boxes, 19 pictures, 8 tables,
69 other shapes in what we read.

| Check | Result |
|---|---|
| Files read (page size + pages + text boxes) | **22/23 = 96 %** (the miss is Publisher 97: clear "too old" message) |
| vs LibreOffice 25.8's own import (libmspub): page size, page count, every text box at the same position (±0.06 in) with the same text, linked stories adding up | **22/23 files pass; 153/154 text boxes = 99 %** (the 154th is the Publisher 97 file) |
| PPTX/DOCX open in python-pptx / python-docx, and in LibreOffice (PDF render, 4 files eyeballed against LibreOffice's rendering of the .pub) | all 22 |
| Chromium e2e (Playwright) on the whole corpus: load, preview, download PPTX/DOCX/TXT, slide count and text-box count = model | 22/22 |
| Plain text vs Apache POI's expected `Sample.txt` | identical lines, same order |
| Corruption: 2,000 random mutations/truncations + 3 clusterfuzz files | never hangs, only clean "damaged" errors |

Kill rule of the spike (page size + text boxes with own position and text on ≥70 % of files): passed at 96 %.

Unverified: opening the PPTX/DOCX in **real PowerPoint/Word** (no Office here; LibreOffice and python-pptx accept
them). Real-world files from Publisher 2013–365 (same format byte as 2002/2010, no public sample found).

## v1 scope (what is in v0 now)
Publisher 98, 2000, 2002–365 files; everything listed under "What".

## Out (listed under each file on the page)
- Publisher 97 and older (1.0–95): message, suggest LibreOffice Draw.
- Password-protected files: message.
- WordArt, BorderArt, picture cropping, custom AutoShape geometry (drawn as rectangles), gradients (solid colour),
  per-side borders (drawn all round), tab stops (PowerPoint defaults), text effects, mail-merge fields.
- Linked text boxes: the story is split by an **estimate** of each box's capacity (font size × box size); Word/TXT
  get the whole story once.
- Tables in Publisher 98/2000 files: their text goes to the end of the Word/TXT output.
- The preview is simplified (no wrapping, metafile pictures as grey boxes).

## Files
- `lib/cfb.js` OLE2 reader (bounds- and cycle-checked). `lib/pub.js` Publisher parser (MPL-2.0 port of libmspub).
  `lib/ooxml.js` PPTX/DOCX/TXT writers. `lib/zip.js` stored-zip writer (from clip-convert). `web/` page, `i18n/`
  EN/FR/DE/IT/NL + 3 guide pages (pub to pptx, pub to word, open pub without publisher) → 20 pages.
- `tests/run_all.sh` (unit + SEO + e2e), `tests/run_ref.sh` (LibreOffice comparison, needs `SOFFICE`),
  `tests/fetch_corpus.sh`, `tests/convert.mjs` (CLI), `tests/dump.mjs` (model dump).

## Money path (projects/converter-money/PLAN.md)
Free single file. Pro batch (more than 5 files / "download all as ZIP") via the shared Gumroad licence. A school
or club with a folder of 200 old .pub newsletters is exactly the batch buyer. Not built yet: needs the Gumroad
product (his account) first.

## Going live needs (his yes)
1. Make ArvtekEarn/pub-convert public (the MPL file and the MIT rest are fine to publish).
2. GitHub Pages from `dist/` at https://arvtekearn.github.io/pub-convert/ (build: `python3 build.py`), add to the
   org sitemap / Search Console. ~10 min, no cost.
3. Optional: a test in real PowerPoint and Word on his PC with 2–3 of his own old .pub files (15 min), the one
   check we cannot do here.
