# Publisher .pub → PowerPoint · Word (in your browser)

Free converter for Microsoft Publisher files: an editable PowerPoint with one slide per page and every text box kept
whole at its place, a Word document with the text in reading order, or plain text. Runs entirely in the browser;
nothing is uploaded. Publisher 98 to Microsoft 365.

- Build the site: `python3 build.py` → `dist/` (EN/FR/DE/IT/NL).
- CLI: `node tests/convert.mjs outdir file.pub ...`
- Tests: `sh tests/run_all.sh`; corpus: `sh tests/fetch_corpus.sh`; LibreOffice comparison: `SOFFICE=... sh tests/run_ref.sh`.

See SPEC.md for scope and coverage. Licences: lib/pub.js MPL-2.0 (port of libmspub), the rest MIT. See NOTICE.
Not affiliated with Microsoft.
