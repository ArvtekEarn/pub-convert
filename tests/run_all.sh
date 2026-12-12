#!/bin/sh
# Full check: unit tests (incl. 2,000 corrupted files), build + SEO check, Chromium e2e on the small fixtures.
# With CORPUS=tests/fixtures/corpus (sh tests/fetch_corpus.sh first): e2e on the whole corpus.
# With SOFFICE=/path/to/soffice: compare every corpus file with LibreOffice's own import (tests/run_ref.sh).
# Needs node 20, python3 with python-pptx, python-docx, playwright. Untrusted inputs: Python runs with -I.
set -e
cd "$(dirname "$0")/.."
node --test tests/ >/dev/null && echo "unit ok"
python3 build.py >/dev/null && python3 tests/seo_check.py
python3 -I tests/e2e.py
if [ -n "$SOFFICE" ]; then sh tests/run_ref.sh; fi
