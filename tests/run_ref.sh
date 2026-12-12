#!/bin/sh
# Reference comparison: convert the corpus with our code (tests/convert.mjs) and with LibreOffice (libmspub) to ODG,
# then compare page size, pages and every text box (position + text): tests/check_ref.py. Optional PDFs for eyeballing.
# Usage: SOFFICE=/path/to/soffice sh tests/run_ref.sh   (corpus from tests/fetch_corpus.sh)
set -e
cd "$(dirname "$0")/.."
out=${OUT:-/tmp/pubconv-ours}; ref=${REF:-/tmp/pubconv-ref}
mkdir -p "$out" "$ref"
node tests/convert.mjs "$out" tests/fixtures/corpus/*.pub >/dev/null
"$SOFFICE" --headless -env:UserInstallation=file:///tmp/pubconv-lo --convert-to odg --outdir "$ref" tests/fixtures/corpus/*.pub >/dev/null 2>&1
python3 -I tests/check_ref.py "$out" "$ref"
