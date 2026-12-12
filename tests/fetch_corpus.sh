#!/bin/sh
# Fetch the public .pub test corpus into tests/fixtures/corpus (untrusted data: own dir, read only by our parser
# and by python -I). Sources and licences in tests/fixtures/SOURCES.md.
set -e
cd "$(dirname "$0")"
dst=fixtures/corpus; mkdir -p $dst
POI=https://raw.githubusercontent.com/apache/poi/trunk/test-data/publisher
LO=https://raw.githubusercontent.com/LibreOffice/core/master/writerperfect/qa/unit/data/draw/libmspub
TIKA=https://raw.githubusercontent.com/apache/tika/main/tika-parsers/tika-parsers-standard/tika-parsers-standard-modules/tika-parser-microsoft-module/src/test/resources/test-documents
for f in 51318 60685 LinkAt0And10 LinkAt10 LinkAt10And20And30 LinkAt10And20And30And40 LinkAt10Longer LinkAt20 Sample Sample2 \
  Sample2000 Sample2_2010 Sample3 Sample3_2010 Sample4 Sample4_2010 Sample98 SampleBrochure SampleNewsletter Sample_2010 Simple; do
  [ -s $dst/poi-$f.pub ] || curl -sfL "$POI/$f.pub" -o $dst/poi-$f.pub
done
for f in fdo59355-1; do
  [ -s $dst/lo-$f.pub ] || curl -sfL "$LO/pass/$f.pub" -o $dst/lo-$f.pub
done
[ -s $dst/tika-testPUBLISHER.pub ] || curl -sfL "$TIKA/testPUBLISHER.pub" -o $dst/tika-testPUBLISHER.pub
# fuzz cases: must fail cleanly, never hang
mkdir -p fixtures/fuzz
for f in 4701121678278656 4918886059278336 6325615354773504; do
  [ -s fixtures/fuzz/poi-fuzz-$f.pub ] || curl -sfL "$POI/clusterfuzz-testcase-minimized-POIHPBFFuzzer-$f.pub" -o fixtures/fuzz/poi-fuzz-$f.pub
done
ls $dst | wc -l
