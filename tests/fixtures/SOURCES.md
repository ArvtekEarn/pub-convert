# Test files

`sh tests/fetch_corpus.sh` downloads them into `tests/fixtures/corpus/` (not in git). Downloaded files are untrusted:
only our parser and `python3 -I` scripts read them.

| Files | Source | Licence | Publisher versions |
|---|---|---|---|
| `poi-*.pub` (21 files) | Apache POI `test-data/publisher` | Apache-2.0 | 98 (`Sample98`), 2000 (`Sample2000`), 2002/2003 (most), 2010 (`*_2010`) |
| `lo-fdo59355-1.pub` | LibreOffice core `writerperfect/qa/unit/data/draw/libmspub/pass` | MPL-2.0 | 97 (not supported: clear message) |
| `tika-testPUBLISHER.pub` | Apache Tika test documents | Apache-2.0 | 2002/2003 |
| `fuzz/poi-fuzz-*.pub` (3) | Apache POI clusterfuzz cases | Apache-2.0 | broken on purpose: must fail cleanly |

Not used: LibreOffice's `EDB-*.pub` (exploit-db samples, stored encrypted by LibreOffice so virus scanners ignore them).
Publisher 2007/2013/2016/2019/2021/365 write the same format as 2002/2003 (version byte 0x2C), as 2010 does; no public
sample from those versions was found with a clear licence.

`small/` (in git, for unit tests): `poi-Sample.pub`, `poi-Sample98.pub`, `poi-Simple.pub` from Apache POI (Apache-2.0).
