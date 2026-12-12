// node --test tests/   (Node 20). Uses the small fixtures in tests/fixtures/small (Apache POI test data, Apache-2.0).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { parsePub, PubError, splitStory } from '../lib/pub.js';
import { openCfb, isCfb } from '../lib/cfb.js';
import { toPptx, toDocx, toText, parasText, readingOrder, slideScale } from '../lib/ooxml.js';
import { readZipDirectory, entryBlob } from '../lib/zip.js';

const fx = (n) => new Uint8Array(readFileSync(new URL(`./fixtures/small/${n}`, import.meta.url)));
const text = (s) => parasText(s.paras);
const IN = 914400;

test('CFB reader lists the Publisher streams', () => {
  const c = openCfb(fx('poi-Sample.pub'));
  for (const p of ['Contents', 'Quill/QuillSub/CONTENTS', 'Escher/EscherStm']) assert.ok(c.has(p), p);
  assert.equal(c.read('Contents')[0], 0xe8);
  assert.equal(isCfb(new Uint8Array(600)), false);
});

test('Publisher 2002+ file: page size, pages, text boxes with position, text and style', async () => {
  const d = await parsePub(fx('poi-Sample.pub'));
  assert.equal(d.version, '2k2');
  assert.ok(Math.abs(d.width / IN - 8.27) < 0.01 && Math.abs(d.height / IN - 11.69) < 0.01);
  assert.equal(d.pages.length, 2);
  const [a, b] = d.pages[0].shapes;
  assert.equal(text(a), 'This is some text on the first page\nIt’s in times new roman, font size 10, all normal');
  assert.ok(Math.abs(a.x / IN - 1.18) < 0.01 && Math.abs(a.y / IN - 0.98) < 0.01, `${a.x / IN},${a.y / IN}`);
  assert.deepEqual([a.paras[0].runs[0].font, a.paras[0].runs[0].sizePt, a.paras[0].runs[0].bold], ['Times New Roman', 10, false]);
  assert.ok(text(b).startsWith('This is in bold and italic\nIt’s Arial, 20 point font'));
  const r = b.paras[0].runs[0];
  assert.deepEqual([r.font, r.sizePt, r.bold, r.italic], ['Arial', 20, true, true]);
  const p2 = d.pages[1].shapes;
  assert.deepEqual(p2.map((s) => s.kind), ['text', 'table', 'rect', 'text', 'text']);
  const t = p2[1].table;
  assert.deepEqual([t.rows, t.cols], [3, 2]);
  assert.deepEqual(t.cellParas.map((c) => parasText(c).trim()), ['Table on page 2', 'Top right', 'P2 table left', 'P2 table right', 'Bottom Left', 'Bottom Right']);
  // the hyperlink field marker "#" is dropped
  assert.ok(text(p2[3]).includes('\nThis is a link to Apache POI\n'), text(p2[3]));
});

test('plain text matches Apache POI\'s expected text (same lines, same order)', async () => {
  const d = await parsePub(fx('poi-Sample.pub'));
  const lines = toText(d).split('\n').map((l) => l.trim()).filter((l) => l && !/^--- \d+ ---$/.test(l));
  // Sample.txt from Apache POI test-data, with the table's tab-separated rows split into cells
  const want = ['This is some text on the first page', 'It’s in times new roman, font size 10, all normal', 'This is in bold and italic',
    'It’s Arial, 20 point font', 'It’s in the second textbox on the first page', 'This is the second page', 'It is also times new roman, 10 point',
    'Table on page 2', 'Top right', 'P2 table left', 'P2 table right', 'Bottom Left', 'Bottom Right', 'This text is on page two',
    'This is a link to Apache POI', 'More normal text', 'Link to a file', 'More text, more hyperlinks', 'email link', 'Final hyperlink', 'Within doc to page 1'];
  assert.deepEqual(lines, want);
});

test('Publisher 98 file (2k format) is read', async () => {
  const d = await parsePub(fx('poi-Sample98.pub'));
  assert.equal(d.version, '2k');
  assert.equal(d.pages.length, 2);
  assert.equal(d.pages[0].shapes.filter((s) => s.kind === 'text').length, 2);
  assert.ok(text(d.pages[0].shapes[0]).startsWith('This is some text on the first page'));
  assert.equal(d.pages[0].shapes[1].paras[0].runs[0].bold, true);
  // the 2k table is not placed: its text goes to the end of the text output
  assert.ok(d.unplacedTextIds.length === 1 && toText(d).includes('Bottom Right'));
});

test('bad input gives a clear error code', async () => {
  const code = async (u8) => { try { await parsePub(u8); return 'ok'; } catch (e) { assert.ok(e instanceof PubError, String(e)); return e.code; } };
  assert.equal(await code(new TextEncoder().encode('hello world, not a publisher file at all')), 'notpub');
  assert.equal(await code(new Uint8Array([0xe8, 0xac, 0x10, 0, 1, 2, 3, 4, 5, 6])), 'old');
  const trunc = fx('poi-Sample.pub').slice(0, 20000);
  assert.ok(['damaged', 'notpub'].includes(await code(trunc)));
});

test('corrupted files never hang or crash with a non-PubError (2,000 mutations)', async () => {
  let seed = 12345;
  const rnd = () => ((seed = (seed * 1103515245 + 12345) >>> 0) / 2 ** 32);
  const base = [fx('poi-Sample.pub'), fx('poi-Sample98.pub'), fx('poi-Simple.pub')];
  let ok = 0, failed = 0;
  for (let i = 0; i < 2000; i++) {
    const src = base[i % 3];
    const u8 = src.slice(0, rnd() < 0.2 ? Math.floor(rnd() * src.length) : src.length);
    const n = 1 + Math.floor(rnd() * 20);
    for (let k = 0; k < n; k++) u8[512 + Math.floor(rnd() * Math.max(1, u8.length - 512))] = Math.floor(rnd() * 256);
    try { const d = await parsePub(u8); await toPptx(d); ok++; } catch (e) { assert.ok(e instanceof PubError, `mutation ${i}: ${e.stack}`); failed++; }
  }
  assert.equal(ok + failed, 2000);
});

test('PPTX: valid package, one slide per page, page size kept', async () => {
  const d = await parsePub(fx('poi-Sample.pub'));
  const z = await toPptx(d);
  const dir = await readZipDirectory(z);
  const names = dir.map((e) => e.name);
  assert.equal(names[0], '[Content_Types].xml');
  for (const n of ['ppt/presentation.xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/theme/theme1.xml']) assert.ok(names.includes(n), n);
  const pres = await (await entryBlob(z, dir.find((e) => e.name === 'ppt/presentation.xml'))).text();
  assert.match(pres, new RegExp(`<p:sldSz cx="${d.width}" cy="${d.height}"/>`));
  const s1 = await (await entryBlob(z, dir.find((e) => e.name === 'ppt/slides/slide1.xml'))).text();
  assert.equal((s1.match(/txBox="1"/g) || []).length, 2);
  assert.match(s1, /<a:latin typeface="Arial"\/>/);
});

test('DOCX: valid package with the text and the table', async () => {
  const d = await parsePub(fx('poi-Sample.pub'));
  const z = await toDocx(d);
  const dir = await readZipDirectory(z);
  const doc = await (await entryBlob(z, dir.find((e) => e.name === 'word/document.xml'))).text();
  assert.match(doc, /This is in bold and italic/);
  assert.equal((doc.match(/<w:tbl>/g) || []).length, 1);
  assert.match(doc, /<w:br w:type="page"\/>/);
});

test('linked story split: pieces keep every character, in order', () => {
  const runs = (t) => [{ text: t, sizePt: 10 }];
  const story = Array.from({ length: 30 }, (_, i) => ({ runs: runs(`Paragraph ${i} ` + 'word '.repeat(20 + (i % 7))) }));
  const box = (x) => ({ x, y: 0, w: 2 * IN, h: 2 * IN, paras: story });
  const boxes = [box(0), box(3 * IN), box(6 * IN)];
  splitStory(boxes);
  const all = boxes.flatMap((b) => b.paras).map((p) => p.runs.map((r) => r.text).join('')).join('');
  assert.equal(all, story.map((p) => p.runs[0].text).join(''));
  assert.ok(boxes.every((b) => b.paras.length > 0));
  assert.ok(boxes[0].story === story && boxes[1].storyCont);
});

test('reading order: bands top to bottom, left to right inside a band', () => {
  const s = (x, y, h = 10) => ({ kind: 'text', x, y, w: 10, h, id: `${x},${y}` });
  const order = readingOrder([s(50, 0), s(0, 100), s(0, 0), s(50, 102)]).map((x) => x.id);
  assert.deepEqual(order, ['0,0', '50,0', '0,100', '50,102']);
});

test('slide size is clamped to PowerPoint\'s 1–56 inch range', () => {
  assert.equal(slideScale({ width: 8 * IN, height: 11 * IN }), 1);
  assert.ok(Math.abs(slideScale({ width: 112 * IN, height: 20 * IN }) - 0.5) < 1e-9);
});
