// node tests/convert.mjs in.pub outdir  -> outdir/<name>.pptx .docx .txt (+ .json summary)
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { basename, join } from 'node:path';
import { parsePub } from '../lib/pub.js';
import { toPptx, toDocx, toText } from '../lib/ooxml.js';
const [, , out, ...files] = process.argv;
mkdirSync(out, { recursive: true });
for (const f of files) {
  const b = basename(f, '.pub');
  try {
    const d = await parsePub(new Uint8Array(readFileSync(f)));
    writeFileSync(join(out, b + '.pptx'), Buffer.from(await (await toPptx(d)).arrayBuffer()));
    writeFileSync(join(out, b + '.docx'), Buffer.from(await (await toDocx(d)).arrayBuffer()));
    writeFileSync(join(out, b + '.txt'), toText(d));
    const sum = { version: d.version, width: d.width, height: d.height, notes: [...d.notes],
      pages: d.pages.map((p) => ({ text: p.shapes.filter((s) => s.kind === 'text').length, pictures: p.shapes.filter((s) => s.kind === 'picture').length, tables: p.shapes.filter((s) => s.kind === 'table').length, other: p.shapes.filter((s) => !['text', 'picture', 'table'].includes(s.kind)).length })) };
    writeFileSync(join(out, b + '.json'), JSON.stringify(sum));
    console.log('ok', b);
  } catch (e) { writeFileSync(join(out, b + '.json'), JSON.stringify({ error: e.code || 'error', message: e.message })); console.log('ERR', b, e.code, e.message); }
}
