// Print the page model of .pub files: node tests/dump.mjs file.pub [...] [--json]
import { readFileSync } from 'node:fs';
import { parsePub } from '../lib/pub.js';
const json = process.argv.includes('--json');
for (const f of process.argv.slice(2).filter((a) => !a.startsWith('--'))) {
  try {
    const d = await parsePub(new Uint8Array(readFileSync(f)));
    const E = (v) => (v / 914400).toFixed(2);
    console.log(`${f.split('/').pop()}: v${d.version} ${E(d.width)}x${E(d.height)}in, ${d.pages.length} pages, ${d.images.filter(Boolean).length} images, notes=${[...d.notes]} unplacedText=${d.unplacedTextIds.length}`);
    if (json) for (const p of d.pages) for (const s of p.shapes) {
      const t = s.paras ? s.paras.map((p) => p.runs.map((r) => r.text).join('')).join(' | ').slice(0, 70) : '';
      const r0 = s.paras?.[0]?.runs?.[0];
      console.log(`  p${p.index} ${s.kind.padEnd(7)} ${E(s.x)},${E(s.y)} ${E(s.w)}x${E(s.h)} rot${s.rot} ${s.fill || ''} ${s.master ? 'M' : ''} ${r0 ? `[${r0.font} ${r0.sizePt} ${r0.color}${r0.bold ? ' b' : ''}${r0.italic ? ' i' : ''}]` : ''} ${s.img ? 'img' + s.img : ''} ${JSON.stringify(t)}`);
    }
  } catch (e) { console.log(`${f.split('/').pop()}: ERROR ${e.code || ''} ${e.message}`); }
}
