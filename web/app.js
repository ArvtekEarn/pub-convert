import { parsePub, PubError } from './lib/pub.js';
import { toPptx, toDocx, toText, parasText } from './lib/ooxml.js';

const T = window.T;
const $ = (id) => document.getElementById(id);
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
function save(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}

const NOTE_KEYS = ['linked', 'autoshape', 'metafile', 'gradient', 'columns', 'sides', 'table', 'lostimage'];
const inch = (emu) => emu / 914400;
const fmt = (emu) => (T.lang === 'en' ? inch(emu).toFixed(2) + ' in' : (emu / 360000).toFixed(1).replace('.', T.lang === 'en' ? '.' : ',') + ' cm');

/** Simple SVG preview of a page: boxes, fills, text (first lines), PNG/JPEG pictures; metafile pictures as grey boxes. */
function previewSvg(doc, page, urls) {
  const W = doc.width, H = doc.height, k = 72 / 914400; // points
  const parts = [`<rect width="${W * k}" height="${H * k}" fill="${page.background || '#fff'}"/>`];
  for (const s of page.shapes) {
    const x = s.x * k, y = s.y * k, w = s.w * k, h = s.h * k;
    const tr = s.rot ? ` transform="rotate(${s.rot} ${x + w / 2} ${y + h / 2})"` : '';
    const stroke = s.line ? ` stroke="${s.line.color}" stroke-width="${Math.max(0.5, s.line.w * k)}"` : '';
    if (s.kind === 'line') { parts.push(`<line x1="${s.flipH ? x + w : x}" y1="${s.flipV ? y + h : y}" x2="${s.flipH ? x : x + w}" y2="${s.flipV ? y : y + h}" stroke="${s.line?.color || '#000'}" stroke-width="${Math.max(0.5, (s.line?.w || 9525) * k)}"${tr}/>`); continue; }
    if (s.kind === 'ellipse') { parts.push(`<ellipse cx="${x + w / 2}" cy="${y + h / 2}" rx="${w / 2}" ry="${h / 2}" fill="${s.fill || 'none'}"${stroke}${tr}/>`); continue; }
    if (s.kind === 'picture') {
      const u = urls.get(s.img);
      parts.push(u ? `<image href="${u}" x="${x}" y="${y}" width="${w}" height="${h}" preserveAspectRatio="none"${tr}/>` : `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#e3e3e8"${tr}/><text x="${x + 4}" y="${y + 12}" font-size="9" fill="#888">${esc(T.picture)}</text>`);
      continue;
    }
    if (s.fill || s.line) parts.push(`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${s.fill || 'none'}"${stroke}${tr}/>`);
    if (s.kind === 'table' && s.table) {
      let yy = y; const cw = s.table.colW.map((c) => c * k);
      for (let r = 0; r < s.table.rows; r++) { const rh = s.table.rowH[r] * k; let xx = x; for (let c = 0; c < s.table.cols; c++) { parts.push(`<rect x="${xx}" y="${yy}" width="${cw[c]}" height="${rh}" fill="none" stroke="#999" stroke-width="0.5"/>`); xx += cw[c]; } yy += rh; }
    }
    const paras = s.paras || (s.table ? s.table.cellParas.flat() : null);
    if (paras) {
      let yy = y + 2, lines = [];
      for (const p of paras) {
        const r = p.runs.find((r) => r.text.trim()) || p.runs[0];
        const size = r?.sizePt || 10;
        for (const line of parasText([p]).split('\n')) {
          yy += size * 1.15;
          if (yy > y + h + size) break;
          const anchor = p.align === 'ctr' ? 'middle' : p.align === 'r' ? 'end' : 'start';
          const tx = anchor === 'middle' ? x + w / 2 : anchor === 'end' ? x + w - 4 : x + 4;
          lines.push(`<text x="${tx}" y="${yy}" font-size="${size}" text-anchor="${anchor}" fill="${r?.color || '#000'}" font-family="${esc(r?.font || 'serif')}, serif"${r?.bold ? ' font-weight="bold"' : ''}${r?.italic ? ' font-style="italic"' : ''}>${esc(line.replace(/\t/g, '  '))}</text>`);
        }
      }
      parts.push(`<g clip-path="url(#c${s.seq})"${tr}><clipPath id="c${s.seq}"><rect x="${x}" y="${y}" width="${w}" height="${h + 4}"/></clipPath>${lines.join('')}</g>`);
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W * k} ${H * k}" role="img">${parts.join('')}</svg>`;
}

async function add(file) {
  const div = document.createElement('div');
  div.className = 'file';
  div.innerHTML = `<h3>${esc(file.name)}</h3><p class="small msg">${esc(T.working)}</p>`;
  $('files').appendChild(div);
  let doc;
  try { doc = await parsePub(new Uint8Array(await file.arrayBuffer())); }
  catch (e) {
    const code = e instanceof PubError ? e.code : 'damaged';
    div.querySelector('.msg').outerHTML = `<p class="err">${esc(T['err_' + code] || T.err_damaged)}</p><p class="small">${esc(e.message)}</p>`;
    return;
  }
  const base = file.name.replace(/\.pub$/i, '') || 'publication';
  const count = (k) => doc.pages.reduce((a, p) => a + p.shapes.filter((s) => s.kind === k).length, 0);
  const notes = NOTE_KEYS.filter((k) => doc.notes.has(k)).map((k) => `<li>${esc(T['note_' + k])}</li>`).join('');
  const always = `<li>${esc(T.note_always)}</li>`;
  const ver = doc.version === '2k' ? 'Publisher 98/2000' : 'Publisher 2002+';
  div.innerHTML = `<h3>${esc(file.name)}</h3>
    <p class="small">${ver} · ${doc.pages.length} ${esc(T.pages_n)} · ${fmt(doc.width)} × ${fmt(doc.height)} · ${count('text')} ${esc(T.boxes_n)} · ${count('picture')} ${esc(T.pictures_n)}${count('table') ? ` · ${count('table')} ${esc(T.tables_n)}` : ''}</p>
    <div class="pages"></div>
    <div class="pv"><figure><div class="svg"></div><figcaption>${esc(T.preview)}</figcaption></figure></div>
    <ul class="notes warn">${notes}${always}</ul>
    <button class="btn" data-k="pptx">PowerPoint (.pptx)</button>
    <button class="btn alt" data-k="docx">Word (.docx)</button>
    <button class="btn alt" data-k="txt">${esc(T.text_only)} (.txt)</button>
    <p class="small msg"></p>`;
  const urls = new Map();
  doc.images.forEach((im, i) => { if (im && (im.type === 'png' || im.type === 'jpeg')) urls.set(i + 1, URL.createObjectURL(new Blob([im.data], { type: 'image/' + im.type }))); });
  const show = (i) => {
    div.querySelector('.svg').innerHTML = doc.pages[i] ? previewSvg(doc, doc.pages[i], urls) : '';
    div.querySelectorAll('.pages button').forEach((b, j) => b.setAttribute('aria-pressed', String(j === i)));
  };
  if (doc.pages.length > 1) div.querySelector('.pages').innerHTML = doc.pages.map((_, i) => `<button type="button">${i + 1}</button>`).join('');
  div.querySelectorAll('.pages button').forEach((b, i) => b.addEventListener('click', () => show(i)));
  show(0);
  const actions = {
    pptx: async () => save(await toPptx(doc, { title: base }), base + '.pptx'),
    docx: async () => save(await toDocx(doc, { title: base }), base + '.docx'),
    txt: async () => save(new Blob([toText(doc)], { type: 'text/plain;charset=utf-8' }), base + '.txt'),
  };
  div.querySelectorAll('button[data-k]').forEach((b) => b.addEventListener('click', async () => {
    const msg = div.querySelector('.msg');
    b.disabled = true; msg.textContent = T.working;
    try { await actions[b.dataset.k](); msg.textContent = ''; } catch (e) { console.error(e); msg.textContent = T.err_damaged + ' (' + e.message + ')'; }
    b.disabled = false;
  }));
}

const addAll = (fl) => { for (const f of fl) add(f); };
$('pick').addEventListener('change', (e) => addAll(e.target.files));
const drop = $('drop');
drop.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('over'); });
drop.addEventListener('dragleave', () => drop.classList.remove('over'));
drop.addEventListener('drop', (e) => { e.preventDefault(); drop.classList.remove('over'); addAll(e.dataTransfer.files); });
