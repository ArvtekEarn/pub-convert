// Microsoft Publisher (.pub) reader: Publisher 98/2000 ("2k") and Publisher 2002-2021 / Microsoft 365 ("2k2").
// Produces a page model: page size, pages, and for each page its shapes (text boxes with paragraphs and runs,
// pictures, rectangles, ellipses, lines, tables) with their position on the page in EMU.
//
// This file is a JavaScript port of parts of libmspub (https://git.libreoffice.org/libmspub),
// MSPUBParser.cpp, MSPUBParser2k.cpp, MSPUBCollector.cpp, ColorReference.cpp and the header constants.
// libmspub is subject to the Mozilla Public License, v. 2.0, and so is this file.
// This Source Code Form is subject to the terms of the Mozilla Public License, v. 2.0. If a copy of the MPL
// was not distributed with this file, You can obtain one at http://mozilla.org/MPL/2.0/.

import { openCfb, isCfb, CfbError } from './cfb.js';

export class PubError extends Error {
  constructor(code, msg) { super(msg || code); this.code = code; }
}

export const EMU_PER_INCH = 914400;
const MAX_OPS = 5e6;

// ---------------------------------------------------------------- byte reader (never throws on overrun)
class R {
  constructor(u8) { this.u = u8; this.dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength); this.p = 0; this.ops = 0; }
  get len() { return this.u.length; }
  end() { return this.p >= this.u.length; }
  tick() { if (++this.ops > MAX_OPS) throw new PubError('damaged', 'structure loops (damaged file)'); }
  seek(p) { this.tick(); this.p = p; }
  u8() { const v = this.p < this.len ? this.u[this.p] : 0; this.p += 1; return v; }
  u16() { const v = this.p + 2 <= this.len ? this.dv.getUint16(this.p, true) : 0; this.p += 2; return v; }
  u32() { const v = this.p + 4 <= this.len ? this.dv.getUint32(this.p, true) : 0; this.p += 4; return v; }
  s32() { return this.u32() | 0; }
  bytes(n) { const o = this.p; this.p += n; return this.u.subarray(Math.min(o, this.len), Math.min(o + n, this.len)); }
  reading(until) { this.tick(); return this.p < this.len && this.p < until; }
}

// ---------------------------------------------------------------- Contents "blocks" (MSPUBParser::parseBlock)
const GENERAL_CONTAINER = 0x88, STRING_CONTAINER = 0xc0, TRAILER_DIRECTORY = 0x90, DUMMY = 0x78, SHAPE_SEQNUM = 0x70;
function blockLen(type) {
  switch (type) {
    case DUMMY: case 0x5: case 0x8: case 0xa: return 0;
    case 0x10: case 0x12: case 0x18: case 0x1a: case 0x07: return 2;
    case 0x20: case 0x22: case 0x58: case 0x68: case 0x70: case 0xb8: return 4;
    case 0x28: return 8;
    case 0x38: return 16;
    case 0x48: return 24;
    case STRING_CONTAINER: case 0x80: case 0x82: case GENERAL_CONTAINER: case 0x8a: case 0x90: case 0x98: case 0xa0: return -1;
  }
  return 0;
}
function block(r, skipHier = false) {
  const b = { start: r.p, id: r.u8(), type: r.u8(), data: 0, str: null };
  b.off = r.p;
  const len = blockLen(b.type);
  if (len < 0) {
    b.len = Math.max(4, r.u32());
    if (b.type === STRING_CONTAINER) b.str = r.bytes(b.len - 4);
    else if (skipHier) r.seek(b.off + b.len);
  } else {
    b.len = len;
    if (len === 2) b.data = r.u16();
    else if (len === 4) b.data = r.u32();
    else if (len > 4) r.seek(b.off + len);
  }
  return b;
}
const skip = (r, b) => r.seek(b.off + b.len);

// ---------------------------------------------------------------- colours (ColorReference, MSPUBParser2k)
const hex = (r, g, b) => '#' + [r, g, b].map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('');
function realColor(c, palette) {
  if (((c >>> 24) & 0xff) === 0x08) return palette[c & 0xffffff] || [0, 0, 0];
  return [c & 0xff, (c >>> 8) & 0xff, (c >>> 16) & 0xff];
}
/** ColorReference(c).getFinalColor(palette) -> [r,g,b] */
function finalColor(c, palette, base = c) {
  if (((c >>> 24) & 0xff) === 0x10) {
    const b = realColor(base, palette), kind = (c >>> 8) & 0xff, k = ((c >>> 16) & 0xff) / 255;
    if (kind === 1) return b.map((v) => v * k);
    if (kind === 2) return b.map((v) => v + (255 - v) * (1 - k));
    return [0, 0, 0];
  }
  return realColor(c, palette);
}
const PAL2K = [[0, 0, 0], [255, 255, 255], [255, 0, 0], [0, 255, 0], [0, 0, 255], [255, 255, 0], [0, 255, 255], [255, 0, 255],
  [128, 128, 128], [192, 192, 192], [128, 0, 0], [0, 128, 0], [0, 0, 128], [128, 128, 0], [0, 128, 128], [128, 0, 128],
  [255, 153, 51], [51, 0, 51], [0, 0, 153], [0, 153, 0], [153, 153, 0], [204, 102, 0], [153, 0, 0], [204, 153, 204],
  [102, 102, 255], [102, 255, 102], [255, 255, 153], [255, 204, 153], [255, 102, 102], [255, 153, 0], [0, 102, 255], [255, 204, 0],
  [153, 0, 51], [102, 51, 0], [66, 66, 66], [255, 153, 102], [153, 51, 0], [255, 102, 0], [51, 51, 0], [153, 204, 0],
  [255, 255, 153], [0, 51, 0], [51, 153, 102], [204, 255, 204], [0, 51, 102], [51, 204, 204], [204, 255, 255], [51, 102, 255],
  [0, 204, 255], [153, 204, 255], [51, 51, 153], [102, 102, 153], [153, 51, 102], [204, 153, 255], [51, 51, 51], [150, 150, 150]];
function color2kHex(h) {
  switch ((h >>> 24) & 0xff) {
    case 0x80: case 0x00: return PAL2K[h & 0xff] || [0, 0, 0];
    case 0x90: case 0x20: return [h & 0xff, (h >>> 8) & 0xff, (h >>> 16) & 0xff];
    default: return [0, 0, 0];
  }
}
function translate2k(ref) {
  const t = (ref >>> 24) & 0xff;
  if (t === 0xc0 || t === 0xe0) return ((ref & 0xff) | (0x08 << 24)) >>> 0;
  const c = color2kHex(ref);
  return (c[0] | (c[1] << 8) | (c[2] << 16)) >>> 0;
}

// ---------------------------------------------------------------- text helpers
function decodeText(units) {
  // Publisher control characters: 0x0D paragraph end, 0x0B line break, 0x09 tab, 0x0C column/page break,
  // 0x1E non-breaking hyphen, 0x1F optional hyphen; other C0 controls are field markers we drop.
  let s = '';
  for (const c of units) {
    if (c === 0x0d) continue;
    if (c === 0x0b || c === 0x0c) s += '\n';
    else if (c === 0x09) s += '\t';
    else if (c === 0x1e) s += '‑';
    else if (c === 0x1f) continue;
    else if (c < 0x20) continue;
    else s += String.fromCharCode(c);
  }
  return s;
}

const ALIGN = { 0: 'l', 1: 'r', 2: 'ctr', 6: 'just' };

// ---------------------------------------------------------------- Quill (text, styles, fonts)
function parseCharStyle(r, ctx) {
  const st = {};
  const o = r.p, len = r.u32();
  while (r.reading(o + len)) {
    const b = block(r, true);
    switch (b.id) {
      case 0x02: st.bold = true; break;
      case 0x03: st.italic = true; break;
      case 0x1e: st.underline = b.data; break;
      case 0x0c: st.sizeEmu = b.data; break;
      case 0x2e: st.colorIdx = b.data; break;
      case 0x44: { // colour index container
        r.seek(b.off + 4);
        while (r.reading(b.off + b.len)) { const s = block(r, true); if (s.id === 0x0) { st.colorIdx = s.data; break; } }
        skip(r, b); break;
      }
      case 0x24: { // font index container
        r.seek(b.off + 4);
        while (r.reading(b.off + b.len)) {
          const s = block(r, true);
          if (s.type === GENERAL_CONTAINER) { r.seek(s.off + 4); if (r.reading(s.off + s.len)) st.fontIdx = block(r, true).data; break; }
        }
        skip(r, b); break;
      }
      case 0x0f: st.superSub = b.data; break;
      case 0x13: st.smallCaps = true; break;
      case 0x14: st.allCaps = true; break;
    }
  }
  if (ctx.is2k) st.color2k = translate2k(st.colorIdx === undefined ? 0xffffffff : st.colorIdx);
  return st;
}
function parseParaStyle(r) {
  const st = {};
  const o = r.p, len = r.u32();
  while (r.reading(o + len)) {
    const b = block(r, true);
    switch (b.id) {
      case 0x04: st.align = ALIGN[b.data & 0xff] || 'l'; break;
      case 0x19: st.defChar = b.data; break;
      case 0x34:
        if (b.data & 1) st.lineSpacingPt = (b.data - 1) / 8 * 72 / EMU_PER_INCH;
        else if (b.data & 2) st.lineSpacingPct = (b.data - 2) / EMU_PER_INCH * 72 / 96;
        break;
      case 0x12: st.spaceBefore = b.data; break;
      case 0x13: st.spaceAfter = b.data; break;
      case 0x0c: st.firstIndent = b.data | 0; break;
      case 0x0d: st.leftIndent = b.data; break;
      case 0x0e: st.rightIndent = b.data; break;
      case 0x57: st.list = true; break;
    }
  }
  return st;
}
function parseStyleRuns(r, chunk, isPara, ctx) {
  const n = r.u16();
  r.seek(r.p + 6);
  const ends = [], offs = [];
  for (let i = 0; i < n; i++) ends.push(r.u32());
  for (let i = 0; i < n; i++) offs.push(r.u16());
  const out = [];
  for (let i = 0; i < n; i++) {
    r.seek(chunk.offset + offs[i]);
    out.push({ last: ends[i], style: isPara ? parseParaStyle(r) : parseCharStyle(r, ctx) });
  }
  return out;
}

function parseQuill(u8, ctx) {
  const r = new R(u8);
  const refs = [];
  const seenLists = new Set();
  let listOff = 0x18;
  while (listOff !== 0xffffffff && listOff < r.len) {
    r.seek(listOff + 2);
    const n = r.u16();
    listOff = r.u32();
    if (seenLists.has(listOff)) break;
    seenLists.add(listOff);
    for (let i = 0; i < n && !r.end(); i++) {
      r.u16();
      const name = String.fromCharCode(...r.bytes(4));
      const id = r.u16();
      r.seek(r.p + 4);
      r.bytes(4);
      refs.push({ name, id, offset: r.u32(), length: r.u32() });
    }
  }
  const lengths = [], ids = [], spans = [], paras = [], tcd = new Map();
  let text = null, stsh = 0;
  for (const c of refs) {
    r.seek(c.offset);
    switch (c.name) {
      case 'TEXT': text = c; break;
      case 'STRS': {
        const n = r.u32();
        r.seek(4 + c.offset + r.u32());
        for (let j = 0; j < n && !r.end(); j++) lengths.push(r.u32());
        break;
      }
      case 'SYID': { r.u32(); const n = r.u32(); for (let j = 0; j < n && !r.end(); j++) ids.push(r.u32()); break; }
      case 'PL  ': {
        const n = r.u32();
        r.seek(r.p + 8);
        for (let j = 0; j < n && !r.end(); j++) {
          const bo = r.p, len = Math.max(4, r.u32());
          while (r.reading(bo + len)) { const b = block(r, true); if (b.id === 0x01) ctx.textColors.push(b.data); }
          r.seek(bo + len);
        }
        break;
      }
      case 'FDPC': spans.push(...parseStyleRuns(r, c, false, ctx)); break;
      case 'FDPP': paras.push(...parseStyleRuns(r, c, true, ctx)); break;
      case 'STSH':
        if (stsh++ === 1) {
          r.u32();
          const n = Math.min(r.u32(), 10000);
          r.seek(r.p + 12);
          const offs = [];
          for (let i = 0; i < n; i++) offs.push(r.u32());
          for (let i = 0; i < n; i++) {
            r.seek(c.offset + 20 + offs[i]); r.u16();
            if (i % 2 === 0) ctx.defChar.push(parseCharStyle(r, ctx)); else ctx.defPara.push(parseParaStyle(r));
          }
        }
        break;
      case 'FONT': {
        r.u32();
        const n = Math.min(r.u32(), 10000);
        r.seek(r.p + 12 + 4 * n);
        for (let i = 0; i < n && !r.end(); i++) {
          const nl = r.u16();
          if (nl > 0) { const b = r.bytes(nl * 2); let s = ''; for (let k = 0; k + 1 < b.length; k += 2) s += String.fromCharCode(b[k] | (b[k + 1] << 8)); ctx.fonts.push(s.replace(/\0+$/, '')); }
          r.u32();
        }
        break;
      }
      case 'TCD ': {
        const n = r.u32() + 1;
        r.seek(c.offset + 0xc);
        const ends = [];
        for (let i = 0; i < n && i < 100000; i++) ends.push(r.u32() + (i !== n - 1 ? 2 : 0));
        tcd.set(c.id, ends);
        break;
      }
    }
  }
  if (!text) throw new PubError('notext', 'no TEXT chunk in the text stream');
  // Walk the text the way MSPUBParser::parseQuill does: spans and paragraphs end at absolute stream offsets.
  r.seek(text.offset);
  let read = 0, si = 0, pi = 0;
  for (let j = 0; j < ids.length && j < lengths.length; j++) {
    const outParas = [];
    let curSpans = [], units = [], allUnits = [];
    const pushSpan = () => { if (units.length) { curSpans.push({ units, style: spans[si]?.style || {} }); units = []; } };
    for (let k = 0; k < lengths[j] && pi < paras.length && si < spans.length; k++) {
      r.tick();
      const c = r.u16();
      units.push(c); allUnits.push(c);
      read += 2;
      if (read >= spans[si].last - text.offset) { pushSpan(); si++; }
      if (pi < paras.length && read >= paras[pi].last - text.offset) {
        if (units.length && si < spans.length) pushSpan(); else units = [];
        if (curSpans.length) outParas.push({ spans: curSpans, style: paras[pi].style });
        pi++; curSpans = [];
      }
    }
    if (units.length && si < spans.length) pushSpan();
    if (curSpans.length && pi < paras.length) outParas.push({ spans: curSpans, style: paras[pi].style });
    ctx.texts.set(ids[j], { paras: outParas, cellEnds: tcd.get(j) || null });
  }
}

// ---------------------------------------------------------------- Escher (shape geometry, pictures) for 2k2
const F = { DGG: 0xf000, BSTORE: 0xf001, DG: 0xf002, SPGR: 0xf003, SP: 0xf004, CDATA: 0xf011, CANCHOR: 0xf010, CHANCHOR: 0xf00f,
  FOPT: 0xf00b, TFOPT: 0xf122, FSP: 0xf00a, FSPGR: 0xf009 };
const BLIP = { 0xf01e: 'png', 0xf01d: 'jpeg', 0xf02a: 'jpeg', 0xf01f: 'bmp', 0xf01a: 'emf', 0xf01b: 'wmf', 0xf01c: 'pict', 0xf029: 'tiff' };
function econt(r) { const c = { initial: r.u16(), type: r.u16() }; c.len = r.u32(); c.off = r.p; return c; }
const etail = (t) => (t === F.DGG || t === F.DG ? 4 : 0);
function efind(r, parent, types) {
  while (r.reading(parent.off + parent.len)) {
    const c = econt(r);
    if (types.includes(c.type)) return c;
    r.seek(c.off + c.len + etail(c.type));
  }
  return null;
}
function evalues(r, c) {
  const out = new Map();
  r.seek(c.off + (c.type === F.CANCHOR || c.type === F.CDATA ? 4 : 0));
  while (r.reading(c.off + c.len)) { const id = r.u16(); out.set(id, r.u32()); }
  return out;
}
function efopt(r, c) {
  const out = new Map();
  r.seek(c.off);
  const n = c.initial >> 4;
  for (let i = 0; i < n && r.reading(c.off + c.len); i++) { const id = r.u16(); out.set(id, r.u32()); }
  return out;
}

async function inflateRaw(u8) {
  const ds = new DecompressionStream('deflate-raw');
  const w = ds.writable.getWriter();
  w.write(u8).catch(() => {}); w.close().catch(() => {});
  const chunks = [];
  const rd = ds.readable.getReader();
  let n = 0;
  try {
    for (;;) { const { done, value } = await rd.read(); if (done) break; chunks.push(value); n += value.length; if (n > 200e6) throw new Error('too big'); }
  } catch { if (!n) return null; }
  const out = new Uint8Array(n); let p = 0;
  for (const c of chunks) { out.set(c, p); p += c.length; }
  return out;
}

async function parseEscherDelay(u8, images) {
  const r = new R(u8);
  while (r.reading(r.len)) {
    const c = econt(r);
    if (c.len <= 0 && c.type === 0) break;
    const type = BLIP[c.type];
    if (type) {
      const inst = c.initial >> 4;
      let one = true, start = 0x11;
      if (type === 'wmf') { one = inst === 0x216; start = 0x34; }
      else if (type === 'emf') { one = inst === 0x3d4; start = 0x34; }
      else if (type === 'png') one = inst === 0x6e0;
      else if (c.type === 0xf01d) one = inst === 0x46a || inst === 0x6e2;
      else if (c.type === 0xf02a) { one = inst === 0x46b || inst === 0x6e3; start = 33; }
      else if (type === 'bmp') one = inst === 0x7a8;
      else if (type === 'tiff') one = inst === 0x6e4;
      start += one ? 0 : 0x10;
      let data = u8.subarray(Math.min(c.off + start, u8.length), Math.min(c.off + c.len, u8.length)).slice();
      if (type === 'wmf' || type === 'emf') {
        const comp = u8[c.off + start - 4]; // metafile header fCompression: 0 deflate, 0xFE none
        if (comp === 0xfe) data = u8.subarray(c.off + start - 2, Math.min(c.off + c.len, u8.length)).slice();
        else data = await inflateRaw(data);
      } else if (type === 'bmp' && data.length >= 0x32) {
        const dv = new DataView(data.buffer);
        const bpp = dv.getUint16(0x0e, true);
        let nPal = dv.getUint32(0x20, true);
        if (!nPal && bpp <= 8) nPal = 1 << bpp;
        const out = new Uint8Array(data.length + 14), ov = new DataView(out.buffer);
        out[0] = 0x42; out[1] = 0x4d; ov.setUint32(2, data.length + 14, true); ov.setUint32(10, 14 + dv.getUint32(0, true) + 4 * nPal, true);
        out.set(data, 14); data = out;
      }
      images.push(data && data.length ? { type, data } : null);
    } else images.push(null);
    r.seek(c.off + c.len);
  }
}

function parseEscher(u8, ctx) {
  const r = new R(u8);
  const root = { off: 0, len: u8.length };
  const delayIdx = [];
  const dgg = efind(r, root, [F.DGG]);
  if (dgg) {
    r.seek(dgg.off);
    const bsc = efind(r, dgg, [F.BSTORE]);
    if (bsc) {
      let k = 1;
      r.seek(bsc.off);
      while (r.reading(bsc.off + bsc.len)) {
        const b = r.p;
        r.seek(b + 10);
        const nz = r.u32() | r.u32() | r.u32() | r.u32();
        delayIdx.push(nz ? k++ : -1);
        r.seek(b + 44);
      }
    }
    r.seek(dgg.off + dgg.len + 4);
  }
  let order = 0;
  const shape = (sp, pcs, pga, groupStack) => {
    const thisPcs = { ...pcs };
    let defines = false, st = 1, flags = 0;
    r.seek(sp.off);
    const fspgr = efind(r, sp, [F.FSPGR]);
    if (fspgr) {
      r.seek(fspgr.off);
      const a = [r.s32(), r.s32(), r.s32(), r.s32()];
      Object.assign(pcs, { xs: Math.min(a[0], a[2]), ys: Math.min(a[1], a[3]), xe: Math.max(a[0], a[2]), ye: Math.max(a[1], a[3]) });
      defines = true;
    }
    r.seek(sp.off);
    const fsp = efind(r, sp, [F.FSP]);
    if (fsp) { st = fsp.initial >> 4; r.seek(fsp.off + 4); flags = r.u32(); }
    r.seek(sp.off);
    const cd = efind(r, sp, [F.CDATA]);
    if (!cd) return null;
    const seq = evalues(r, cd).get(0x6801);
    if (seq === undefined) return null;
    const isGroup = !!(flags & 1);
    const info = ctx.shape(seq);
    info.escher = true; info.st = st; info.flipV = !!(flags & 0x80); info.flipH = !!(flags & 0x40);
    info.isGroupLeader = isGroup;
    info.groupSeq = groupStack.length ? groupStack[groupStack.length - 1] : null;
    info.order = order++;
    r.seek(sp.off);
    const anchor = efind(r, sp, [F.CANCHOR, F.CHANCHOR]);
    let rotated90 = false;
    r.seek(sp.off);
    const fopt = efind(r, sp, [F.FOPT]);
    if (fopt) {
      const v = efopt(r, fopt);
      info.fopt = v;
      const px = v.get(0x4104);
      if (px !== undefined && px > 0 && px <= delayIdx.length && delayIdx[px - 1] >= 0) info.img = delayIdx[px - 1];
      const rot = v.get(0x0004);
      if (rot !== undefined) {
        let deg = ((rot | 0) / 65536) % 360; if (deg < 0) deg += 360;
        info.rot = deg;
        rotated90 = (deg >= 45 && deg < 135) || (deg >= 225 && deg < 315);
      }
      // fill
      const ft = v.get(0x0180) ?? 0;
      const fc = v.get(0x0181);
      const fsb = v.get(0x01bf);
      const skipIfNotBg = fsb !== undefined && (fsb & 0xf0) === 0;
      if (fc !== undefined && !skipIfNotBg && (ft === 0 || (ft >= 4 && ft <= 8))) {
        info.fill = { c: fc, alpha: v.has(0x0182) ? v.get(0x0182) / 0xffff : 1, gradient: ft >= 4 };
      }
      if (ft === 2 || ft === 3) { const bg = v.get(0x4186); if (bg > 0 && bg <= delayIdx.length && delayIdx[bg - 1] >= 0) info.img = info.img ?? delayIdx[bg - 1]; }
      // line
      const lf = v.get(0x01ff), gf = v.get(0x017f);
      const useLine = lf !== undefined && !((lf & (1 << 19)) && !(lf & (1 << 3))) && (gf === undefined || !(gf & (1 << 12)) || (gf & (1 << 28)));
      if (useLine && v.has(0x01c0)) info.line = { c: v.get(0x01c0), w: v.get(0x01cb) ?? 9525 };
      info.margins = [0x81, 0x82, 0x83, 0x84].map((k) => v.get(k) ?? 91440);
    }
    r.seek(sp.off);
    const tf = efind(r, sp, [F.TFOPT]);
    if (tf) {
      const v = evalues(r, tf);
      const cols = v.get(0x008c);
      if (cols > 1) info.columns = cols;
      const exists = (f) => f !== undefined && !((f & (1 << 19)) && !(f & (1 << 3)));
      if (!info.line && exists(v.get(0x01ff))) {
        // per-side borders (top, right, bottom, left): PowerPoint has one outline per shape, so the first side drawn is used
        const sides = [[0x0580, 0x058b, 0x05bf], [0x05c0, 0x05cb, 0x05ff], [0x0600, 0x060b, 0x063f], [0x0540, 0x054b, 0x057f]]
          .filter(([c, , f]) => v.has(c) && exists(v.get(f)));
        if (sides.length) { info.line = { c: v.get(sides[0][0]), w: v.get(sides[0][1]) ?? 9525 }; if (sides.length < 4) ctx.notes.add('sides'); }
      }
    }
    if (anchor) {
      let a;
      if (anchor.type === F.CANCHOR) {
        const v = evalues(r, anchor);
        a = [v.get(0x2001) | 0, v.get(0x2002) | 0, v.get(0x2003) | 0, v.get(0x2004) | 0];
      } else {
        r.seek(anchor.off);
        const cw = (thisPcs.xe - thisPcs.xs) || 1, ch = (thisPcs.ye - thisPcs.ys) || 1;
        const sx = (pga.xe - pga.xs) / cw, sy = (pga.ye - pga.ys) / ch;
        const v = [r.u32(), r.u32(), r.u32(), r.u32()];
        a = [(v[0] - thisPcs.xs) * sx + pga.xs, (v[1] - thisPcs.ys) * sy + pga.ys, (v[2] - thisPcs.xs) * sx + pga.xs, (v[3] - thisPcs.ys) * sy + pga.ys];
      }
      let c = { xs: Math.min(a[0], a[2]), ys: Math.min(a[1], a[3]), xe: Math.max(a[0], a[2]), ye: Math.max(a[1], a[3]) };
      if (rotated90) {
        const w = c.xe - c.xs, h = c.ye - c.ys, cx = c.xs + w / 2, cy = c.ys + h / 2;
        c = { xs: cx - h / 2, ys: cy - w / 2, xe: cx + h / 2, ye: cy + w / 2 };
      }
      info.coord = c;
      if (defines) Object.assign(pga, c);
    }
    return { seq, isGroup };
  };
  const group = (spgr, pcs, pga, groupStack, depth) => {
    if (depth > 100) return;
    pcs = { ...pcs }; pga = { ...pga };
    let leader = null;
    r.seek(spgr.off);
    for (;;) {
      const c = efind(r, spgr, [F.SPGR, F.SP]);
      if (!c) break;
      let next = c.off + c.len;
      if (c.type === F.SPGR) {
        group(c, pcs, pga, leader !== null ? [...groupStack, leader] : groupStack, depth + 1);
        next = Math.max(next, r.p);
      } else {
        const res = shape(c, pcs, pga, leader !== null ? [...groupStack, leader] : groupStack);
        if (res && res.isGroup && leader === null) leader = res.seq;
      }
      r.seek(next);
    }
  };
  for (;;) {
    const dg = efind(r, root, [F.DG]);
    if (!dg) break;
    for (;;) {
      const spgr = efind(r, dg, [F.SPGR]);
      if (!spgr) break;
      group(spgr, { xs: 0, ys: 0, xe: 0, ye: 0 }, { xs: 0, ys: 0, xe: 0, ye: 0 }, [], 0);
      r.seek(spgr.off + spgr.len);
    }
    r.seek(dg.off + dg.len + 4);
  }
}

// ---------------------------------------------------------------- Contents for 2k2
const CH = { SHAPE: 0x01, ALTSHAPE: 0x20, DOCUMENT: 0x44, PAGE: 0x43, PALETTE: 0x5c, GROUP: 0x30, LOGO: 0x31, TABLE: 0x10, CELLS: 0x63 };
function parseContents2k2(u8, ctx) {
  const r = new R(u8);
  r.seek(0x1a);
  const trailer = r.u32();
  r.seek(trailer);
  r.u32();
  const chunks = [];
  let seq = -1;
  for (let i = 0; i < 3; i++) {
    const part = block(r);
    if (part.type !== TRAILER_DIRECTORY) { if (part.len > 4) skip(r, part); continue; }
    while (r.reading(part.off + part.len)) {
      const b = block(r);
      seq++;
      if (b.type === GENERAL_CONTAINER) {
        let type = null, offset = null, parent = 0;
        while (r.reading(b.off + b.len)) {
          const s = block(r, true);
          if (s.id === 0x2) type = s.data; else if (s.id === 0x4) offset = s.data; else if (s.id === 0x5) parent = s.data;
        }
        if (type !== null && offset !== null) chunks.push({ type, offset, seq, parent });
      } else skip(r, b);
    }
  }
  const doc = chunks.find((c) => c.type === CH.DOCUMENT);
  if (!doc) throw new PubError('damaged', 'no document chunk');
  // palette
  for (const c of chunks.filter((c) => c.type === CH.PALETTE)) {
    r.seek(c.offset);
    const len = r.u32();
    while (r.reading(c.offset + len)) {
      const b = block(r);
      if (b.type === 0xa0) {
        while (r.reading(b.off + b.len)) {
          const s = block(r);
          if (s.type === GENERAL_CONTAINER) {
            while (r.reading(s.off + s.len)) { const e = block(r, true); if (e.id === 0x01) ctx.palette.push([e.data & 0xff, (e.data >> 8) & 0xff, (e.data >> 16) & 0xff]); }
          } else if (s.type === DUMMY) ctx.palette.push([0, 0, 0]);
          skip(r, s);
        }
      }
      skip(r, b);
    }
  }
  // shapes
  const cells = chunks.filter((c) => c.type === CH.CELLS);
  for (const c of chunks.filter((c) => [CH.SHAPE, CH.ALTSHAPE, CH.GROUP, CH.LOGO, CH.TABLE].includes(c.type))) {
    r.seek(c.offset);
    const len = r.u32();
    const info = ctx.shape(c.seq);
    info.chunkType = c.type;
    if (c.type === CH.ALTSHAPE) info.alt = true;
    let rows, cols, cellsSeq, rowcol;
    while (r.reading(c.offset + len)) {
      const b = block(r, true);
      if (b.id === 0x27) info.textId = b.data;
      else if (b.id === 0x35 && c.type !== CH.TABLE) info.valign = b.data;
      else if (c.type === CH.TABLE) {
        if (b.id === 0x6b) cellsSeq = b.data; else if (b.id === 0x66) rows = b.data; else if (b.id === 0x67) cols = b.data; else if (b.id === 0x6d) rowcol = b.off;
      }
    }
    if (c.type === CH.TABLE && rows && cols && rowcol !== undefined && rows * cols < 10000) {
      const t = { rows, cols, colW: [], rowH: [], cells: [] };
      r.seek(rowcol);
      const alen = r.u32();
      while (r.reading(rowcol + alen)) {
        const b = block(r, true);
        if (b.id === 0) {
          r.seek(b.off + 4);
          while (r.reading(b.off + b.len)) {
            const s = block(r, true);
            if (s.id === 0x02) { if (t.colW.length < cols) t.colW.push(s.data); else if (t.rowH.length < rows) t.rowH.push(s.data); }
          }
        }
      }
      const cc = cells.find((x) => x.seq === cellsSeq);
      if (cc) {
        r.seek(cc.offset);
        const clen = r.u32();
        while (r.reading(cc.offset + clen)) {
          const b = block(r, true);
          if (b.id === 0x02) {
            r.seek(b.off + 4);
            while (r.reading(b.off + b.len)) {
              const it = block(r, true);
              if (it.id === 0) {
                r.seek(it.off + 4);
                const cell = {};
                while (r.reading(it.off + it.len)) {
                  const s = block(r, true);
                  if (s.id === 1) cell.r0 = s.data; else if (s.id === 2) cell.r1 = s.data; else if (s.id === 3) cell.c0 = s.data; else if (s.id === 4) cell.c1 = s.data;
                }
                t.cells.push(cell);
              }
            }
          }
        }
      }
      if (t.colW.length === cols && t.rowH.length === rows) info.table = t;
    }
  }
  // document: size and page order
  r.seek(doc.offset);
  const dlen = r.u32();
  while (r.reading(doc.offset + dlen)) {
    const b = block(r);
    if (b.id === 0x12) {
      while (r.reading(b.off + b.len)) {
        const s = block(r, true);
        if (s.id === 0x1) ctx.width = s.data; else if (s.id === 0x2) ctx.height = s.data;
      }
    } else if (b.id === 0x2) {
      r.seek(b.off + 4);
      while (r.reading(b.off + b.len)) { const s = block(r, true); if (s.id === 0) ctx.pageOrder.push(s.data); }
    } else skip(r, b);
  }
  // pages
  const DUMMY_PAGES = [0x10d, 0x110, 0x113, 0x117];
  for (const c of chunks.filter((c) => c.type === CH.PAGE)) {
    r.seek(c.offset);
    const len = r.u32();
    const page = { seq: c.seq, shapes: [], master: false, masterSeq: null, bg: null, dummy: DUMMY_PAGES.includes(c.seq) };
    while (r.reading(c.offset + len)) {
      const b = block(r);
      if (b.id === 0xa) page.bg = b.data;
      else if (b.id === 0x2 && b.type !== STRING_CONTAINER) {
        while (r.reading(b.off + b.len)) { const s = block(r, true); if (s.type === SHAPE_SEQNUM) page.shapes.push(s.data); }
      } else if (b.id === 0xe && b.str) { if (b.str.some((x) => x)) page.master = true; }
      else if (b.id === 0xd) page.masterSeq = b.data;
      else skip(r, b);
    }
    ctx.pages.set(c.seq, page);
  }
}

// ---------------------------------------------------------------- Contents for 2k (Publisher 98 / 2000)
function parseContents2k(u8, ctx) {
  const r = new R(u8);
  r.seek(0x16);
  const trailer = r.u32();
  r.seek(trailer);
  const n = r.u16();
  const chunks = [];
  for (let i = 0; i < n && !r.end(); i++) {
    r.seek(r.p + 2);
    const id = r.u16(), parent = r.u16(), offset = r.u32();
    const back = r.p;
    r.seek(offset);
    const marker = r.u16();
    r.seek(back);
    chunks.push({ id, parent, offset, marker });
  }
  const doc = chunks.find((c) => c.marker === 0x15);
  if (!doc) throw new PubError('damaged', 'no document chunk');
  r.seek(doc.offset + 0x14);
  ctx.width = r.u32(); ctx.height = r.u32();
  for (const c of chunks.filter((c) => c.marker === 0x47)) {
    r.seek(c.offset + 0xa0);
    for (let j = 0; j < 8; j++) ctx.palette.push(color2kHex(r.u32()));
  }
  const dataChunks = chunks.filter((c) => c.marker === 0x21);
  for (const c of dataChunks) {
    r.seek(c.offset + 4);
    const size = r.u32();
    ctx.images.push(size > 0 && size <= u8.length ? { type: 'wmf', data: r.bytes(size).slice() } : null);
  }
  const pageIds = new Set(chunks.filter((c) => c.marker === 0x14).map((c) => c.id));
  const NOT_NORMAL = [0x116, 0x108, 0x10b, 0x10d, 0x119, 0x109];
  const byParent = new Map();
  for (const c of chunks) { if (!byParent.has(c.parent)) byParent.set(c.parent, []); byParent.get(c.parent).push(c); }
  const shapeMarkers = [0x00, 0x02, 0x04, 0x05, 0x06, 0x07, 0x08, 0x0f];
  let order = 0;
  const expanded = new Set();
  const visit = (c, page, groupSeq, depth) => {
    if (depth > 100) return;
    const info = ctx.shape(c.id + ':' + c.offset);
    info.page = page; info.order = order++; info.groupSeq = groupSeq;
    r.seek(c.offset + 4);
    const counterRot = r.u16();
    r.seek(c.offset + 6);
    const a = [r.s32(), r.s32(), r.s32(), r.s32()];
    info.coord = { xs: Math.min(a[0], a[2]), ys: Math.min(a[1], a[3]), xe: Math.max(a[0], a[2]), ye: Math.max(a[1], a[3]) };
    const m = c.marker;
    if (m === 0x0f) {
      info.isGroupLeader = true;
      if (expanded.has(c.id)) return;
      expanded.add(c.id);
      for (const ch of byParent.get(c.id) || []) if (shapeMarkers.includes(ch.marker)) visit(ch, page, info.seq, depth + 1);
      return;
    }
    if (m !== 0x04 && counterRot) { let d = 360 - counterRot / 10; d %= 360; info.rot = d; }
    if (m === 0x04) { info.st = 20; r.seek(c.offset + 0x41); const f = r.u8(); info.flipV = !!(f & 1); info.flipH = !!(f & 0x12); }
    else if (m === 0x07) info.st = 3;
    else if (m === 0x06) info.st = -1; // other AutoShape (drawn as a rectangle)
    else info.st = 1;
    if (m === 0x02) {
      const k = dataChunks.findIndex((d) => d.parent === c.id);
      if (k >= 0) info.img = k + 1;
    } else {
      r.seek(c.offset + 0x2a);
      if (r.u8() === 2) { r.seek(c.offset + 0x22); info.fill = { c: translate2k(r.u32()), alpha: 1 }; }
    }
    if (m === 0x08) { r.seek(c.offset + 0x58); info.textId = r.u16(); }
    r.seek(c.offset + 0x2c);
    const lw = r.u8(), lc = r.u32();
    const tw = (w) => (w === 0x81 ? 0 : w > 0x81 ? Math.floor((w - 0x81) / 3) * 4 + ((w - 0x81) % 3) + 1 : w * 4);
    if (lw) info.line = { c: translate2k(lc), w: tw(lw) * EMU_PER_INCH / (4 * 72) };
    else if (m === 0x05 || m === 0x08 || m === 0x02) {
      r.seek(c.offset + 0x35);
      const w2 = r.u8(), c2 = r.u32();
      if (w2) info.line = { c: translate2k(c2), w: tw(w2) * EMU_PER_INCH / (4 * 72) };
    }
  };
  for (const c of chunks) {
    if (!shapeMarkers.includes(c.marker) || !pageIds.has(c.parent) || NOT_NORMAL.includes(c.parent)) continue;
    if (!ctx.pages.has(c.parent)) ctx.pages.set(c.parent, { seq: c.parent, shapes: [], master: false, masterSeq: null, dummy: false });
    visit(c, c.parent, null, 0);
  }
}

// ---------------------------------------------------------------- public API
function versionOf(cfb) {
  const c = cfb.read('Contents');
  if (!c || c.length < 4 || c[0] !== 0xe8 || c[1] !== 0xac || c[3] !== 0) return null;
  return c[2] === 0x2c ? '2k2' : c[2] === 0x22 ? '2k' : null;
}

/**
 * Parse a .pub file (Uint8Array). Returns
 * { version, width, height (EMU), pages: [{ index, shapes: [Shape] }], images: [{type, data}|null], fonts, notes: Set<string> }
 * Shape: { kind: 'text'|'picture'|'rect'|'ellipse'|'line'|'shape'|'table', x, y, w, h (EMU from the page's top left),
 *   rot, flipH, flipV, fill: '#rrggbb'|null, fillAlpha, line: {color, w}|null, paras, table, img, margins, columns, master }
 * Para: { align, spaceBefore, spaceAfter, leftIndent, firstIndent, lineSpacingPct, lineSpacingPt, runs: [{ text, bold, italic,
 *   underline, sizePt, color, font, superSub, allCaps, smallCaps }] }
 */
export async function parsePub(u8) {
  try { return await parsePubInner(u8); } catch (e) {
    if (e instanceof PubError) throw e;
    throw new PubError('damaged', e.message);
  }
}

async function parsePubInner(u8) {
  if (!isCfb(u8)) {
    if (u8.length > 8 && u8[0] === 0xe8 && u8[1] === 0xac) throw new PubError('old', 'Publisher 1.0/2.0/95 file');
    throw new PubError('notpub', 'not a Publisher file');
  }
  let cfb;
  try { cfb = openCfb(u8); } catch (e) { throw new PubError('damaged', e.message); }
  if (cfb.has('EncryptedPackage') || cfb.has('\u0006DataSpaces/DataSpaceMap')) throw new PubError('encrypted', 'password-protected file');
  if (!cfb.has('Contents')) throw new PubError('notpub', 'no Contents stream (not a Publisher file)');
  const version = versionOf(cfb);
  if (!version) throw new PubError('old', 'unknown Publisher version (Publisher 97 or older?)');
  const quill = cfb.read('Quill/QuillSub/CONTENTS');
  if (!quill) throw new PubError(version === '2k' ? 'old' : 'damaged', version === '2k' ? 'Publisher 97 file (no Quill text stream)' : 'no text stream');

  const shapes = new Map();
  const ctx = {
    is2k: version === '2k', width: 0, height: 0, palette: [], textColors: [], fonts: [], defChar: [], defPara: [],
    texts: new Map(), pages: new Map(), pageOrder: [], images: [], notes: new Set(),
    shape(seq) { if (!shapes.has(seq)) shapes.set(seq, { seq }); return shapes.get(seq); },
  };
  const contents = cfb.read('Contents');
  if (version === '2k2') {
    parseQuill(quill, ctx);
    parseContents2k2(contents, ctx);
    const delay = cfb.read('Escher/EscherDelayStm');
    if (delay && delay.length) await parseEscherDelay(delay, ctx.images);
    const esc = cfb.read('Escher/EscherStm');
    if (!esc) throw new PubError('damaged', 'no Escher stream');
    parseEscher(esc, ctx);
  } else {
    parseContents2k(contents, ctx);
    parseQuill(quill, ctx);
  }
  if (!ctx.width || !ctx.height) throw new PubError('damaged', 'no page size');
  if (ctx.palette.length < 8) ctx.palette.unshift([0, 0, 0]);
  return buildModel(ctx, shapes, version);
}

function buildModel(ctx, shapes, version) {
  const W = ctx.width, H = ctx.height;
  const col = (c) => (c === undefined || c === null ? null : hex(...finalColor(c >>> 0, ctx.palette)));
  const textColor = (st, def) => {
    if (ctx.is2k) return st.color2k !== undefined ? hex(...finalColor(st.color2k, ctx.palette)) : null;
    const i = st.colorIdx ?? def?.colorIdx;
    return i !== undefined && i < ctx.textColors.length ? hex(...finalColor(ctx.textColors[i] >>> 0, ctx.palette)) : '#000000';
  };
  const mkParas = (t) => t.paras.map((p) => {
    const ps = { ...(ctx.defPara[p.style?.defChar ?? -1] || {}), ...(p.style || {}) };
    const def = ctx.defChar[ps.defChar ?? 0] || {};
    return {
      align: ps.align || 'l', spaceBefore: ps.spaceBefore, spaceAfter: ps.spaceAfter, leftIndent: ps.leftIndent,
      firstIndent: ps.firstIndent, rightIndent: ps.rightIndent, lineSpacingPct: ps.lineSpacingPct, lineSpacingPt: ps.lineSpacingPt, list: ps.list,
      endsCell: false,
      runs: p.spans.map((s) => {
        const st = s.style;
        const size = st.sizeEmu ?? def.sizeEmu;
        const fi = st.fontIdx ?? def.fontIdx ?? (ctx.fonts.length ? 0 : undefined);
        return {
          text: decodeText(s.units), units: s.units.length,
          bold: !!(st.bold ^ !!def.bold), italic: !!(st.italic ^ !!def.italic), underline: !!(st.underline || def.underline),
          sizePt: size ? Math.round(size * 72 / EMU_PER_INCH * 100) / 100 : undefined,
          color: textColor(st, def), font: fi !== undefined ? ctx.fonts[fi] : undefined,
          superSub: st.superSub, allCaps: !!(st.allCaps || def.allCaps), smallCaps: !!(st.smallCaps || def.smallCaps),
        };
      }),
    };
  });
  const kindOf = (s) => {
    if (s.table) return 'table';
    if (s.textId !== undefined && ctx.texts.has(s.textId)) return 'text';
    if (s.img) return 'picture';
    if (s.st === 20) return 'line';
    if (s.st === 3) return 'ellipse';
    if (s.st === 1 || s.st === 202 || s.st === 0) return 'rect';
    return 'shape';
  };
  const toShape = (s, master) => {
    if (!s.coord) return null;
    const c = s.coord;
    if (c.xe - c.xs <= 0 && c.ye - c.ys <= 0) return null;
    const sh = {
      seq: s.seq, kind: kindOf(s), x: Math.round(W / 2 + c.xs), y: Math.round(H / 2 + c.ys), w: Math.round(c.xe - c.xs), h: Math.round(c.ye - c.ys),
      rot: s.rot || 0, flipH: !!s.flipH, flipV: !!s.flipV, st: s.st,
      fill: s.fill && !s.img ? col(s.fill.c) : null, fillAlpha: s.fill?.alpha ?? 1, line: s.line ? { color: col(s.line.c), w: Math.round(s.line.w) } : null,
      textId: s.textId, img: s.img || null, margins: s.margins || null, columns: s.columns || null, valign: s.valign, master: !!master,
    };
    if (sh.kind === 'text' || (sh.kind === 'table' && s.textId !== undefined && ctx.texts.has(s.textId))) {
      const t = ctx.texts.get(s.textId);
      sh.paras = mkParas(t);
      if (sh.kind === 'table') {
        // split paragraphs into cells by the TCD text offsets (in UTF-16 units, cumulative)
        const ends = t.cellEnds || [];
        const cellParas = ends.map(() => []);
        let pos = 0, k = 0;
        for (const p of sh.paras) {
          const n = p.runs.reduce((a, r) => a + r.units, 0);
          pos += n;
          while (k < ends.length - 1 && pos > ends[k]) k++;
          (cellParas[k] || (cellParas[k] = [])).push(p);
        }
        sh.table = { ...s.table, cellParas };
      }
    } else if (sh.kind === 'table') sh.table = { ...s.table, cellParas: [] };
    if (sh.kind === 'shape') ctx.notes.add('autoshape');
    if (s.columns) ctx.notes.add('columns');
    if (s.fill?.gradient) ctx.notes.add('gradient');
    if (s.img && ctx.images[s.img - 1] && ['emf', 'wmf', 'pict', 'tiff'].includes(ctx.images[s.img - 1].type)) ctx.notes.add('metafile');
    if (s.img && !ctx.images[s.img - 1]) ctx.notes.add('lostimage');
    return sh;
  };
  const all = [...shapes.values()];
  // page of each shape: the page lists top-level shape (or group) seqnums; group children take their group's page.
  const pageOf = new Map();
  for (const p of ctx.pages.values()) for (const s of p.shapes) pageOf.set(s, p.seq);
  const resolvePage = (s, d = 0) => {
    if (s.page !== undefined) return s.page;
    if (pageOf.has(s.seq)) return pageOf.get(s.seq);
    if (s.groupSeq !== null && s.groupSeq !== undefined && d < 100) { const g = shapes.get(s.groupSeq); if (g) return resolvePage(g, d + 1); }
    return undefined;
  };
  const byPage = new Map();
  for (const s of all) {
    if (s.isGroupLeader || s.alt) continue;
    if (!ctx.is2k && !s.escher) continue;
    const pg = resolvePage(s);
    if (pg === undefined) continue;
    if (!byPage.has(pg)) byPage.set(pg, []);
    byPage.get(pg).push(s);
  }
  for (const l of byPage.values()) l.sort((a, b) => a.order - b.order);
  let order = ctx.pageOrder.filter((q) => ctx.pages.has(q));
  if (!order.length) order = [...ctx.pages.keys()].sort((a, b) => (typeof a === 'number' && typeof b === 'number' ? a - b : 0));
  const pages = [];
  for (const q of order) {
    const p = ctx.pages.get(q);
    if (!p || p.master || p.dummy) continue;
    const out = [];
    const m = p.masterSeq !== null && p.masterSeq !== undefined ? ctx.pages.get(p.masterSeq) : null;
    let bg = null;
    if (m && m.master) {
      if (m.bg !== null && m.bg !== undefined) bg = shapes.get(m.bg)?.fill;
      for (const s of byPage.get(m.seq) || []) { const sh = toShape(s, true); if (sh) out.push(sh); }
    }
    if (p.bg !== null && p.bg !== undefined && shapes.get(p.bg)?.fill) bg = shapes.get(p.bg).fill;
    for (const s of byPage.get(q) || []) { const sh = toShape(s, false); if (sh) out.push(sh); }
    if (!out.length) continue;
    pages.push({ index: pages.length, background: bg ? col(bg.c) : null, shapes: out });
  }
  // Linked text boxes share one story: split it between the boxes (in creation order) by estimated capacity.
  const stories = new Map();
  for (const p of pages) for (const sh of p.shapes) if (sh.kind === 'text' && sh.textId !== undefined && !sh.master) {
    if (!stories.has(sh.textId)) stories.set(sh.textId, []);
    stories.get(sh.textId).push({ sh, page: p.index });
  }
  for (const list of stories.values()) {
    if (list.length < 2) continue;
    ctx.notes.add('linked');
    // the chain order is not stored where we read it: use page, then columns left to right, then top to bottom
    list.sort((a, b) => a.page - b.page || (Math.abs(a.sh.x - b.sh.x) > 91440 ? a.sh.x - b.sh.x : a.sh.y - b.sh.y));
    const boxes = list.map((e) => e.sh);
    splitStory(boxes);
  }
  if (all.some((s) => s.table) && ![...byPage.values()].flat().some((s) => s.table)) ctx.notes.add('table');
  const unplaced = [...ctx.texts.keys()].filter((id) => !all.some((s) => s.textId === id && s.coord));
  return { version, width: W, height: H, pages, images: ctx.images, fonts: ctx.fonts, notes: ctx.notes, unplacedTextIds: unplaced, texts: ctx.texts,
    textOf: (id) => (ctx.texts.has(id) ? mkParas(ctx.texts.get(id)) : null) };
}

/** Distribute the paragraphs of one story over linked boxes. Capacity per box is estimated from its size and the
 * font size (average character width 0.5 em, line height 1.2 em); a paragraph that does not fit is cut at a word. */
export function splitStory(boxes) {
  const paras = boxes[0].paras.map((p) => ({ ...p, runs: p.runs.map((r) => ({ ...r })) }));
  const PT = 12700;
  boxes[0].story = boxes[0].paras; // whole story, for Word and text output
  for (const b of boxes) { b.paras = []; if (b !== boxes[0]) b.storyCont = true; }
  let bi = 0, linesLeft = null;
  const cap = (b, size) => {
    const m = b.margins || [91440, 45720, 91440, 45720];
    const w = Math.max(PT, b.w - m[0] - m[2]) * (b.columns > 1 ? b.columns * 0.95 : 1), h = Math.max(PT, b.h - m[1] - m[3]);
    return { perLine: Math.max(4, Math.floor(w / (0.5 * size * PT))), lines: Math.max(1, Math.floor(h / (1.2 * size * PT))) };
  };
  for (let pi = 0; pi < paras.length; pi++) {
    const p = paras[pi];
    const size = p.runs.find((r) => r.sizePt)?.sizePt || 10;
    const box = boxes[bi];
    const c = cap(box, size * (p.lineSpacingPct || 1));
    if (linesLeft === null) linesLeft = c.lines;
    const text = p.runs.map((r) => r.text).join('');
    const extra = ((p.spaceBefore || 0) + (p.spaceAfter || 0)) / (1.2 * size * PT);
    const need = Math.max(1, text.split('\n').reduce((a, l) => a + Math.max(1, Math.ceil(l.length / c.perLine)), 0)) + extra;
    if (need <= linesLeft || bi === boxes.length - 1) { box.paras.push(p); linesLeft -= need; continue; }
    // cut this paragraph after roughly linesLeft lines, at a space
    let cut = Math.max(0, Math.floor(linesLeft) * c.perLine);
    if (cut > 0) { const sp = text.lastIndexOf(' ', cut); cut = sp > 0 ? sp + 1 : cut; }
    if (cut > 0 && cut < text.length) {
      const head = [], tail = [];
      let pos = 0;
      for (const r of p.runs) {
        const a = pos, e = pos + r.text.length; pos = e;
        if (e <= cut) head.push(r); else if (a >= cut) tail.push(r);
        else { head.push({ ...r, text: r.text.slice(0, cut - a) }); tail.push({ ...r, text: r.text.slice(cut - a) }); }
      }
      box.paras.push({ ...p, runs: head, spaceAfter: 0 });
      paras.splice(pi + 1, 0, { ...p, runs: tail, spaceBefore: 0, firstIndent: 0 });
    } else pi--; // nothing fits: whole paragraph to the next box
    bi++; linesLeft = null;
  }
}

export { CfbError };
