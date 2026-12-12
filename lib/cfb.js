// Minimal Compound File Binary (OLE2) reader for the browser and Node 20: header, DIFAT, FAT, mini FAT,
// directory, streams by path ("Quill/QuillSub/CONTENTS"). Every chain is bounds- and cycle-checked, so a
// damaged or hostile file fails with a CfbError instead of hanging.

export class CfbError extends Error {}

const SIG = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENDOFCHAIN = 0xfffffffe, FREESECT = 0xffffffff, MAXREG = 0xfffffffa;

export function isCfb(u8) {
  return u8.length >= 512 && SIG.every((b, i) => u8[i] === b);
}

/** Open a CFB from a Uint8Array. Returns {paths: string[], has(path), read(path) -> Uint8Array|null}. */
export function openCfb(u8) {
  if (!isCfb(u8)) throw new CfbError('not an OLE2 compound file');
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  const shift = dv.getUint16(30, true);
  if (shift !== 9 && shift !== 12) throw new CfbError('bad sector size');
  const ss = 1 << shift;
  const miniShift = dv.getUint16(32, true);
  if (miniShift !== 6) throw new CfbError('bad mini sector size');
  const nSect = Math.floor((u8.length - ss) / ss) + 1; // allow a short last sector
  const off = (s) => ss + s * ss;
  const u32 = (o) => (o + 4 <= u8.length ? dv.getUint32(o, true) : FREESECT);

  // DIFAT: 109 entries in the header, then chained DIFAT sectors
  const fatSectors = [];
  for (let i = 0; i < 109; i++) { const s = u32(76 + i * 4); if (s <= MAXREG) fatSectors.push(s); }
  let dif = u32(68), nDif = u32(72), seen = 0;
  while (dif <= MAXREG && seen++ < nDif + 1 && seen < 100000) {
    for (let i = 0; i < ss / 4 - 1; i++) { const s = u32(off(dif) + i * 4); if (s <= MAXREG) fatSectors.push(s); }
    dif = u32(off(dif) + ss - 4);
  }
  const fat = new Uint32Array(fatSectors.length * (ss / 4));
  fatSectors.forEach((s, k) => { for (let i = 0; i < ss / 4; i++) fat[k * (ss / 4) + i] = u32(off(s) + i * 4); });

  const chain = (start, table, limit) => {
    const out = [];
    const seenS = new Set();
    for (let s = start; s <= MAXREG; s = table[s]) {
      if (s >= limit || seenS.has(s)) throw new CfbError('broken sector chain');
      seenS.add(s); out.push(s);
      if (s >= table.length) break;
    }
    return out;
  };
  const readBig = (start, size) => {
    const out = new Uint8Array(size);
    let p = 0;
    for (const s of chain(start, fat, nSect)) {
      if (p >= size) break;
      const o = off(s), n = Math.min(ss, size - p, Math.max(0, u8.length - o));
      out.set(u8.subarray(o, o + n), p); p += n;
    }
    if (p < size) throw new CfbError('stream truncated');
    return out;
  };

  // directory
  const dirStart = u32(48);
  const dirSecs = chain(dirStart, fat, nSect);
  const dirBytes = new Uint8Array(dirSecs.length * ss);
  dirSecs.forEach((s, k) => dirBytes.set(u8.subarray(off(s), Math.min(off(s) + ss, u8.length)), k * ss));
  const dd = new DataView(dirBytes.buffer);
  const entries = [];
  for (let o = 0; o + 128 <= dirBytes.length; o += 128) {
    const nl = dd.getUint16(o + 64, true);
    let name = '';
    for (let i = 0; i < Math.min(nl, 64) / 2 - 1; i++) name += String.fromCharCode(dd.getUint16(o + i * 2, true));
    entries.push({ name, type: dirBytes[o + 66], left: dd.getUint32(o + 68, true), right: dd.getUint32(o + 72, true),
      child: dd.getUint32(o + 76, true), start: dd.getUint32(o + 116, true), size: dd.getUint32(o + 120, true) });
  }
  if (!entries.length || entries[0].type !== 5) throw new CfbError('no root entry');
  const root = entries[0];

  // mini stream + mini FAT
  const miniCutoff = u32(56);
  let miniStream = null, miniFat = null;
  const getMini = () => {
    if (miniStream) return;
    miniStream = root.size ? readBig(root.start, root.size) : new Uint8Array(0);
    const mfStart = u32(60);
    const mfSecs = mfStart <= MAXREG ? chain(mfStart, fat, nSect) : [];
    miniFat = new Uint32Array(mfSecs.length * (ss / 4));
    mfSecs.forEach((s, k) => { for (let i = 0; i < ss / 4; i++) miniFat[k * (ss / 4) + i] = u32(off(s) + i * 4); });
  };
  const readMini = (start, size) => {
    getMini();
    const out = new Uint8Array(size);
    let p = 0;
    for (const s of chain(start, miniFat, Math.ceil(miniStream.length / 64))) {
      if (p >= size) break;
      const n = Math.min(64, size - p);
      out.set(miniStream.subarray(s * 64, s * 64 + n), p); p += n;
    }
    if (p < size) throw new CfbError('mini stream truncated');
    return out;
  };

  // walk the red-black trees into paths
  const byPath = new Map();
  const visit = (idx, prefix, guard) => {
    if (idx === FREESECT || idx >= entries.length || guard.has(idx)) return;
    guard.add(idx);
    const e = entries[idx];
    visit(e.left, prefix, guard); visit(e.right, prefix, guard);
    const p = prefix + e.name;
    if (e.type === 2) byPath.set(p, e);
    else if (e.type === 1) visit(e.child, p + '/', guard);
  };
  visit(root.child, '', new Set());

  return {
    paths: [...byPath.keys()],
    has: (p) => byPath.has(p),
    size: (p) => byPath.get(p)?.size ?? 0,
    read(p) {
      const e = byPath.get(p);
      if (!e) return null;
      if (e.size > u8.length * 2 + 65536) throw new CfbError('stream size larger than file');
      if (e.size === 0) return new Uint8Array(0);
      return e.size < miniCutoff ? readMini(e.start, e.size) : readBig(e.start, e.size);
    },
  };
}
