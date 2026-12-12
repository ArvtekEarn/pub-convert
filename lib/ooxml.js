// Page model (lib/pub.js) -> PowerPoint .pptx (one slide per page, editable text boxes at their place),
// Word .docx (text in reading order, pictures and tables), and plain text. Minimal OOXML parts, written with
// the stored-zip writer in zip.js. No dependencies.

import { writeZip } from './zip.js';

const X = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c])
  // XML 1.0 forbids most C0 controls and lone surrogates
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '').replace(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '');
const HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MIME = { png: 'image/png', jpeg: 'image/jpeg', emf: 'image/x-emf', wmf: 'image/x-wmf', bmp: 'image/bmp', tiff: 'image/tiff' };
const EXT = { png: 'png', jpeg: 'jpeg', emf: 'emf', wmf: 'wmf', bmp: 'bmp', tiff: 'tiff' };
const blob = (s) => new Blob([s], { type: 'application/xml' });
const int = (v) => Math.round(v);

/** Plain text of a paragraph list, one line per paragraph. Drops Publisher's hyperlink marker "#". */
export function parasText(paras) {
  return (paras || []).map((p) => cleanRuns(p.runs).map((r) => r.text).join('')).join('\n');
}
function cleanRuns(runs) {
  // A lone "#" run that starts a paragraph and is followed by more text is the start marker of a hyperlink field
  // in Publisher's text stream. A "#" after other text is a page-number field: kept as "#".
  const first = runs.findIndex((r) => r.text !== '');
  return runs.filter((r, i) => !(i === first && r.text === '#' && runs.slice(i + 1).some((x) => x.text.trim())));
}

// ---------------------------------------------------------------- reading order (shared by DOCX and TXT)
/** Shapes of a page in reading order: top to bottom, left to right, with boxes side by side read as columns. */
export function readingOrder(shapes) {
  const items = shapes.filter((s) => s.kind === 'text' || s.kind === 'table' || s.kind === 'picture');
  // group into bands of vertically overlapping boxes, then left to right inside a band, each box whole
  const sorted = [...items].sort((a, b) => a.y - b.y || a.x - b.x);
  const bands = [];
  for (const s of sorted) {
    const b = bands.find((b) => s.y < b.bottom - Math.min(s.h, b.bottom - b.top) * 0.3 && s.y >= b.top - 1);
    if (b) { b.items.push(s); b.bottom = Math.max(b.bottom, s.y + s.h); } else bands.push({ top: s.y, bottom: s.y + s.h, items: [s] });
  }
  return bands.flatMap((b) => b.items.sort((a, c) => a.x - c.x || a.y - c.y));
}

export function toText(doc) {
  const out = [];
  doc.pages.forEach((p, i) => {
    if (doc.pages.length > 1) out.push(`--- ${i + 1} ---`);
    for (const s of readingOrder(p.shapes)) {
      if (s.kind === 'text') { if (!s.storyCont) out.push(parasText(s.story || s.paras), ''); }
      else if (s.kind === 'table') for (const c of s.table.cellParas) { const t = parasText(c); if (t) out.push(t); }
    }
  });
  for (const id of doc.unplacedTextIds || []) { const t = parasText(doc.textOf(id)); if (t.trim()) out.push(t, ''); }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim() + '\n';
}

// ---------------------------------------------------------------- DrawingML pieces
const hexv = (c) => c.replace('#', '').toUpperCase();
function fillXml(color, alpha = 1) {
  if (!color) return '<a:noFill/>';
  return `<a:solidFill><a:srgbClr val="${hexv(color)}">${alpha < 1 ? `<a:alpha val="${int(alpha * 100000)}"/>` : ''}</a:srgbClr></a:solidFill>`;
}
function lineXml(line, scale) {
  if (!line || !line.color) return '<a:ln><a:noFill/></a:ln>';
  return `<a:ln w="${Math.max(0, int(line.w * scale))}"><a:solidFill><a:srgbClr val="${hexv(line.color)}"/></a:solidFill></a:ln>`;
}
function rPr(r, scale, tag = 'a:rPr') {
  const a = [`lang="en-US"`];
  if (r.sizePt) a.push(`sz="${Math.max(100, Math.min(400000, int(r.sizePt * scale * 100)))}"`);
  if (r.bold) a.push('b="1"');
  if (r.italic) a.push('i="1"');
  if (r.underline) a.push('u="sng"');
  if (r.allCaps) a.push('cap="all"'); else if (r.smallCaps) a.push('cap="small"');
  if (r.superSub === 1) a.push('baseline="30000"'); else if (r.superSub === 2) a.push('baseline="-25000"');
  a.push('dirty="0"');
  const inner = (r.color ? `<a:solidFill><a:srgbClr val="${hexv(r.color)}"/></a:solidFill>` : '') +
    (r.font ? `<a:latin typeface="${X(r.font)}"/><a:cs typeface="${X(r.font)}"/>` : '');
  return `<${tag} ${a.join(' ')}>${inner}</${tag}>`;
}
function parasXml(paras, scale) {
  if (!paras || !paras.length) return '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>';
  return paras.map((p) => {
    const at = [];
    if (p.align && p.align !== 'l') at.push(`algn="${p.align}"`);
    if (p.leftIndent) at.push(`marL="${int(p.leftIndent * scale)}"`);
    if (p.firstIndent) at.push(`indent="${int(p.firstIndent * scale)}"`);
    let inner = '';
    if (p.lineSpacingPct) inner += `<a:lnSpc><a:spcPct val="${Math.max(10000, Math.min(1000000, int(p.lineSpacingPct * 100000)))}"/></a:lnSpc>`;
    else if (p.lineSpacingPt) inner += `<a:lnSpc><a:spcPts val="${Math.max(0, Math.min(158400, int(p.lineSpacingPt * scale * 100)))}"/></a:lnSpc>`;
    if (p.spaceBefore) inner += `<a:spcBef><a:spcPts val="${Math.min(158400, int(p.spaceBefore / 12700 * scale * 100))}"/></a:spcBef>`;
    if (p.spaceAfter) inner += `<a:spcAft><a:spcPts val="${Math.min(158400, int(p.spaceAfter / 12700 * scale * 100))}"/></a:spcAft>`;
    inner += '<a:buNone/>';
    const runs = cleanRuns(p.runs);
    let body = '';
    for (const r of runs) {
      r.text.split('\n').forEach((part, i) => {
        if (i > 0) body += `<a:br>${rPr(r, scale)}</a:br>`;
        if (part) body += `<a:r>${rPr(r, scale)}<a:t>${X(part)}</a:t></a:r>`;
      });
    }
    const last = runs[runs.length - 1] || p.runs[p.runs.length - 1];
    return `<a:p><a:pPr ${at.join(' ')}>${inner}</a:pPr>${body}${last ? rPr(last, scale, 'a:endParaRPr') : ''}</a:p>`;
  }).join('');
}
function xfrm(s, scale, tag = 'a:xfrm') {
  const at = [];
  if (s.rot) at.push(`rot="${int(s.rot * 60000) % 21600000}"`);
  if (s.flipH) at.push('flipH="1"');
  if (s.flipV) at.push('flipV="1"');
  return `<${tag}${at.length ? ' ' + at.join(' ') : ''}><a:off x="${int(s.x * scale)}" y="${int(s.y * scale)}"/><a:ext cx="${Math.max(0, int(s.w * scale))}" cy="${Math.max(0, int(s.h * scale))}"/></${tag}>`;
}
const VALIGN = { 0: 't', 1: 'ctr', 2: 'b' };
function bodyPr(s, scale) {
  const m = s.margins || [91440, 45720, 91440, 45720];
  const cols = s.columns > 1 ? ` numCol="${Math.min(16, s.columns)}"` : '';
  return `<a:bodyPr wrap="square" lIns="${int(m[0] * scale)}" tIns="${int(m[1] * scale)}" rIns="${int(m[2] * scale)}" bIns="${int(m[3] * scale)}"${cols} anchor="${VALIGN[s.valign] || 't'}" rtlCol="0"><a:noAutofit/></a:bodyPr>`;
}
const GEOM = { rect: 'rect', ellipse: 'ellipse', line: 'line', shape: 'rect', text: 'rect', picture: 'rect' };

// ---------------------------------------------------------------- PPTX
const THEME = `${HDR}<a:theme xmlns:a="${NS_A}" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
const EMPTY_TREE = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;
const MASTER = `${HDR}<p:sldMaster xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${EMPTY_TREE}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`;
const LAYOUT = `${HDR}<p:sldLayout xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" type="blank" preserve="1"><p:cSld name="Blank">${EMPTY_TREE}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
const rels = (list) => `${HDR}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type.startsWith('http') ? type : REL + '/' + type}" Target="${X(target)}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;

function slideXml(page, scale, imgRel) {
  let id = 2;
  const parts = [];
  for (const s of page.shapes) {
    const nm = `${s.kind} ${id}`;
    if (s.kind === 'picture' && imgRel(s.img)) {
      parts.push(`<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${imgRel(s.img)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(s, scale)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${s.line ? lineXml(s.line, scale) : ''}</p:spPr></p:pic>`);
    } else if (s.kind === 'table' && s.table) {
      parts.push(tableFrame(s, id, scale));
    } else {
      const isText = s.kind === 'text';
      const geom = GEOM[s.kind] || 'rect';
      parts.push(`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${X(isText ? 'TextBox ' + id : nm)}"/><p:cNvSpPr${isText ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(s, scale)}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${geom === 'line' ? '' : fillXml(s.fill, s.fillAlpha)}${lineXml(s.line, scale)}</p:spPr>` +
        (isText ? `<p:txBody>${bodyPr(s, scale)}<a:lstStyle/>${parasXml(s.paras, scale)}</p:txBody>` : '') + '</p:sp>');
    }
    id++;
  }
  const bg = page.background ? `<p:bg><p:bgPr>${fillXml(page.background)}<a:effectLst/></p:bgPr></p:bg>` : '';
  return `${HDR}<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld>${bg}${EMPTY_TREE}${parts.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

function tableFrame(s, id, scale) {
  const t = s.table;
  const grid = cellGrid(t);
  const cw = t.colW.map((w) => int(w * scale)), rh = t.rowH.map((h) => int(h * scale));
  let rows = '';
  for (let r = 0; r < t.rows; r++) {
    rows += `<a:tr h="${rh[r]}">`;
    for (let c = 0; c < t.cols; c++) {
      const g = grid[r][c];
      const at = [];
      if (g.anchor) { if (g.cs > 1) at.push(`gridSpan="${g.cs}"`); if (g.rs > 1) at.push(`rowSpan="${g.rs}"`); }
      else { if (g.hMerge) at.push('hMerge="1"'); if (g.vMerge) at.push('vMerge="1"'); }
      const paras = g.anchor ? t.cellParas[g.index] : null;
      rows += `<a:tc${at.length ? ' ' + at.join(' ') : ''}><a:txBody><a:bodyPr/><a:lstStyle/>${parasXml(paras, scale)}</a:txBody><a:tcPr marL="45720" marR="45720" marT="45720" marB="45720">` +
        `<a:lnL w="6350"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:lnL><a:lnR w="6350"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:lnR><a:lnT w="6350"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:lnT><a:lnB w="6350"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:lnB>${fillXml(s.fill)}</a:tcPr></a:tc>`;
    }
    rows += '</a:tr>';
  }
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${xfrm({ ...s, rot: 0, flipH: false, flipV: false }, scale, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="0" bandRow="0"/><a:tblGrid>${cw.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

/** grid[r][c] = {anchor, index, rs, cs} for a cell's top-left, {hMerge, vMerge} for covered positions. */
function cellGrid(t) {
  const grid = Array.from({ length: t.rows }, () => Array.from({ length: t.cols }, () => null));
  t.cells.forEach((c, index) => {
    const r0 = c.r0 ?? 0, c0 = c.c0 ?? 0, r1 = Math.min(t.rows - 1, c.r1 ?? r0), c1 = Math.min(t.cols - 1, c.c1 ?? c0);
    if (r0 >= t.rows || c0 >= t.cols || grid[r0][c0]) return;
    for (let r = r0; r <= r1; r++) for (let k = c0; k <= c1; k++) if (!grid[r][k]) grid[r][k] = { hMerge: k > c0, vMerge: r > r0 };
    grid[r0][c0] = { anchor: true, index, rs: r1 - r0 + 1, cs: c1 - c0 + 1 };
  });
  for (let r = 0; r < t.rows; r++) for (let c = 0; c < t.cols; c++) if (!grid[r][c]) grid[r][c] = { anchor: true, index: -1, rs: 1, cs: 1 };
  return grid;
}

/** Slide size must be 1–56 inches in PowerPoint: returns the scale to apply to the page. */
export function slideScale(doc) {
  const MIN = 914400, MAX = 51206400;
  const big = Math.max(doc.width, doc.height), small = Math.min(doc.width, doc.height);
  if (big > MAX) return MAX / big;
  if (small < MIN) return Math.min(MAX / big, MIN / small);
  return 1;
}

const usable = (img) => img && img.data && MIME[img.type];

export async function toPptx(doc, meta = {}) {
  const scale = slideScale(doc);
  const cx = int(doc.width * scale), cy = int(doc.height * scale);
  const files = [];
  const add = (name, content) => files.push({ name, blob: content instanceof Blob ? content : blob(content) });
  const media = new Map(); // image index -> media name
  const usedTypes = new Set();
  const slides = doc.pages.length ? doc.pages : [{ shapes: [] }];
  slides.forEach((page, i) => {
    const srels = [['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']];
    const relOf = new Map();
    const imgRel = (k) => {
      const img = doc.images[k - 1];
      if (!usable(img)) return null;
      if (!media.has(k)) { const n = `image${media.size + 1}.${EXT[img.type]}`; media.set(k, n); usedTypes.add(img.type); add('ppt/media/' + n, new Blob([img.data])); }
      if (!relOf.has(k)) { const rid = 'rId' + (srels.length + 1); relOf.set(k, rid); srels.push([rid, 'image', '../media/' + media.get(k)]); }
      return relOf.get(k);
    };
    add(`ppt/slides/slide${i + 1}.xml`, slideXml(page, scale, imgRel));
    add(`ppt/slides/_rels/slide${i + 1}.xml.rels`, rels(srels));
  });
  const ct = `${HDR}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    [...usedTypes].map((t) => `<Default Extension="${EXT[t]}" ContentType="${MIME[t]}"/>`).join('') +
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/><Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/><Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
    slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('') + '</Types>';
  add('[Content_Types].xml', ct);
  add('_rels/.rels', rels([['rId1', 'officeDocument', 'ppt/presentation.xml'], ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml'], ['rId3', 'extended-properties', 'docProps/app.xml']]));
  add('docProps/core.xml', coreXml(meta));
  add('docProps/app.xml', `${HDR}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>pub-convert</Application><Slides>${slides.length}</Slides></Properties>`);
  add('ppt/presentation.xml', `${HDR}<p:presentation xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 6}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${cx}" cy="${cy}"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:defaultTextStyle></p:presentation>`);
  add('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'theme', 'theme/theme1.xml'], ['rId3', 'presProps', 'presProps.xml'], ['rId4', 'viewProps', 'viewProps.xml'], ['rId5', 'tableStyles', 'tableStyles.xml'],
    ...slides.map((_, i) => [`rId${i + 6}`, 'slide', `slides/slide${i + 1}.xml`])]));
  add('ppt/presProps.xml', `${HDR}<p:presentationPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"/>`);
  add('ppt/viewProps.xml', `${HDR}<p:viewPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`);
  add('ppt/tableStyles.xml', `${HDR}<a:tblStyleLst xmlns:a="${NS_A}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`);
  add('ppt/slideMasters/slideMaster1.xml', MASTER);
  add('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]));
  add('ppt/slideLayouts/slideLayout1.xml', LAYOUT);
  add('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
  add('ppt/theme/theme1.xml', THEME);
  return writeZip(order(files)).then((b) => new Blob([b], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
}
const order = (files) => [...files.filter((f) => f.name === '[Content_Types].xml'), ...files.filter((f) => f.name !== '[Content_Types].xml')];
function coreXml(meta) {
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  return `${HDR}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${X(meta.title || '')}</dc:title><dc:creator>pub-convert</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`;
}

// ---------------------------------------------------------------- DOCX
const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const JC = { l: 'left', ctr: 'center', r: 'right', just: 'both', dist: 'distribute' };
function wRun(r, text) {
  const p = [];
  if (r.font) p.push(`<w:rFonts w:ascii="${X(r.font)}" w:hAnsi="${X(r.font)}" w:cs="${X(r.font)}"/>`);
  if (r.bold) p.push('<w:b/>');
  if (r.italic) p.push('<w:i/>');
  if (r.allCaps) p.push('<w:caps/>'); else if (r.smallCaps) p.push('<w:smallCaps/>');
  if (r.color && r.color !== '#000000') p.push(`<w:color w:val="${hexv(r.color)}"/>`);
  if (r.sizePt) p.push(`<w:sz w:val="${Math.max(2, Math.min(3276, int(r.sizePt * 2)))}"/>`);
  if (r.underline) p.push('<w:u w:val="single"/>');
  if (r.superSub === 1) p.push('<w:vertAlign w:val="superscript"/>'); else if (r.superSub === 2) p.push('<w:vertAlign w:val="subscript"/>');
  const body = text.split(/(\n|\t)/).map((t) => (t === '\n' ? '<w:br/>' : t === '\t' ? '<w:tab/>' : t ? `<w:t xml:space="preserve">${X(t)}</w:t>` : '')).join('');
  return `<w:r>${p.length ? `<w:rPr>${p.join('')}</w:rPr>` : ''}${body}</w:r>`;
}
function wParas(paras) {
  if (!paras || !paras.length) return '<w:p/>';
  return paras.map((p) => {
    const pp = [];
    if (p.spaceBefore || p.spaceAfter) pp.push(`<w:spacing w:before="${int((p.spaceBefore || 0) / 635)}" w:after="${int((p.spaceAfter || 0) / 635)}"/>`);
    if (p.leftIndent || p.firstIndent) pp.push(`<w:ind w:left="${int((p.leftIndent || 0) / 635)}"${p.firstIndent > 0 ? ` w:firstLine="${int(p.firstIndent / 635)}"` : p.firstIndent < 0 ? ` w:hanging="${int(-p.firstIndent / 635)}"` : ''}/>`);
    if (p.align && p.align !== 'l') pp.push(`<w:jc w:val="${JC[p.align]}"/>`);
    return `<w:p>${pp.length ? `<w:pPr>${pp.join('')}</w:pPr>` : ''}${cleanRuns(p.runs).map((r) => wRun(r, r.text)).join('')}</w:p>`;
  }).join('');
}

export async function toDocx(doc, meta = {}) {
  const files = [];
  const add = (name, content) => files.push({ name, blob: content instanceof Blob ? content : blob(content) });
  const drels = [['rId1', 'styles', 'styles.xml']];
  const media = new Map(), usedTypes = new Set();
  const margin = 457200; // 0.5 in
  const textW = Math.max(914400, doc.width - 2 * margin);
  let pic = 1;
  const body = [];
  doc.pages.forEach((page, i) => {
    if (i > 0) body.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    for (const s of readingOrder(page.shapes)) {
      if (s.kind === 'text') { if (!s.storyCont) body.push(wParas(s.story || s.paras)); }
      else if (s.kind === 'table' && s.table) body.push(wTable(s.table));
      else if (s.kind === 'picture') {
        const img = doc.images[(s.img || 0) - 1];
        if (!usable(img)) continue;
        if (!media.has(s.img)) {
          const n = `image${media.size + 1}.${EXT[img.type]}`; const rid = 'rId' + (drels.length + 1);
          media.set(s.img, rid); usedTypes.add(img.type); drels.push([rid, 'image', 'media/' + n]); add('word/media/' + n, new Blob([img.data]));
        }
        const k = Math.min(1, textW / Math.max(1, s.w));
        const cx = int(s.w * k), cy = int(s.h * k), n = pic++;
        body.push(`<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Picture ${n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${n}" name="Picture ${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${media.get(s.img)}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`);
      }
    }
  });
  for (const id of doc.unplacedTextIds || []) { const ps = doc.textOf(id); if (ps && parasText(ps).trim()) body.push(wParas(ps)); }
  const tw = (emu) => Math.max(1440, Math.min(31680, int(emu / 635)));
  const sect = `<w:sectPr><w:pgSz w:w="${tw(doc.width)}" w:h="${tw(doc.height)}"${doc.width > doc.height ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>`;
  add('[Content_Types].xml', `${HDR}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...usedTypes].map((t) => `<Default Extension="${EXT[t]}" ContentType="${MIME[t]}"/>`).join('')}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
  add('_rels/.rels', rels([['rId1', 'officeDocument', 'word/document.xml'], ['rId2', 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', 'docProps/core.xml']]));
  add('docProps/core.xml', coreXml(meta));
  add('word/document.xml', `${HDR}<w:document xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:a="${NS_A}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${body.join('')}${sect}</w:body></w:document>`);
  add('word/_rels/document.xml.rels', rels(drels));
  add('word/styles.xml', `${HDR}<w:styles xmlns:w="${NS_W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`);
  return writeZip(order(files)).then((b) => new Blob([b], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
}

function wTable(t) {
  const grid = cellGrid(t);
  const border = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join('') + '</w:tblBorders>';
  let x = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${border}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${t.colW.map((w) => `<w:gridCol w:w="${int(w / 635)}"/>`).join('')}</w:tblGrid>`;
  for (let r = 0; r < t.rows; r++) {
    x += '<w:tr>';
    for (let c = 0; c < t.cols; c++) {
      const g = grid[r][c];
      if (!g.anchor && g.hMerge) continue; // covered by a gridSpan
      let tc = `<w:tcW w:w="${int(t.colW[c] / 635)}" w:type="dxa"/>`;
      let paras = null;
      if (g.anchor) {
        if (g.cs > 1) tc += `<w:gridSpan w:val="${g.cs}"/>`;
        if (g.rs > 1) tc += '<w:vMerge w:val="restart"/>';
        paras = g.index >= 0 ? t.cellParas[g.index] : null;
      } else {
        // vertically covered: find the anchor's column span
        let a = r; while (a > 0 && !grid[a][c].anchor) a--;
        if (grid[a][c].cs > 1) tc += `<w:gridSpan w:val="${grid[a][c].cs}"/>`;
        tc += '<w:vMerge/>';
      }
      x += `<w:tc><w:tcPr>${tc}</w:tcPr>${paras && paras.length ? wParas(paras) : '<w:p/>'}</w:tc>`;
    }
    x += '</w:tr>';
  }
  return x + '</w:tbl><w:p/>';
}
