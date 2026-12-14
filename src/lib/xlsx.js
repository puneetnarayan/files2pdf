// Excel (.xlsx) -> PDF pages. Each sheet is fitted to one page wide; orientation is chosen per sheet.
import ExcelJS from 'exceljs/dist/exceljs.min.js';
import { SSF } from 'xlsx';
import JSZip from 'jszip';
import { A4, hex, MIN_MARGIN } from './pdfKit.js';
import { famFor } from './fonts.js';
import { layoutParagraph, drawLine } from './layout.js';

const PX = 0.75; // px -> pt
// Excel paperSize codes -> [width, height] in points (portrait). Unknown codes fall back to A4.
const PAPER = { 1: [612, 792], 3: [792, 1224], 5: [612, 1008], 7: [522, 756], 8: [841.89, 1190.55], 9: A4, 11: [419.53, 595.28], 66: [1190.55, 1683.78] };
const EXCEL_MARGIN_DEFAULT = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, footer: 0.3, header: 0.3 };
const PAD = 2.5;
const MIN_SCALE_WARN = 0.5;
const BORDER_W = { hair: 0.25, thin: 0.5, dotted: 0.5, dashed: 0.5, dashDot: 0.5, dashDotDot: 0.5, medium: 1, mediumDashed: 1, mediumDashDot: 1, mediumDashDotDot: 1, slantDashDot: 1, double: 1, thick: 1.75 };
const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
const INDEXED = { 8: '000000', 9: 'FFFFFF', 10: 'FF0000', 11: '00FF00', 12: '0000FF', 13: 'FFFF00', 14: 'FF00FF', 15: '00FFFF', 22: 'C0C0C0', 23: '808080', 64: '000000' };

// ---------- colours ----------
function tint(hexRgb, t) {
  if (!t) return hexRgb;
  const r = parseInt(hexRgb.slice(0, 2), 16) / 255, g = parseInt(hexRgb.slice(2, 4), 16) / 255, b = parseInt(hexRgb.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0, l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  const f = (p, q, k) => {
    if (k < 0) k += 1; if (k > 1) k -= 1;
    return k < 1 / 6 ? p + (q - p) * 6 * k : k < 1 / 2 ? q : k < 2 / 3 ? p + (q - p) * (2 / 3 - k) * 6 : p;
  };
  let R = l, G = l, B = l;
  if (s) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
    R = f(p, q, h + 1 / 3); G = f(p, q, h); B = f(p, q, h - 1 / 3);
  }
  return [R, G, B].map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}

function makeColor(theme) {
  return (c) => {
    if (!c) return null;
    if (c.argb) return '#' + c.argb.slice(-6);
    if (c.theme !== undefined) return '#' + tint(theme[c.theme] || DEFAULT_THEME[c.theme] || '000000', c.tint || 0);
    if (c.indexed !== undefined && INDEXED[c.indexed]) return '#' + INDEXED[c.indexed];
    return null;
  };
}

async function readTheme(buffer) {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const xml = await zip.file('xl/theme/theme1.xml').async('string');
    return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n) => {
      const m = xml.match(new RegExp(`<a:${n}>([\\s\\S]*?)</a:${n}>`));
      const c = m && (m[1].match(/srgbClr val="([0-9A-Fa-f]{6})"/) || m[1].match(/lastClr="([0-9A-Fa-f]{6})"/));
      return c ? c[1].toUpperCase() : null;
    });
  } catch {
    return [];
  }
}

// ---------- cell text ----------
const EPOCH = Date.UTC(1899, 11, 30);
const isDateFmt = (f) => /[ymdhs]/i.test((f || '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''));

function cellText(cell) {
  let v = cell.value;
  if (v == null) return { text: '', num: false };
  if (typeof v === 'object' && !(v instanceof Date)) {
    if (v.richText) return { text: v.richText.map((r) => r.text).join(''), num: false };
    if ('result' in v) v = v.result;
    else if ('text' in v) return { text: String(v.text), num: false };
    else if ('error' in v) return { text: String(v.error), num: false };
  }
  if (v == null) return { text: '', num: false };
  if (typeof v === 'object' && !(v instanceof Date)) return { text: v.error ? String(v.error) : '', num: false };
  const fmt = cell.numFmt || 'General';
  try {
    if (v instanceof Date) {
      const serial = (v.getTime() - EPOCH) / 86400000;
      return { text: SSF.format(isDateFmt(fmt) ? fmt : 'dd-mmm-yyyy', serial), num: true };
    }
    if (typeof v === 'number') return { text: SSF.format(fmt, v), num: true };
  } catch {
    /* fall through to plain string */
  }
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', num: false, bool: true };
  return { text: String(v), num: typeof v === 'number' };
}

const colNum = (s) => [...s].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
const parseRange = (s) => {
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec((s || '').replace(/^.*!/, '').trim());
  return m ? { c1: colNum(m[1]), r1: +m[2], c2: colNum(m[3] || m[1]), r2: +(m[4] || m[2]) } : null;
};

// ExcelJS ignores images anchored by absolute position (xdr:absoluteAnchor); read those from the package.
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
async function readAbsoluteImages(zip) {
  const out = new Map(); // sheet name -> [{x,y,w,h,bytes,ext}] in points from the sheet origin
  try {
    const xml = async (path) => {
      const f = zip.file(path.replace(/^\//, ''));
      return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null;
    };
    const relMap = async (path) => {
      const d = await xml(path);
      const m = {};
      if (d) for (const r of d.getElementsByTagName('Relationship')) m[r.getAttribute('Id')] = { target: r.getAttribute('Target'), type: r.getAttribute('Type') };
      return m;
    };
    const resolve = (base, target) => {
      if (target.startsWith('/')) return target.slice(1);
      const parts = base.split('/').slice(0, -1);
      for (const seg of target.split('/')) seg === '..' ? parts.pop() : seg !== '.' && parts.push(seg);
      return parts.join('/');
    };
    const wbDoc = await xml('xl/workbook.xml');
    const wbRels = await relMap('xl/_rels/workbook.xml.rels');
    for (const sh of wbDoc.getElementsByTagName('sheet')) {
      const rel = wbRels[sh.getAttributeNS(REL_NS, 'id')];
      if (!rel) continue;
      const sheetPath = resolve('xl/workbook.xml', rel.target);
      const sheetRels = await relMap(sheetPath.replace(/([^/]+)$/, '_rels/$1.rels'));
      const dr = Object.values(sheetRels).find((r) => /\/drawing$/.test(r.type));
      if (!dr) continue;
      const drawingPath = resolve(sheetPath, dr.target);
      const drawing = await xml(drawingPath);
      const drels = await relMap(drawingPath.replace(/([^/]+)$/, '_rels/$1.rels'));
      for (const a of drawing.getElementsByTagNameNS('*', 'absoluteAnchor')) {
        const pos = a.getElementsByTagNameNS('*', 'pos')[0];
        const ext = a.getElementsByTagNameNS('*', 'ext')[0];
        const blip = a.getElementsByTagNameNS('*', 'blip')[0];
        if (!pos || !ext || !blip) continue;
        const target = drels[blip.getAttributeNS(REL_NS, 'embed')];
        const file = target && zip.file(resolve(drawingPath, target.target));
        if (!file) continue;
        const list = out.get(sh.getAttribute('name')) || [];
        list.push({
          x: +pos.getAttribute('x') / 12700, y: +pos.getAttribute('y') / 12700,
          w: +ext.getAttribute('cx') / 12700, h: +ext.getAttribute('cy') / 12700,
          bytes: await file.async('uint8array'), ext: target.target.split('.').pop().toLowerCase(),
        });
        out.set(sh.getAttribute('name'), list);
      }
    }
  } catch {
    /* images are best-effort */
  }
  return out;
}

// ---------- main ----------
export async function renderXlsx({ doc, fb }, buffer) {
  const warnings = [];
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const col = makeColor(await readTheme(buffer));
  const zip = await JSZip.loadAsync(buffer);
  const absImages = await readAbsoluteImages(zip);
  const stylesXml = zip.file('xl/styles.xml') ? await zip.file('xl/styles.xml').async('string') : '';
  const fams = new Set(['carlito']);
  for (const m of stylesXml.matchAll(/<name val="([^"]+)"/g)) fams.add(famFor(m[1]));
  await Promise.all([...fams].map((f) => fb.ensure(f)));
  const orientations = new Set();
  const hfPages = []; // {page, ws, idx, margins}
  let totalPages = 0;
  let sheetsDone = 0;

  for (const ws of wb.worksheets) {
    if (ws.state && ws.state !== 'visible') continue;
    const out = await renderSheet(ws);
    if (out) {
      totalPages += out.pages;
      sheetsDone++;
      orientations.add(out.landscape ? 'Landscape' : 'Portrait');
    }
  }
  if (!sheetsDone) warnings.push('No visible sheet with content was found.');
  drawHeadersFooters();
  return { pages: totalPages, orientation: orientations.size > 1 ? 'Mixed' : [...orientations][0] || '-', warnings: [...new Set(warnings)] };

  function drawHeadersFooters() {
    const font = fb.get('carlito', false, false);
    const now = new Date();
    const pad2 = (n) => String(n).padStart(2, '0');
    const expand = (t, h) => t
      .replace(/&"[^"]*"/g, '').replace(/&\d+/g, '')
      .replace(/&&/g, '\u0001').replace(/&P/gi, String(h.n)).replace(/&N/gi, String(hfPages.length))
      .replace(/&F/gi, '').replace(/&A/gi, h.ws.name).replace(/&D/gi, `${pad2(now.getDate())}-${pad2(now.getMonth() + 1)}-${now.getFullYear()}`)
      .replace(/&T/gi, `${pad2(now.getHours())}:${pad2(now.getMinutes())}`).replace(/&[A-Z]/gi, '').replace(/\u0001/g, '&');
    const parts = (str) => {
      const out = { L: '', C: '', R: '' };
      let cur = 'C';
      for (const seg of (str || '').split(/(&[LCR])/)) { if (/^&[LCR]$/.test(seg)) cur = seg[1]; else out[cur] += seg; }
      return out;
    };
    hfPages.forEach((h, i) => {
      h.n = i + 1;
      const hf = h.ws.headerFooter || {};
      for (const [str, isFooter] of [[hf.oddFooter, true], [hf.oddHeader, false]]) {
        if (!str) continue;
        const pr = parts(str);
        const size = 9;
        const [pw, ph] = [h.page.getWidth(), h.page.getHeight()];
        const y = isFooter ? Math.max(h.m.footer * 72, 36) : ph - h.m.header * 72 - size;
        for (const k of ['L', 'C', 'R']) {
          const t = expand(pr[k], h).replace(/[^\x20-\x7E]/g, '').trim();
          if (!t) continue;
          const w = font.widthOfTextAtSize(t, size);
          const x = k === 'L' ? Math.max(h.m.left * 72, MIN_MARGIN) : k === 'R' ? pw - Math.max(h.m.right * 72, MIN_MARGIN) - w : (pw - w) / 2;
          h.page.drawText(t, { x, y, size, font, color: hex('#000000') });
        }
      }
    });
  }

  async function renderSheet(ws) {
    // ---- merges ----
    const merges = new Map(); // "r,c" -> {master, r1,c1,r2,c2}
    const mergeEnd = new Map(); // r1 -> max r2
    for (const m of ws.model.merges || []) {
      const p = parseRange(m);
      if (!p) continue;
      for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) merges.set(`${r},${c}`, { master: r === p.r1 && c === p.c1, ...p });
      if (p.r2 > p.r1) mergeEnd.set(p.r1, Math.max(mergeEnd.get(p.r1) || 0, p.r2));
    }

    // ---- bounds ----
    let b = null;
    const pa = parseRange(ws.pageSetup && ws.pageSetup.printArea);
    if (pa) b = pa;
    else {
      let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
      ws.eachRow({ includeEmpty: false }, (row, r) => {
        row.eachCell({ includeEmpty: true }, (cell, c) => {
          const st = cell.style || {};
          const bd = st.border || {};
          const meaningful = cell.value != null || (st.fill && st.fill.fgColor) || bd.top || bd.bottom || bd.left || bd.right;
          if (!meaningful) return;
          r1 = Math.min(r1, r); c1 = Math.min(c1, c); r2 = Math.max(r2, r); c2 = Math.max(c2, c);
        });
      });
      if (r2) b = { r1, c1, r2, c2 };
    }
    if (!b) return null;

    // ---- columns / scale / orientation ----
    const cols = [];
    for (let c = b.c1; c <= b.c2; c++) {
      const cc = ws.getColumn(c);
      const chars = cc.width ?? ws.properties.defaultColWidth ?? 8.43;
      cols.push({ c, w: cc.hidden ? 0 : Math.round(chars * 7 + 5) * PX });
    }
    const natural = cols.reduce((a, x) => a + x.w, 0) || 1;
    // Follow the workbook's own page setup: paper, orientation, margins, scale / fit-to-width.
    const ps = ws.pageSetup || {};
    const mg = { ...EXCEL_MARGIN_DEFAULT, ...(ps.margins || {}) };
    const M = { left: Math.max(MIN_MARGIN, mg.left * 72), right: Math.max(MIN_MARGIN, mg.right * 72), top: Math.max(MIN_MARGIN, mg.top * 72), bottom: Math.max(MIN_MARGIN, mg.bottom * 72) };
    const base = PAPER[ps.paperSize] || A4;
    const landscape = ps.orientation === 'landscape';
    const size = landscape ? [base[1], base[0]] : [base[0], base[1]];
    const availW = size[0] - M.left - M.right;
    let scale = ps.fitToPage && ps.fitToWidth !== 0 ? Math.min(1, availW / natural) : (ps.scale || 100) / 100;
    // Safeguard: never let columns run off the page (native Office would split them across pages).
    if (natural * scale > availW) scale = availW / natural;
    if (scale < MIN_SCALE_WARN) warnings.push(`Sheet "${ws.name}" is very wide; it was shrunk to ${Math.round(scale * 100)}% to fit one page width, so text may be small.`);
    const ox = ps.horizontalCentered ? Math.max(0, (availW - natural * scale) / 2) : 0;
    const left = M.left + ox;
    const X = [];
    let acc = 0;
    for (const x of cols) { X.push(acc); acc += x.w * scale; }
    X.push(acc);
    const cIdx = (c) => c - b.c1;

    // ---- rows: content + heights ----
    const rows = [];
    const defH = (ws.properties.defaultRowHeight || 15) * scale;
    for (let r = b.r1; r <= b.r2; r++) {
      const row = ws.getRow(r);
      if (row.hidden) continue;
      const info = { r, cells: [], h: (row.height ? row.height * scale : defH) };
      let need = 0;
      for (let c = b.c1; c <= b.c2; c++) {
        if (cols[cIdx(c)].w === 0) continue;
        const mm = merges.get(`${r},${c}`);
        if (mm && !mm.master) continue;
        const cell = row.getCell(c);
        const st = cell.style || {};
        const { text, num, bool } = cellText(cell);
        const fill = st.fill && st.fill.type === 'pattern' && st.fill.pattern === 'solid' ? col(st.fill.fgColor) : null;
        const bd = st.border || {};
        const hasBorder = bd.top || bd.bottom || bd.left || bd.right;
        if (!text && !fill && !hasBorder) continue;
        const spanC1 = mm ? mm.c1 : c, spanC2 = mm ? mm.c2 : c;
        const w = X[Math.min(cols.length, cIdx(spanC2) + 1)] - X[cIdx(spanC1)];
        const f = st.font || {};
        const al = st.alignment || {};
        const fs = (f.size || 11) * scale;
        const wrap = !!al.wrapText;
        const cellInfo = { c, r, text, w, x: X[cIdx(spanC1)], fill, bd, spanRows: mm ? mm.r2 - mm.r1 + 1 : 1, spanR2: mm ? mm.r2 : r,
          fs, fam: famFor(f.name || 'Calibri'), b: !!f.bold, i: !!f.italic, u: !!f.underline, color: col(f.color) || '#000000', wrap,
          h: al.horizontal || (num ? 'right' : bool ? 'center' : 'left'), v: al.vertical || 'bottom', indent: (al.indent || 0) * 6 * scale };
        if (text) {
          const avail = Math.max(4, w - 2 * PAD * scale - cellInfo.indent);
          const mk = (t) => ({ text: t, fam: cellInfo.fam, b: cellInfo.b, i: cellInfo.i, u: cellInfo.u, color: cellInfo.color, size: cellInfo.fs });
          const runs = wrap ? text.split(/\r?\n/).flatMap((t, i) => (i ? [{ br: true }, mk(t)] : [mk(t)])) : [mk(text)];
          const align = cellInfo.h === 'right' ? 'right' : cellInfo.h === 'center' || cellInfo.h === 'centerContinuous' ? 'center' : 'left';
          const lay = (rs, width, noWrap) => layoutParagraph(fb, rs, { width, left: 0, right: 0, first: 0, align, noWrap, emptySize: cellInfo.fs });
          let lines = lay(runs, avail, !wrap);
          if (!wrap) {
            // Overflow into empty cells on the right (like Excel) if left-aligned; otherwise shrink a little, then crop.
            let room = avail;
            if (lines[0].w > avail && cellInfo.h === 'left') for (let k = spanC2 + 1; k <= b.c2 && !row.getCell(k).value; k++) room += cols[cIdx(k)].w * scale;
            if (lines[0].w > room) {
              const k = Math.max(0.8, room / lines[0].w);
              if (k < 1) { cellInfo.fs = fs * k; lines = lay([mk(text)].map((r) => ({ ...r, size: cellInfo.fs })), avail, true); }
              if (lines[0].w > room) {
                let t = text;
                while (t.length > 1 && lay([{ ...mk(t), size: cellInfo.fs }], avail, true)[0].w > room) t = t.slice(0, -1);
                lines = lay([{ ...mk(t), size: cellInfo.fs }], avail, true);
              }
            }
            const lw = lines[0].w;
            lines[0].shift = align === 'right' ? Math.max(0, avail - lw) : align === 'center' ? Math.max(0, (avail - lw) / 2) : 0;
          }
          cellInfo.lines = lines;
          if (!mm || mm.r1 === mm.r2) need = Math.max(need, lines.reduce((a, l) => a + l.h, 0) + 2 * PAD * scale);
        }
        info.cells.push(cellInfo);
      }
      info.h = Math.max(info.h, need);
      rows.push(info);
    }
    // Merged cells that span rows: make sure the span is tall enough.
    const byR = new Map(rows.map((x) => [x.r, x]));
    for (const row of rows) for (const cell of row.cells) {
      if (cell.spanRows > 1 && cell.lines) {
        const spanRows = rows.filter((x) => x.r >= row.r && x.r <= cell.spanR2);
        const have = spanRows.reduce((a, x) => a + x.h, 0);
        const needH = cell.lines.reduce((a, l) => a + l.h, 0) + 2 * PAD * scale;
        if (needH > have && spanRows.length) spanRows[spanRows.length - 1].h += needH - have;
      }
    }

    // ---- pagination ----
    const sheetPages = [];
    const top = size[1] - M.top;
    const bottom = M.bottom;
    const pageH = top - bottom;
    const rowInfo = new Map(); // r -> {page, y(top)}
    let page, y, atTop;
    const titleRows = parsePrintTitles(ws.pageSetup && ws.pageSetup.printTitlesRow).filter((r) => byR.has(r)).map((r) => byR.get(r));
    const titleH = titleRows.reduce((a, x) => a + x.h, 0);
    const newPage = (repeat) => {
      page = doc.addPage(size);
      sheetPages.push(page);
      hfPages.push({ page, ws, m: { left: mg.left, right: mg.right, header: mg.header, footer: mg.footer } });
      y = top; atTop = true;
      if (repeat && titleH < pageH * 0.4) for (const t of titleRows) { drawRow(t, page, y); y -= t.h; }
    };
    newPage(false);
    for (let i = 0; i < rows.length;) {
      let j = i, end = mergeEnd.get(rows[i].r) || 0;
      while (j < rows.length && (rows[j].r <= end || j === i)) { end = Math.max(end, mergeEnd.get(rows[j].r) || 0); j++; }
      const group = rows.slice(i, j);
      const gh = group.reduce((a, x) => a + x.h, 0);
      if (y - gh < bottom && !atTop) newPage(true);
      for (const row of group) {
        const h = Math.min(row.h, pageH);
        rowInfo.set(row.r, { page, y, h });
        drawRow({ ...row, h }, page, y);
        y -= h; atTop = false;
      }
      i = j;
    }

    // ---- images inside the used range ----
    let skipped = 0;
    for (const im of ws.getImages()) {
      const tl = im.range.tl;
      const r = Math.floor(tl.row) + 1, c = Math.floor(tl.col) + 1;
      const info = rowInfo.get(r);
      if (!info || c < b.c1 || c > b.c2) { skipped++; continue; }
      const media = wb.getImage(im.imageId);
      if (!media || !/^(png|jpe?g)$/i.test(media.extension)) { skipped++; continue; }
      let w, h;
      if (im.range.br) {
        const x1 = xAt(tl.col), x2 = xAt(im.range.br.col);
        w = x2 - x1; h = ySpan(tl.row, im.range.br.row);
      } else if (im.range.ext) { w = im.range.ext.width * PX * scale; h = im.range.ext.height * PX * scale; }
      else { skipped++; continue; }
      try {
        const bytes = media.buffer instanceof Uint8Array ? media.buffer : new Uint8Array(media.buffer);
        const emb = /png/i.test(media.extension) ? await doc.embedPng(bytes) : await doc.embedJpg(bytes);
        const yTop = info.y - (tl.row - Math.floor(tl.row)) * info.h;
        info.page.drawImage(emb, { x: left + xAt(tl.col), y: yTop - h, width: w, height: h });
      } catch { skipped++; }
    }
    for (const a of absImages.get(ws.name) || []) {
      const origCol = (c) => { const cc = ws.getColumn(c); return cc.hidden ? 0 : Math.round((cc.width ?? ws.properties.defaultColWidth ?? 8.43) * 7 + 5) * PX; };
      let x0 = 0;
      for (let c = 1; c < b.c1; c++) x0 += origCol(c);
      const xl = (a.x - x0) * scale;
      let cum = 0, hit = null;
      for (let r = 1; r <= b.r2 + 1 && !hit; r++) {
        const row = ws.getRow(r);
        const rh = row.hidden ? 0 : row.height || ws.properties.defaultRowHeight || 15;
        if (cum + rh > a.y) hit = { r, frac: rh ? (a.y - cum) / rh : 0 };
        cum += rh;
      }
      const info = hit && rowInfo.get(hit.r);
      if (!info || xl < 0 || xl > X[cols.length] || !/^(png|jpe?g)$/i.test(a.ext)) { skipped++; continue; }
      try {
        const emb = /png/i.test(a.ext) ? await doc.embedPng(a.bytes) : await doc.embedJpg(a.bytes);
        const w = a.w * scale, h = a.h * scale;
        info.page.drawImage(emb, { x: left + xl, y: info.y - hit.frac * info.h - h, width: w, height: h });
      } catch { skipped++; }
    }
    if (skipped) warnings.push(`Sheet "${ws.name}": ${skipped} image(s) outside the used range or in an unsupported format were not included.`);
    return { pages: sheetPages.length, landscape };

    // helpers that need sheet scope
    function xAt(colF) {
      const i = Math.floor(colF) - (b.c1 - 1);
      if (i < 0) return 0;
      if (i >= cols.length) return X[cols.length];
      return X[i] + (colF - Math.floor(colF)) * (X[i + 1] - X[i]);
    }
    function ySpan(r1f, r2f) {
      let t = 0;
      const rr1 = Math.floor(r1f) + 1, rr2 = Math.floor(r2f) + 1;
      for (let r = rr1; r <= rr2; r++) {
        const row = byR.get(r);
        if (!row) continue;
        const from = r === rr1 ? r1f - Math.floor(r1f) : 0;
        const to = r === rr2 ? r2f - Math.floor(r2f) : 1;
        t += row.h * (to - from);
      }
      return t;
    }
    function drawRow(row, pg, yTop) {
      const rowsH = (cell) => {
        if (cell.spanRows <= 1) return row.h;
        return rows.filter((x) => x.r >= row.r && x.r <= cell.spanR2).reduce((a, x) => a + x.h, 0);
      };
      for (const cell of row.cells) {
        const h = rowsH(cell);
        const x = left + cell.x;
        if (cell.fill) pg.drawRectangle({ x, y: yTop - h, width: cell.w, height: h, color: hex(cell.fill) });
      }
      for (const cell of row.cells) {
        const h = rowsH(cell);
        const x = left + cell.x;
        const edges = { top: [[x, yTop], [x + cell.w, yTop]], bottom: [[x, yTop - h], [x + cell.w, yTop - h]], left: [[x, yTop], [x, yTop - h]], right: [[x + cell.w, yTop], [x + cell.w, yTop - h]] };
        for (const [side, pts] of Object.entries(edges)) {
          const e = cell.bd[side];
          if (!e || !e.style) continue;
          pg.drawLine({ start: { x: pts[0][0], y: pts[0][1] }, end: { x: pts[1][0], y: pts[1][1] }, thickness: Math.max(0.25, (BORDER_W[e.style] || 0.5) * Math.max(scale, 0.6)), color: hex(col(e.color) || '#000000') });
        }
      }
      for (const cell of row.cells) {
        if (!cell.lines) continue;
        const h = rowsH(cell);
        const x = left + cell.x;
        const total = cell.lines.reduce((a, l) => a + l.h, 0);
        const pad = PAD * scale;
        let ty = cell.v === 'top' ? yTop - pad : cell.v === 'center' || cell.v === 'middle' ? yTop - (h - total) / 2 : yTop - h + pad + total;
        const inner = cell.w - 2 * pad - cell.indent;
        for (const line of cell.lines) {
          drawLine(doc, pg, fb, line, x + pad + cell.indent, ty);
          ty -= line.h;
        }
      }
    }
  }
}

function parsePrintTitles(s) {
  const m = /^\$?(\d+):\$?(\d+)$/.exec((s || '').replace(/^.*!/, '').trim());
  if (!m) return [];
  const out = [];
  for (let r = +m[1]; r <= +m[2]; r++) out.push(r);
  return out;
}
