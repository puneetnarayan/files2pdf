// Word (.docx) -> PDF pages, reading the document's own formatting (styles, spacing, tabs, tables, sections,
// headers/footers) and laying it out with Word-compatible font metrics.
import JSZip from 'jszip';
import { A4, hex, MIN_MARGIN } from './pdfKit.js';
import { famFor } from './fonts.js';
import { layoutParagraph, drawLine } from './layout.js';
import { loadPackage, buildStyles, buildNumbering, Parser, parseSect, child, attr } from './docxParse.js';

const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const relAttr = (el, n) => el.getAttributeNS(R_NS, n) ?? el.getAttribute('r:' + n);
const DEFAULT_SECT = { w: 612, h: 792, landscape: false, top: 72, bottom: 72, left: 72, right: 72, header: 36, footer: 36, titlePg: false, type: 'nextPage', headers: {}, footers: {}, cols: 1 };

/** Read the page size/orientation of the document's last (body-level) section. Used for the file list. */
export async function detectDocxPage(arrayBuffer) {
  try {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const xml = await zip.file('word/document.xml').async('string');
    const all = [...xml.matchAll(/<w:pgSz\b[^>]*>/g)];
    if (!all.length) return { size: A4, landscape: false, declared: false };
    const tag = all[all.length - 1][0];
    const num = (n) => Number((tag.match(new RegExp(`w:${n}="(\\d+)"`)) || [])[1]);
    const orient = (tag.match(/w:orient="(\w+)"/) || [])[1];
    const w = num('w') / 20;
    const h = num('h') / 20;
    if (!(w > 150 && h > 150 && w < 2000 && h < 2000)) return { size: A4, landscape: orient === 'landscape', declared: false };
    const landscape = orient === 'landscape' || w > h;
    return { size: landscape ? [Math.max(w, h), Math.min(w, h)] : [Math.min(w, h), Math.max(w, h)], landscape, declared: true };
  } catch {
    return { size: A4, landscape: false, declared: false };
  }
}

// ---------- images ----------
async function toPng(bytes, mime) {
  const bmp = await createImageBitmap(new Blob([bytes], { type: mime }));
  const c = new OffscreenCanvas(bmp.width, bmp.height);
  c.getContext('2d').drawImage(bmp, 0, 0);
  return new Uint8Array(await (await c.convertToBlob({ type: 'image/png' })).arrayBuffer());
}

async function loadImages(doc, pkg, partDoc, rels, warnings) {
  const out = new Map();
  const rids = new Set();
  for (const b of partDoc.getElementsByTagNameNS('*', 'blip')) rids.add(relAttr(b, 'embed'));
  for (const im of partDoc.getElementsByTagNameNS('*', 'imagedata')) rids.add(relAttr(im, 'id'));
  for (const rid of rids) {
    const rel = rid && rels[rid];
    const file = rel && !rel.ext && pkg.zip.file(rel.target);
    if (!file) continue;
    try {
      let bytes = await file.async('uint8array');
      const ext = rel.target.split('.').pop().toLowerCase();
      let emb;
      if (ext === 'png') emb = await doc.embedPng(bytes);
      else if (ext === 'jpg' || ext === 'jpeg') emb = await doc.embedJpg(bytes);
      else if (['gif', 'bmp', 'webp'].includes(ext)) emb = await doc.embedPng(await toPng(bytes, 'image/' + ext));
      else continue; // emf / wmf / svg / tiff
      out.set(rid, { emb, w: emb.width, h: emb.height });
    } catch {
      warnings.push('An image could not be read and was skipped.');
    }
  }
  return out;
}

// ---------- paragraph / table layout ----------
let FS = 1; // font scale for the current render attempt (shrunk slightly to avoid a trailing blank page)
const runObj = (r) => ({
  fam: famFor(r.font || 'Times New Roman'), b: r.b, i: r.i, u: r.u, s: r.s, color: r.color,
  highlight: r.highlight, shade: r.shade, size: (r.vert ? (r.size || 10) * 0.65 : r.size || 10) * FS,
  raise: (r.vert === 'sup' ? (r.size || 10) * 0.35 : r.vert === 'sub' ? -(r.size || 10) * 0.14 : 0) * FS,
});

function layoutPara(env, b, areaW, fields) {
  const e = b.eff;
  const ind = e.ind || {};
  let runs = b.runs.map((r) => { const o = r.field ? { ...r, field: undefined, text: fields[r.field] ?? '1' } : r; return FS === 1 || !o.size ? o : { ...o, size: o.size * FS, raise: (o.raise || 0) * FS }; });
  if (b.label) {
    const lo = runObj(b.label.r);
    const lead = [{ ...lo, text: b.label.text }];
    if (b.label.suff === 'tab') lead.push({ ...lo, tab: true });
    else if (b.label.suff === 'space') lead.push({ ...lo, text: ' ' });
    runs = lead.concat(runs);
  }
  const mark = runObj(b.markR);
  const lines = layoutParagraph(env.fb, runs, {
    width: areaW,
    left: ind.left || 0,
    right: ind.right || 0,
    first: ind.first || 0,
    align: e.jc || 'left',
    tabs: (e.tabs || []).filter((t) => t.type !== 'clear').sort((a, c) => a.pos - c.pos),
    defTab: env.pkg.defTab,
    line: e.sp && e.sp.line ? { val: e.sp.line, rule: e.sp.rule } : null,
    emptyFont: env.fb.get(mark.fam, mark.b, mark.i),
    emptySize: mark.size,
    keepLeadingSpaces: true,
  });
  return lines;
}

const paraDecor = (e, areaW) => (e.shade || (e.bdr && Object.values(e.bdr).some(Boolean)) ? { shade: e.shade, bdr: e.bdr, left: (e.ind && e.ind.left) || 0, right: (e.ind && e.ind.right) || 0, areaW } : null);

/** Flatten blocks into atoms (gap | line | tbl) at a given width. Used for table cells and header/footer. */
function blocksToAtoms(env, blocks, width, fields) {
  const atoms = [];
  let prev = null;
  for (const b of blocks) {
    if (b.type === 'p') {
      const sp = b.eff.sp || {};
      let before = sp.before || 0;
      if (prev && prev.type === 'p' && b.eff.ctx && prev.styleId === b.styleId) {
        before = 0;
        atoms.length && atoms[atoms.length - 1].t === 'gap' && (atoms[atoms.length - 1].h = 0);
      }
      if (before) atoms.push({ t: 'gap', h: before });
      const lines = layoutPara(env, b, width, fields);
      const deco = paraDecor(b.eff, width);
      lines.forEach((line, k) => atoms.push({ t: 'line', line, h: line.h, deco: deco && { ...deco, first: k === 0, last: k === lines.length - 1 }, anchors: k === 0 ? b.anchors : null }));
      if (sp.after) atoms.push({ t: 'gap', h: sp.after });
    } else if (b.type === 'tbl') {
      const lay = layoutTable(env, b, width, fields);
      atoms.push({ t: 'tbl', lay, h: lay.rows.reduce((a, r) => a + r.h, 0) });
    }
    prev = b;
  }
  return atoms;
}
const atomsH = (atoms) => atoms.reduce((a, x) => a + x.h, 0);

function layoutTable(env, t, areaW, fields) {
  let grid = t.grid.filter((g) => g > 0);
  if (!grid.length) {
    const n = Math.max(1, ...t.rows.map((r) => r.cells.reduce((a, c) => a + c.span, r.gridBefore)));
    grid = Array(n).fill(areaW / n);
  }
  const nCols = grid.length;
  const colX = [0];
  for (const g of grid) colX.push(colX[colX.length - 1] + g);
  const total = colX[nCols];
  let x = t.ind || 0;
  if (env.pkg.compat < 15) x -= t.mar.left;
  if (t.jc === 'center') x = (areaW - total) / 2;
  else if (t.jc === 'right' || t.jc === 'end') x = areaW - total;

  const rows = t.rows.map((r, ri) => ({
    h: 0, rule: r.rule, height: r.height, header: r.header, cantSplit: r.cantSplit,
    cells: r.cells.map((c) => {
      const w = colX[Math.min(nCols, c.col + c.span)] - colX[Math.min(nCols, c.col)];
      const mar = { ...t.mar, ...c.mar };
      const cell = { src: c, x: colX[Math.min(nCols, c.col)], w, mar, valign: c.valign, shade: c.shade, skip: c.vmerge === 'continue', rowspan: 1, atoms: [] };
      if (!cell.skip) {
        cell.atoms = blocksToAtoms(env, c.blocks, Math.max(10, w - mar.left - mar.right), fields);
        cell.h = atomsH(cell.atoms) + mar.top + mar.bottom;
      }
      return cell;
    }),
  }));
  // vertical merges
  rows.forEach((row, ri) => {
    for (const cell of row.cells) {
      if (cell.src.vmerge !== 'restart') continue;
      let n = 1;
      while (ri + n < rows.length && rows[ri + n].cells.some((c) => c.src.col === cell.src.col && c.src.vmerge === 'continue')) n++;
      cell.rowspan = n;
    }
  });
  rows.forEach((row) => {
    let h = 0;
    for (const c of row.cells) if (!c.skip && c.rowspan === 1) h = Math.max(h, c.h);
    if (row.rule === 'exact') h = row.height;
    else if (row.height) h = Math.max(h, row.height);
    row.h = Math.max(h, row.cells.length ? 0 : 12);
  });
  rows.forEach((row, ri) => {
    for (const c of row.cells) {
      if (c.rowspan > 1) {
        const have = rows.slice(ri, ri + c.rowspan).reduce((a, r) => a + r.h, 0);
        if (c.h > have) rows[ri + c.rowspan - 1].h += c.h - have;
      }
    }
  });
  // borders
  const B = t.borders;
  rows.forEach((row, ri) => {
    for (const c of row.cells) {
      const cb = c.src.borders || {};
      const lastRow = ri + c.rowspan >= rows.length;
      const pick = (side, fallback) => (cb[side] !== undefined ? cb[side] : fallback);
      c.bdr = {
        top: pick('top', ri === 0 ? B.top : B.insideH),
        bottom: pick('bottom', lastRow ? B.bottom : B.insideH),
        left: pick('left', c.src.col === 0 ? B.left : B.insideV),
        right: pick('right', c.src.col + c.src.span >= nCols ? B.right : B.insideV),
      };
    }
  });
  let headerCount = 0;
  while (headerCount < rows.length && rows[headerCount].header) headerCount++;
  return { x, w: total, rows, headerCount };
}

// ---------- drawing ----------
function drawEdge(page, x1, y1, x2, y2, b) {
  if (!b) return;
  const dash = b.val === 'dashed' ? [3, 2] : b.val === 'dotted' ? [1, 1.5] : undefined;
  const opts = { start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: b.w, color: hex(b.color) };
  if (dash) opts.dashArray = dash;
  page.drawLine(opts);
  if (b.val === 'double') {
    const o = b.w * 1.6;
    page.drawLine({ ...opts, start: { x: x1 + (y1 === y2 ? 0 : o), y: y1 + (y1 === y2 ? o : 0) }, end: { x: x2 + (y1 === y2 ? 0 : o), y: y2 + (y1 === y2 ? o : 0) } });
  }
}

function drawLineAtom(env, page, x0, yTop, a, geom) {
  const d = a.deco;
  if (d) {
    const xl = x0 + d.left;
    const xr = x0 + d.areaW - d.right;
    if (d.shade) page.drawRectangle({ x: xl, y: yTop - a.h, width: xr - xl, height: a.h, color: hex(d.shade) });
    if (d.bdr) {
      drawEdge(page, xl, yTop, xl, yTop - a.h, d.bdr.left);
      drawEdge(page, xr, yTop, xr, yTop - a.h, d.bdr.right);
      if (d.first) drawEdge(page, xl, yTop, xr, yTop, d.bdr.top);
      if (d.last) drawEdge(page, xl, yTop - a.h, xr, yTop - a.h, d.bdr.bottom);
    }
  }
  if (a.anchors && geom) for (const an of a.anchors) drawAnchor(page, an, geom, yTop);
  drawLine(env.doc, page, env.fb, a.line, x0, yTop);
}

function drawAnchor(page, an, g, paraTop) {
  const pos = (spec, size, page0, areaStart, areaSize) => {
    const base = spec.from === 'page' ? page0 : areaStart;
    const span = spec.from === 'page' ? g.pageDim[page0 ? 1 : 0] : areaSize;
    if (spec.align === 'center') return base + (span - size) / 2;
    if (spec.align === 'right' || spec.align === 'bottom') return base + span - size;
    return base + spec.off;
  };
  const x = an.h_.from === 'page' ? (an.h_.align === 'center' ? (g.pw - an.w) / 2 : an.h_.align === 'right' ? g.pw - an.w : an.h_.off) : pos(an.h_, an.w, 0, g.left, g.areaW);
  let yTop;
  if (an.v_.from === 'page') yTop = an.v_.align === 'center' ? (g.ph + an.h) / 2 : an.v_.align === 'bottom' ? an.h : g.ph - an.v_.off;
  else if (an.v_.from === 'margin') yTop = an.v_.align === 'center' ? (g.top + g.bottom + an.h) / 2 : an.v_.align === 'bottom' ? g.bottom + an.h : g.top - an.v_.off;
  else yTop = paraTop - an.v_.off;
  page.drawImage(an.emb, { x, y: yTop - an.h, width: an.w, height: an.h });
}

function drawAtoms(env, page, x0, yTop, atoms, geom) {
  let y = yTop;
  for (const a of atoms) {
    if (a.t === 'line') drawLineAtom(env, page, x0, y, a, geom);
    else if (a.t === 'tbl') drawTable(env, page, x0 + a.lay.x, y, a.lay);
    y -= a.h;
  }
  return y;
}

function drawRowCells(env, page, x0, yTop, row, spanH, content, h) {
  for (const c of row.cells) {
    if (c.skip) continue;
    const ch = spanH(c);
    if (c.shade) page.drawRectangle({ x: x0 + c.x, y: yTop - ch, width: c.w, height: ch, color: hex(c.shade) });
  }
  for (const c of row.cells) {
    if (c.skip) continue;
    const atoms = content(c);
    const ch = spanH(c);
    const inner = ch - c.mar.top - c.mar.bottom;
    const used = atomsH(atoms);
    const off = c.valign === 'center' ? (inner - used) / 2 : c.valign === 'bottom' ? inner - used : 0;
    drawAtoms(env, page, x0 + c.x + c.mar.left, yTop - c.mar.top - Math.max(0, off), atoms, null);
  }
  for (const c of row.cells) {
    if (c.skip) continue;
    const ch = spanH(c);
    const l = x0 + c.x;
    const r = l + c.w;
    drawEdge(page, l, yTop, r, yTop, c.bdr.top);
    drawEdge(page, l, yTop - ch, r, yTop - ch, c.bdr.bottom);
    drawEdge(page, l, yTop, l, yTop - ch, c.bdr.left);
    drawEdge(page, r, yTop, r, yTop - ch, c.bdr.right);
  }
}

function drawTable(env, page, x0, yTop, lay) {
  let y = yTop;
  lay.rows.forEach((row, ri) => {
    const spanH = (c) => lay.rows.slice(ri, ri + c.rowspan).reduce((a, r) => a + r.h, 0);
    drawRowCells(env, page, x0, y, row, spanH, (c) => c.atoms, row.h);
    y -= row.h;
  });
}

// ---------- page flow ----------
class Flow {
  constructor(env) {
    Object.assign(this, { env, pages: [], sec: null, secIdx: -1, y: 0, atTop: true, forceTop: true, page: null });
  }
  get areaW() {
    return this.sec.w - this.sec.left - this.sec.right;
  }
  get geom() {
    return { pw: this.sec.w, ph: this.sec.h, left: this.sec.left, areaW: this.areaW, top: this.top, bottom: this.bottom, pageDim: [this.sec.w, this.sec.h] };
  }
  startSection(i) {
    const prev = this.sec;
    this.secIdx = i;
    this.sec = this.env.secs[i];
    const sameBox = prev && prev.w === this.sec.w && prev.h === this.sec.h;
    if (!prev || this.sec.type !== 'continuous' || !sameBox) this.newPage(true, true);
    else this.recalcBounds(false);
  }
  recalcBounds(first) {
    const s = this.sec;
    const variant = first && s.titlePg ? 'first' : 'default';
    const hh = this.env.hfHeight(s, 'header', variant);
    const fh = this.env.hfHeight(s, 'footer', variant);
    this.top = s.h - Math.max(s.top, hh ? s.header + hh : 0);
    this.bottom = Math.max(s.bottom, fh ? s.footer + fh : 0);
  }
  newPage(explicit, firstOfSection = false) {
    if (this.pages.length) this.pages[this.pages.length - 1].ink = !!this.inkPage;
    this.inkPage = false;
    this.recalcBounds(firstOfSection);
    this.page = this.env.doc.addPage([this.sec.w, this.sec.h]);
    this.pages.push({ page: this.page, secIdx: this.secIdx, first: firstOfSection });
    this.y = this.top;
    this.atTop = true;
    this.forceTop = explicit;
  }
  get avail() {
    return this.y - this.bottom;
  }
  advance(h) {
    this.y -= h;
    this.atTop = false;
  }

  placeBlocks(blocks) {
    for (let bi = 0; bi < blocks.length; bi++) {
      const b = blocks[bi];
      if (b.sec !== this.secIdx) this.startSection(b.sec);
      if (b.type === 'p') this.placePara(b, blocks[bi + 1], blocks[bi - 1]);
      else if (b.type === 'tbl') this.placeTable(b);
    }
  }

  placePara(b, next, prev) {
    const e = b.eff;
    const sp = e.sp || {};
    const lines = layoutPara(this.env, b, this.areaW, this.env.bodyFields);
    const n = lines.length;
    if (b.label || (b.anchors && b.anchors.length) || b.runs.some((r) => r.img || (r.text && r.text.trim()))) this.inkPage = true;
    let before = sp.before || 0;
    let after = sp.after || 0;
    if (prev && prev.type === 'p' && e.ctx && prev.styleId === b.styleId) before = 0;
    if (next && next.type === 'p' && next.eff.ctx && next.styleId === b.styleId) after = 0;
    if (e.pageBreakBefore && !this.atTop) this.newPage(true);
    if (!this.atTop || this.forceTop) this.y -= Math.min(before, Math.max(0, this.avail));
    const total = atomsH(lines);
    // keep with next
    if (e.keepNext && !this.atTop && next) {
      let nh = 0;
      if (next.type === 'p') {
        const nl = layoutPara(this.env, next, this.areaW, this.env.bodyFields);
        nh = (next.eff.sp?.before || 0) + nl.slice(0, 2).reduce((a, l) => a + l.h, 0);
      } else if (next.type === 'tbl') {
        const lay = layoutTable(this.env, next, this.areaW, this.env.bodyFields);
        nh = lay.rows[0] ? lay.rows[0].h : 0;
      }
      if (total + nh > this.avail && total + nh <= this.top - this.bottom) this.newPage(false);
    }
    const deco = paraDecor(e, this.areaW);
    const widow = e.widow !== false;
    let i = 0;
    while (i < n) {
      let k = 0;
      let h = 0;
      while (i + k < n && h + lines[i + k].h <= this.avail + 0.01) {
        h += lines[i + k].h;
        k++;
      }
      const remain = n - i;
      if (k < remain) {
        if (e.keepLines && i === 0 && !this.atTop) k = 0;
        else if (widow && remain >= 2) {
          if (i === 0 && k < 2 && !this.atTop) k = 0;
          else if (remain - k === 1) k = k > 2 ? k - 1 : i === 0 && !this.atTop ? 0 : k;
        }
      }
      if (k === 0) {
        if (this.atTop) k = 1;
        else {
          this.newPage(false);
          continue;
        }
      }
      for (let j = i; j < i + k; j++) {
        const atom = { line: lines[j].line || lines[j], h: lines[j].h, deco: deco && { ...deco, first: j === 0, last: j === n - 1 }, anchors: j === 0 ? b.anchors : null };
        drawLineAtom(this.env, this.page, this.sec.left, this.y, atom, this.geom);
        this.advance(lines[j].h);
        if (lines[j].pageBreak) {
          this.newPage(true);
        }
      }
      i += k;
      if (i < n && this.atTop === false) this.newPage(false);
    }
    this.y -= Math.min(after, Math.max(0, this.avail));
  }

  placeTable(t) {
    this.inkPage = true;
    const lay = layoutTable(this.env, t, this.areaW, this.env.bodyFields);
    const x0 = this.sec.left + lay.x;
    const rows = lay.rows;
    const pageH = this.top - this.bottom;
    const headerRows = rows.slice(0, lay.headerCount);
    const drawHeaders = () => {
      for (const hr of headerRows) {
        drawRowCells(this.env, this.page, x0, this.y, hr, () => hr.h, (c) => c.atoms, hr.h);
        this.advance(hr.h);
      }
    };
    for (let ri = 0; ri < rows.length; ri++) {
      const row = rows[ri];
      const span = Math.max(1, ...row.cells.map((c) => c.rowspan));
      const group = rows.slice(ri, ri + span);
      const gh = group.reduce((a, r) => a + r.h, 0);
      const spanFor = (idx) => (c) => rows.slice(idx, idx + c.rowspan).reduce((a, r) => a + r.h, 0);
      if (span > 1 || row.cantSplit || row.rule === 'exact' || row.h <= this.avail) {
        if (gh > this.avail && !this.atTop) {
          this.newPage(false);
          if (ri >= lay.headerCount) drawHeaders();
        }
        group.forEach((r, gi) => {
          drawRowCells(this.env, this.page, x0, this.y, r, spanFor(ri + gi), (c) => c.atoms, r.h);
          this.advance(r.h);
        });
        ri += span - 1;
        continue;
      }
      // a row that does not fit: split between lines
      const pending = row.cells.map((c) => (c.skip ? [] : c.atoms.slice()));
      let firstChunk = true;
      for (;;) {
        const av = this.avail;
        const takes = row.cells.map((c, k) => {
          const out = [];
          let h = 0;
          const room = av - c.mar.top - c.mar.bottom;
          if (!firstChunk) while (pending[k].length && pending[k][0].t === 'gap') pending[k].shift();
          while (pending[k].length && (h + pending[k][0].h <= room || (!out.length && this.atTop))) {
            h += pending[k][0].h;
            out.push(pending[k].shift());
          }
          return { out, h };
        });
        const more = pending.some((p) => p.length);
        if (more && takes.every((t2) => !t2.out.length)) {
          this.newPage(false);
          drawHeaders();
          continue;
        }
        const chunkH = Math.max(12, ...row.cells.map((c, k) => takes[k].h + c.mar.top + c.mar.bottom));
        const idx = new Map(row.cells.map((c, k) => [c, k]));
        drawRowCells(this.env, this.page, x0, this.y, row, () => chunkH, (c) => takes[idx.get(c)].out, chunkH);
        this.advance(chunkH);
        firstChunk = false;
        if (!more) break;
        this.newPage(false);
        drawHeaders();
      }
    }
  }
}

// ---------- main ----------
export async function renderDocx(ctx, arrayBuffer) {
  const { doc } = ctx;
  let res, shrunk = false;
  for (const fs of [1, 0.97, 0.94, 0.91]) {
    const before = doc.getPageCount();
    FS = fs;
    res = await renderDocxOnce(ctx, arrayBuffer);
    const added = doc.getPageCount() - before;
    if (!res.trailingBlank) { shrunk = fs < 1; break; }
    if (fs === 0.91) { doc.removePage(doc.getPageCount() - 1); res.pages = added - 1; shrunk = true; break; } // still blank: drop it
    for (let i = 0; i < added; i++) doc.removePage(doc.getPageCount() - 1);
  }
  FS = 1;
  if (shrunk) res.warnings.push('Font size was reduced slightly to avoid a blank trailing page.');
  delete res.trailingBlank;
  return res;
}

async function renderDocxOnce({ doc, fb }, arrayBuffer) {
  const warnings = [];
  const zip = await JSZip.loadAsync(arrayBuffer);
  const pkg = await loadPackage(zip);
  if (!pkg.document) throw new Error('Not a Word document');
  const styles = buildStyles(pkg);

  // fonts used by the document
  const names = new Set();
  for (const f of zip.file(/^word\/(document|styles|numbering|header\d*|footer\d*)\.xml$/)) {
    const t = await f.async('string');
    for (const m of t.matchAll(/w:(?:ascii|hAnsi)="([^"]+)"/g)) names.add(m[1]);
    if (/asciiTheme|hAnsiTheme/.test(t)) names.add(pkg.T.minor).add(pkg.T.major);
  }
  const fams = new Set([...names].map(famFor));
  if (!names.size) fams.add(famFor('Times New Roman'));
  await Promise.all([...fams].map((f) => fb.ensure(f)));

  const images = await loadImages(doc, pkg, pkg.document, pkg.docRels, warnings);
  const parser = new Parser(pkg, styles, buildNumbering(pkg), 'word/document.xml', pkg.docRels, images, warnings);
  const body = pkg.document.getElementsByTagNameNS('*', 'body')[0];
  const blocks = parser.blocks(body);
  const finalSect = child(body, 'sectPr');
  parser.sections.push(finalSect ? parseSect(finalSect) : DEFAULT_SECT);
  const secs = parser.sections;
  for (const s of secs) { s.top = Math.max(s.top, MIN_MARGIN); s.bottom = Math.max(s.bottom, MIN_MARGIN); s.left = Math.max(s.left, MIN_MARGIN); s.right = Math.max(s.right, MIN_MARGIN); }
  if (secs.some((s) => s.cols > 1)) warnings.push('Multi-column layout is shown as a single column.');

  // headers and footers
  const hfCache = new Map();
  const hfBlocks = async (rid) => {
    if (!rid || !pkg.docRels[rid]) return null;
    if (hfCache.has(rid)) return hfCache.get(rid);
    const rel = pkg.docRels[rid];
    const x = await pkg.xml(rel.target);
    const rels = await pkg.rels(rel.target);
    const imgs = await loadImages(doc, pkg, x, rels, warnings);
    const blocksHf = new Parser(pkg, styles, buildNumbering(pkg), rel.target, rels, imgs, warnings).blocks(x.documentElement);
    hfCache.set(rid, blocksHf);
    return blocksHf;
  };
  for (const s of secs) for (const rid of [...Object.values(s.headers), ...Object.values(s.footers)]) await hfBlocks(rid);

  const env = { doc, fb, pkg, styles, secs, warnings, bodyFields: { PAGE: '1', NUMPAGES: '1', SECTIONPAGES: '1' } };
  const heightCache = new Map();
  env.hfHeight = (s, kind, variant) => {
    const rid = (kind === 'header' ? s.headers : s.footers)[variant];
    const blocksHf = rid && hfCache.get(rid);
    if (!blocksHf) return 0;
    const key = rid + '|' + s.w + '|' + s.left + '|' + s.right;
    if (!heightCache.has(key)) heightCache.set(key, atomsH(blocksToAtoms(env, blocksHf, s.w - s.left - s.right, env.bodyFields)));
    return heightCache.get(key);
  };

  const flow = new Flow(env);
  flow.startSection(0);
  flow.placeBlocks(blocks);
  flow.pages[flow.pages.length - 1].ink = !!flow.inkPage;
  const N = flow.pages.length;

  // headers / footers with real page numbers
  flow.pages.forEach((rec, idx) => {
    const s = secs[rec.secIdx];
    const variant = rec.first && s.titlePg ? 'first' : 'default';
    const fields = { PAGE: String(idx + 1), NUMPAGES: String(N), SECTIONPAGES: String(N) };
    const areaW = s.w - s.left - s.right;
    const geom = { pw: s.w, ph: s.h, left: s.left, areaW, top: s.h - s.top, bottom: s.bottom, pageDim: [s.w, s.h] };
    const hb = hfCache.get(s.headers[variant]);
    if (hb) drawAtoms(env, rec.page, s.left, s.h - s.header, blocksToAtoms(env, hb, areaW, fields), geom);
    const fbk = hfCache.get(s.footers[variant]);
    if (fbk) {
      const atoms = blocksToAtoms(env, fbk, areaW, fields);
      drawAtoms(env, rec.page, s.left, s.footer + atomsH(atoms), atoms, geom);
    }
  });

  const kinds = new Set(flow.pages.map((p) => secs[p.secIdx].landscape));
  return {
    pages: N,
    trailingBlank: N > 1 && !flow.pages[N - 1].ink,
    orientation: kinds.size > 1 ? 'Mixed' : [...kinds][0] ? 'Landscape' : 'Portrait',
    warnings: [...new Set(warnings)],
  };
}
