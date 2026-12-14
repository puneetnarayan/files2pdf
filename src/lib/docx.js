// Word (.docx) -> PDF pages. mammoth gives semantic HTML; we lay it out with pdf-lib.
import mammoth from 'mammoth/mammoth.browser.js';
import JSZip from 'jszip';
import { A4, MARGINS, LINE_H, hex } from './pdfKit.js';
import { layoutRuns, measureRuns, drawLine } from './layout.js';

const BODY = 10.5;
const HEAD = { h1: 18, h2: 15, h3: 13, h4: 11.5, h5: 11, h6: 10.5 };
const LIST_INDENT = 18;
const PAD = 3.5;
const BORDER = '#9A9A9A';

/** Read the page size/orientation the document itself declares (last section = body-level). */
export async function detectDocxPage(arrayBuffer) {
  try {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const xml = await zip.file('word/document.xml').async('string');
    const all = [...xml.matchAll(/<w:pgSz\b[^>]*>/g)];
    if (!all.length) return { size: A4, landscape: false, declared: false };
    const tag = all[all.length - 1][0];
    const num = (n) => Number((tag.match(new RegExp(`w:${n}="(\\d+)"`)) || [])[1]);
    const orient = (tag.match(/w:orient="(\w+)"/) || [])[1];
    let w = num('w') / 20;
    let h = num('h') / 20;
    if (!(w > 150 && h > 150 && w < 2000 && h < 2000)) return { size: A4, landscape: orient === 'landscape', declared: false };
    const landscape = orient === 'landscape' || w > h;
    const [lo, hi] = [Math.min(w, h), Math.max(w, h)];
    return { size: landscape ? [hi, lo] : [lo, hi], landscape, declared: true };
  } catch {
    return { size: A4, landscape: false, declared: false };
  }
}

// ---------- Word list numbering ----------
// mammoth starts a new <ol> after any interruption, so numbers restart at 1. Word keeps counting within
// the same list. Recompute Word's own labels from numbering.xml and match them to <li> elements by order.
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const wAttr = (el, name) => (el ? el.getAttributeNS(W_NS, name) ?? el.getAttribute('w:' + name) : null);
const wChild = (el, name) => (el ? [...el.children].find((c) => c.localName === name) : null);
const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
function formatNum(n, fmt) {
  if (fmt === 'lowerLetter' || fmt === 'upperLetter') {
    let t = '';
    for (let k = n; k > 0; k = Math.floor((k - 1) / 26)) t = String.fromCharCode(97 + ((k - 1) % 26)) + t;
    return fmt === 'upperLetter' ? t.toUpperCase() : t;
  }
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    let t = '';
    let k = n;
    for (const [v, r] of ROMAN) while (k >= v) { t += r; k -= v; }
    return fmt === 'upperRoman' ? t.toUpperCase() : t;
  }
  if (fmt === 'decimalZero') return String(n).padStart(2, '0');
  return String(n);
}

async function numberingLabels(zip) {
  const read = async (name) => {
    const f = zip.file(name);
    return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null;
  };
  const numDoc = await read('word/numbering.xml');
  const docDoc = await read('word/document.xml');
  if (!numDoc || !docDoc) return null;
  const styleDoc = await read('word/styles.xml');

  const abstracts = {};
  for (const a of numDoc.getElementsByTagName('w:abstractNum')) {
    const lv = {};
    for (const l of a.getElementsByTagName('w:lvl')) {
      lv[wAttr(l, 'ilvl')] = {
        start: parseInt(wAttr(wChild(l, 'start'), 'val') ?? '1', 10),
        fmt: wAttr(wChild(l, 'numFmt'), 'val') || 'decimal',
        text: wAttr(wChild(l, 'lvlText'), 'val') ?? '',
      };
    }
    abstracts[wAttr(a, 'abstractNumId')] = lv;
  }
  const nums = {};
  for (const n of numDoc.getElementsByTagName('w:num')) {
    const overrides = {};
    for (const o of n.getElementsByTagName('w:lvlOverride')) {
      const so = wChild(o, 'startOverride');
      if (so) overrides[wAttr(o, 'ilvl')] = parseInt(wAttr(so, 'val'), 10);
    }
    nums[wAttr(n, 'numId')] = { abs: wAttr(wChild(n, 'abstractNumId'), 'val'), overrides };
  }
  const styleNum = {};
  if (styleDoc) {
    for (const st of styleDoc.getElementsByTagName('w:style')) {
      const np = wChild(wChild(st, 'pPr'), 'numPr');
      if (np) styleNum[wAttr(st, 'styleId')] = { numId: wAttr(wChild(np, 'numId'), 'val'), ilvl: wAttr(wChild(np, 'ilvl'), 'val') || '0' };
    }
  }

  const counters = {}; // abstractNumId -> [counts per level]
  const seenNum = new Set();
  const labels = [];
  for (const p of docDoc.getElementsByTagName('w:p')) {
    const pPr = wChild(p, 'pPr');
    let np = wChild(pPr, 'numPr');
    let numId = np ? wAttr(wChild(np, 'numId'), 'val') : null;
    let ilvl = np ? wAttr(wChild(np, 'ilvl'), 'val') || '0' : '0';
    if (!np) {
      const sid = wAttr(wChild(pPr, 'pStyle'), 'val');
      if (sid && styleNum[sid]) ({ numId, ilvl } = styleNum[sid]);
    }
    if (!numId || numId === '0' || !nums[numId]) continue;
    const { abs, overrides } = nums[numId];
    const levels = abstracts[abs];
    if (!levels || !levels[ilvl]) return null;
    const cnt = (counters[abs] = counters[abs] || []);
    const L = parseInt(ilvl, 10);
    if (!seenNum.has(numId)) {
      seenNum.add(numId);
      for (const [lv, v] of Object.entries(overrides)) cnt[lv] = v - 1;
    }
    cnt[L] = (cnt[L] === undefined ? levels[ilvl].start - 1 : cnt[L]) + 1;
    for (let k = L + 1; k < cnt.length; k++) cnt[k] = undefined;
    const lvl = levels[ilvl];
    if (lvl.fmt === 'bullet') labels.push({ bullet: true });
    else if (lvl.fmt === 'none') labels.push({ text: '' });
    else {
      labels.push({
        text: lvl.text.replace(/%(\d)/g, (_, d) => {
          const k = parseInt(d, 10) - 1;
          const lk = levels[String(k)] || lvl;
          const v = cnt[k] === undefined ? lk.start : cnt[k];
          return formatNum(v, lk.fmt);
        }),
      });
    }
  }
  return labels;
}

class Flow {
  constructor(ctx, size) {
    this.ctx = ctx;
    this.size = size;
    this.contentW = size[0] - MARGINS.left - MARGINS.right;
    this.top = size[1] - MARGINS.top;
    this.bottom = MARGINS.bottom;
    this.pages = 0;
    this.newPage();
  }
  get pageH() {
    return this.top - this.bottom;
  }
  newPage() {
    this.page = this.ctx.doc.addPage(this.size);
    this.pages++;
    this.y = this.top;
    this.atTop = true;
  }
  drawItem(it, x0, yTop) {
    const { doc, fonts } = this.ctx;
    if (it.type === 'line') {
      const baseline = yTop - it.h * 0.76;
      if (it.bullet) {
        const b = layoutRuns(fonts, [{ text: it.bullet.text, b: it.bullet.b }], 200, it.size)[0];
        drawLine(doc, this.page, fonts, b, x0 + it.x - 4 - b.w, baseline);
      }
      drawLine(doc, this.page, fonts, it.line, x0 + it.x, baseline);
    } else if (it.type === 'img') {
      this.page.drawImage(it.img, { x: x0 + it.x, y: yTop - it.h + 2, width: it.w, height: it.h - 4 });
    }
  }
  place(items) {
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.type === 'gap') {
        if (!this.atTop) this.y -= Math.min(it.h, Math.max(0, this.y - this.bottom));
        continue;
      }
      if (it.type === 'table') {
        this.placeTable(it);
        continue;
      }
      let need = it.h;
      if (it.keepNext) {
        for (let j = i + 1; j < items.length; j++) {
          need += items[j].h || 0;
          if (items[j].type !== 'gap') break;
        }
      }
      if (this.y - need < this.bottom && !this.atTop) this.newPage();
      this.drawItem(it, MARGINS.left, this.y);
      this.y -= it.h;
      this.atTop = false;
    }
  }
  placeTable(t) {
    const x0 = MARGINS.left;
    const sumH = (items) => items.reduce((a, b) => a + b.h, 0);
    for (const row of t.rows) {
      const pending = row.cells.map((c) => c.items.slice());
      const fullH = Math.max(14, ...row.cells.map((c) => sumH(c.items))) + 2 * PAD;
      if (!this.atTop && this.y - fullH < this.bottom && fullH <= this.pageH) this.newPage();
      for (;;) {
        const avail = this.y - this.bottom - 2 * PAD;
        const take = pending.map((items) => {
          const out = [];
          let h = 0;
          while (items.length && (h + items[0].h <= avail || (this.atTop && !out.length))) {
            h += items[0].h;
            out.push(items.shift());
          }
          return { out, h };
        });
        const remaining = pending.some((p) => p.length);
        if (remaining && take.every((t2) => !t2.out.length)) {
          this.newPage();
          continue;
        }
        const chunkH = Math.max(14, ...take.map((t2) => t2.h)) + 2 * PAD;
        row.cells.forEach((c, k) => {
          const cx = x0 + c.x;
          this.page.drawRectangle({
            x: cx, y: this.y - chunkH, width: c.w, height: chunkH,
            color: c.fill ? hex(c.fill) : undefined, borderColor: hex(BORDER), borderWidth: 0.5,
          });
          let yy = this.y - PAD;
          for (const it of take[k].out) {
            this.drawItem(it, cx + PAD, yy);
            yy -= it.h;
          }
        });
        this.y -= chunkH;
        this.atTop = false;
        if (!remaining) break;
        this.newPage();
      }
    }
    this.y -= 6;
  }
}

// ---------- HTML -> inline runs ----------
function inlineRuns(node, style, out, ctx) {
  if (node.nodeType === 3) {
    const text = node.nodeValue.replace(/\s+/g, ' ');
    if (text) out.push({ ...style, text });
    return;
  }
  if (node.nodeType !== 1) return;
  const tag = node.tagName.toLowerCase();
  const s = { ...style };
  if (tag === 'br') return out.push({ br: true });
  if (tag === 'img') return out.push({ img: node });
  if (tag === 'strong' || tag === 'b') s.b = true;
  if (tag === 'em' || tag === 'i') s.i = true;
  if (tag === 'u') s.u = true;
  if (tag === 's' || tag === 'strike' || tag === 'del') s.s = true;
  if (tag === 'sup' || tag === 'sub') s.scale = 0.7;
  if (tag === 'a') {
    const href = node.getAttribute('href') || '';
    if (/^(https?:|mailto:)/i.test(href)) s.href = href;
  }
  for (const c of node.childNodes) inlineRuns(c, s, out, ctx);
}

const BLOCK_TAGS = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'table', 'div', 'blockquote', 'li']);

function trimRuns(runs) {
  const r = runs.slice();
  while (r.length && r[0].text !== undefined && !r[0].text.trim() && !r[0].img) r.shift();
  while (r.length && r[r.length - 1].text !== undefined && !r[r.length - 1].text.trim() && !r[r.length - 1].img) r.pop();
  if (r[0] && r[0].text) r[0] = { ...r[0], text: r[0].text.replace(/^ +/, '') };
  const l = r.length - 1;
  if (r[l] && r[l].text) r[l] = { ...r[l], text: r[l].text.replace(/ +$/, '') };
  return r;
}

/** Paragraph (runs) -> items. Images split the paragraph. */
function paraItems(ctx, runs, width, o = {}) {
  const size = o.size || BODY;
  const x = o.indent || 0;
  const items = [];
  runs = trimRuns(runs);
  if (!runs.length) return items;
  if (o.before) items.push({ type: 'gap', h: o.before });
  let seg = [];
  let first = true;
  const flush = () => {
    if (!seg.length) return;
    const lines = layoutRuns(ctx.fonts, seg, width - x, size);
    lines.forEach((line, idx) => {
      const it = { type: 'line', line, x, h: line.h, size, keepNext: o.keepNext };
      if (first && idx === 0 && o.bullet) it.bullet = { text: o.bullet, b: o.bulletBold };
      items.push(it);
    });
    first = false;
    seg = [];
  };
  for (const r of runs) {
    if (r.img) {
      flush();
      const emb = ctx.images.get(r.img);
      if (emb) {
        const maxW = width - x;
        const maxH = ctx.maxImgH;
        const k = Math.min(1, maxW / emb.w, maxH / emb.h);
        items.push({ type: 'img', img: emb.img, x, w: emb.w * k, h: emb.h * k + 4 });
      } else seg.push({ text: '[image not supported]', i: true });
    } else seg.push(r);
  }
  flush();
  items.push({ type: 'gap', h: o.after ?? 4 });
  return items;
}

function flatText(el) {
  return (el.textContent || '').replace(/\s+/g, ' ').trim();
}

/** Walk the children of a block container, producing layout items. */
function blockItems(ctx, el, width, o = {}) {
  const items = [];
  let buf = [];
  const flushBuf = (extra = {}) => {
    if (buf.length) items.push(...paraItems(ctx, buf, width, { ...o, ...extra }));
    buf = [];
  };
  for (const node of el.childNodes) {
    const tag = node.nodeType === 1 ? node.tagName.toLowerCase() : '';
    if (!BLOCK_TAGS.has(tag)) {
      inlineRuns(node, {}, buf, ctx);
      continue;
    }
    flushBuf();
    if (/^h[1-6]$/.test(tag)) {
      const runs = [];
      inlineRuns(node, { b: true }, runs, ctx);
      items.push(...paraItems(ctx, runs, width, { size: HEAD[tag], before: tag === 'h1' ? 8 : 6, after: 4, keepNext: true, indent: o.indent }));
    } else if (tag === 'ul' || tag === 'ol') {
      items.push(...listItems(ctx, node, width, (o.level || 0) + 1, o));
    } else if (tag === 'table') {
      items.push(...tableItems(ctx, node, width, o));
    } else if (tag === 'li') {
      items.push(...blockItems(ctx, node, width, o));
    } else {
      // p, div, blockquote
      const hasBlocks = [...node.children].some((c) => BLOCK_TAGS.has(c.tagName.toLowerCase()));
      if (hasBlocks) items.push(...blockItems(ctx, node, width, o));
      else {
        const runs = [];
        inlineRuns(node, {}, runs, ctx);
        items.push(...paraItems(ctx, runs, width, o));
      }
    }
  }
  flushBuf();
  return items;
}

function listItems(ctx, listEl, width, level, o) {
  const items = [];
  const ordered = listEl.tagName.toLowerCase() === 'ol';
  const marks = ['•', '◦', '▪'];
  let n = 0;
  for (const li of listEl.children) {
    if (li.tagName.toLowerCase() !== 'li') continue;
    n++;
    const indent = (o.indent || 0) + LIST_INDENT * level;
    const lab = li.getAttribute('data-label');
    const bullet = lab !== null && lab !== 'bullet' ? lab : ordered && lab === null ? `${n}.` : marks[(level - 1) % 3];
    // inline content of the li (before nested lists) becomes the bulleted paragraph
    let buf = [];
    let used = false;
    const flush = () => {
      if (!buf.length) return;
      items.push(...paraItems(ctx, buf, width, { indent, bullet: used ? null : bullet, after: 2 }));
      if (buf.some((r) => r.text && r.text.trim()) || buf.some((r) => r.img)) used = true;
      buf = [];
    };
    for (const node of li.childNodes) {
      const tag = node.nodeType === 1 ? node.tagName.toLowerCase() : '';
      if (tag === 'ul' || tag === 'ol') {
        flush();
        items.push(...listItems(ctx, node, width, level + 1, o));
      } else if (tag === 'p' || tag === 'div') {
        flush();
        const runs = [];
        inlineRuns(node, {}, runs, ctx);
        items.push(...paraItems(ctx, runs, width, { indent, bullet: used ? null : bullet, after: 2 }));
        used = true;
      } else if (tag === 'table') {
        flush();
        items.push(...tableItems(ctx, node, width - indent, { ...o, indent }));
      } else inlineRuns(node, {}, buf, ctx);
    }
    flush();
  }
  items.push({ type: 'gap', h: 3 });
  return items;
}

function tableItems(ctx, tableEl, width, o) {
  const rowsEl = [...tableEl.querySelectorAll('tr')].filter((r) => r.closest('table') === tableEl);
  if (!rowsEl.length) return [];
  if ((o.depth || 0) > 0) {
    // Nested table: flatten each row into one line of text.
    return rowsEl.flatMap((r) =>
      paraItems(ctx, [{ text: [...r.children].map(flatText).join('  |  ') }], width, { ...o, after: 2 }),
    );
  }

  // Build grid with colspan/rowspan occupancy.
  const grid = [];
  const occupied = [];
  let nCols = 0;
  rowsEl.forEach((tr, ri) => {
    const cells = [];
    let c = 0;
    occupied[ri] = occupied[ri] || [];
    for (const td of tr.children) {
      if (!/^t[dh]$/i.test(td.tagName)) continue;
      while (occupied[ri][c]) c++;
      const cs = Math.max(1, parseInt(td.getAttribute('colspan') || '1', 10) || 1);
      const rs = Math.max(1, parseInt(td.getAttribute('rowspan') || '1', 10) || 1);
      cells.push({ el: td, col: c, cs, header: td.tagName.toLowerCase() === 'th' });
      for (let k = 1; k < rs; k++) {
        occupied[ri + k] = occupied[ri + k] || [];
        for (let m = 0; m < cs; m++) occupied[ri + k][c + m] = true;
      }
      c += cs;
    }
    nCols = Math.max(nCols, c);
    grid.push(cells);
  });
  if (!nCols) return [];

  // Column widths from content: fit natural width if possible, else share by need above the minimum.
  const nat = Array(nCols).fill(24);
  const min = Array(nCols).fill(24);
  for (const row of grid) {
    for (const cell of row) {
      const runs = [];
      for (const p of cell.el.querySelectorAll('p')) if (p.closest('td,th') === cell.el) runs.push({ br: true });
      const all = [];
      inlineRuns(cell.el, {}, all, ctx);
      const hasImg = all.some((r) => r.img);
      const m = measureRuns(ctx.fonts, all.filter((r) => !r.img), BODY);
      const imgW = hasImg ? Math.min(120, ...all.filter((r) => r.img).map((r) => ctx.images.get(r.img)?.w || 40)) : 0;
      if (cell.cs === 1) {
        nat[cell.col] = Math.max(nat[cell.col], m.natural + 2 * PAD + 2, imgW + 2 * PAD);
        min[cell.col] = Math.max(min[cell.col], Math.min(m.longest + 2 * PAD + 2, 90), Math.min(imgW, 60) + 2 * PAD);
      }
    }
  }
  const total = (a) => a.reduce((x, y) => x + y, 0);
  let colW;
  if (total(nat) <= width) {
    const extra = (width - total(nat)) / nCols;
    colW = nat.map((w) => w + extra);
  } else if (total(min) >= width) {
    const k = width / total(min);
    colW = min.map((w) => w * k);
  } else {
    const spare = width - total(min);
    const need = nat.map((w, i) => w - min[i]);
    const tn = total(need) || 1;
    colW = min.map((w, i) => w + (spare * need[i]) / tn);
  }
  const xs = colW.reduce((acc, w) => (acc.push(acc[acc.length - 1] + w), acc), [0]);

  const rows = grid.map((cells) => ({
    cells: cells.map((cell) => {
      const w = xs[Math.min(nCols, cell.col + cell.cs)] - xs[cell.col];
      const items = blockItems(ctx, cell.el, w - 2 * PAD, { depth: 1, after: 2 });
      while (items.length && items[items.length - 1].type === 'gap') items.pop();
      while (items.length && items[0].type === 'gap') items.shift();
      if (cell.header) items.forEach((it) => it.line && it.line.items.forEach((x) => { x.fk = x.fk === 'i' ? 'bi' : x.fk === 'r' ? 'b' : x.fk; }));
      return { x: xs[cell.col], w, items, fill: cell.header ? '#EDEDED' : null };
    }),
  }));
  return [{ type: 'table', rows, h: 0 }, { type: 'gap', h: 2 }];
}

async function embedImages(doc, root, ctx) {
  for (const img of root.querySelectorAll('img')) {
    const src = img.getAttribute('src') || '';
    const m = src.match(/^data:image\/(png|jpe?g);base64,/i);
    if (!m) {
      ctx.warnings.push('An image in an unsupported format (not PNG/JPEG) was skipped.');
      continue;
    }
    try {
      const bytes = new Uint8Array(await (await fetch(src)).arrayBuffer());
      const emb = /png/i.test(m[1]) ? await doc.embedPng(bytes) : await doc.embedJpg(bytes);
      ctx.images.set(img, { img: emb, w: emb.width * 0.75, h: emb.height * 0.75 });
    } catch {
      ctx.warnings.push('An image could not be read and was skipped.');
    }
  }
}

/** Renders one .docx into `doc`. Returns {pages, landscape, size, warnings}. */
export async function renderDocx({ doc, fonts }, arrayBuffer) {
  const pageInfo = await detectDocxPage(arrayBuffer);
  const warnings = [];
  const result = await mammoth.convertToHtml(
    { arrayBuffer },
    {
      styleMap: ['u => u', 'strike => s'],
      convertImage: mammoth.images.imgElement(async (image) => ({
        src: `data:${image.contentType};base64,${await image.read('base64')}`,
      })),
    },
  );
  for (const m of result.messages) if (m.type === 'warning' && !/Unrecognised/.test(m.message)) warnings.push(m.message);
  const html = new DOMParser().parseFromString(`<!doctype html><body>${result.value}</body>`, 'text/html').body;

  try {
    const labels = await numberingLabels(await JSZip.loadAsync(arrayBuffer));
    const lis = [...html.querySelectorAll('li')];
    if (labels && labels.length === lis.length) lis.forEach((li, k) => li.setAttribute('data-label', labels[k].bullet ? 'bullet' : labels[k].text));
  } catch {
    /* fall back to the converter's own numbering */
  }

  const ctx = { doc, fonts, images: new Map(), warnings };
  const flow = new Flow(ctx, pageInfo.size);
  ctx.maxImgH = flow.pageH * 0.9;
  await embedImages(doc, html, ctx);
  const items = blockItems(ctx, html, flow.contentW);
  flow.place(items);
  if (flow.pages === 1 && flow.atTop) warnings.push('The document appears to be empty.');
  const uniq = [...new Set(ctx.warnings)];
  return { pages: flow.pages, landscape: pageInfo.landscape, size: pageInfo.size, warnings: uniq };
}
