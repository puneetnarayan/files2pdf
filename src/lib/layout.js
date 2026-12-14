// Paragraph layout shared by Word, Excel and the index.
//   layoutParagraph(fb, runs, opts) -> lines
//   drawLine(doc, page, fb, line, x0, yTop)
// Runs: {text, fam, b, i, size, u, s, color, highlight, shade, href, raise}
//       {tab:true, size, fam} | {br:true, page?:true} | {img:{emb,w,h}}
import { hex, addUriLink } from './pdfKit.js';

const HIGHLIGHT = {
  yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', blue: '#0000FF', red: '#FF0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF',
};
export const highlightColor = (name) => HIGHLIGHT[name] || null;

const LEADER = { dot: '.', hyphen: '-', underscore: '_', middleDot: '·' };

/** Split a text run into tokens (words / spaces), choosing a fallback font for glyphs the family lacks. */
function tokenize(fb, run, out) {
  const size = run.size || 11;
  const main = fb.get(run.fam || 'carlito', run.b, run.i);
  const fallback = fb.get('dejavu', run.b, run.i);
  const base = { size, u: run.u, s: run.s, color: run.color, highlight: run.highlight, shade: run.shade, href: run.href, raise: run.raise || 0 };
  const text = String(run.text ?? '').replace(/[​-‍﻿­]/g, '').replace(/[\r\n\v\f\t]+/g, ' ');
  // group characters by the font that can draw them
  const segs = [];
  for (const ch of text) {
    const cp = ch.codePointAt(0);
    if (cp < 32) continue;
    let font = main;
    let c = ch;
    if (!fb.has(main, cp)) {
      if (fb.has(fallback, cp)) font = fallback;
      else c = '?';
    }
    const last = segs[segs.length - 1];
    if (last && last.font === font) last.text += c;
    else segs.push({ font, text: c });
  }
  for (const seg of segs) {
    for (const p of seg.text.split(/( +)/)) {
      if (!p) continue;
      out.push({ ...base, text: p, font: seg.font, w: seg.font.widthOfTextAtSize(p, size), space: p[0] === ' ' });
    }
  }
}

function nextStop(x, o) {
  const stops = o.tabs.slice();
  if (o.first < 0) stops.push({ pos: o.left, type: 'left' }); // hanging indent acts as a tab stop
  stops.sort((a, b) => a.pos - b.pos);
  for (const t of stops) if (t.pos > x + 0.01) return t;
  const d = o.defTab || 36;
  return { pos: (Math.floor(x / d + 1e-6) + 1) * d, type: 'left' };
}

/** Assign x positions to the tokens of one line, honouring tab stops. */
function place(toks, startX, o) {
  const xs = new Array(toks.length);
  const ends = new Array(toks.length);
  let x = startX;
  let pend = null;
  const close = (idx) => {
    if (!pend) return;
    const segW = x - pend.baseX;
    const t = pend.stop.type;
    let shift = t === 'center' ? pend.stop.pos - pend.baseX - segW / 2 : pend.stop.pos - pend.baseX - segW;
    shift = Math.max(0, shift);
    for (let k = pend.i + 1; k < idx; k++) xs[k] += shift;
    ends[pend.i] = pend.baseX + shift;
    x += shift;
    pend = null;
  };
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.tab) {
      close(i);
      const stop = nextStop(x, o);
      xs[i] = x;
      if (stop.type === 'right' || stop.type === 'center' || stop.type === 'decimal') {
        pend = { i, stop, baseX: x };
        ends[i] = x;
      } else {
        x = stop.pos;
        ends[i] = x;
      }
      t.stop = stop;
    } else {
      xs[i] = x;
      x += t.w || 0;
    }
  }
  close(toks.length);
  return { xs, ends, endX: x };
}

const itemKey = (t) => [t.font?.name || '', t.size, t.u ? 1 : 0, t.s ? 1 : 0, t.color || '', t.highlight || '', t.shade || '', t.href || '', t.raise].join('|');

function finishLine(fb, toks, startX, o, flags) {
  while (toks.length && toks[toks.length - 1].space) toks.pop();
  const { xs, ends, endX } = place(toks, startX, o);
  const items = [];
  let A = 0;
  let D = 0;
  let natural = 0;
  let cur = null;
  const note = (font, size) => {
    const m = fb.metrics(font);
    A = Math.max(A, (m.asc + m.gap / 2) * size);
    D = Math.max(D, (m.desc + m.gap / 2) * size);
  };
  toks.forEach((t, i) => {
    if (t.tab) {
      cur = null;
      if (t.stop && t.stop.leader && LEADER[t.stop.leader]) {
        const ch = LEADER[t.stop.leader];
        const cw = t.font.widthOfTextAtSize(ch, t.size);
        const w = ends[i] - xs[i];
        const n = Math.floor((w - 1) / cw);
        if (n > 0) items.push({ text: ch.repeat(n), x: ends[i] - n * cw, w: n * cw, font: t.font, size: t.size, color: t.color, raise: 0 });
      }
      if (t.font) note(t.font, t.size);
      return;
    }
    if (t.img) {
      cur = null;
      items.push({ img: t.img, x: xs[i], w: t.w, h: t.h });
      A = Math.max(A, t.h + (t.raise || 0));
      return;
    }
    note(t.font, t.size);
    const m = fb.metrics(t.font);
    const key = itemKey(t);
    if (cur && cur.key === key && Math.abs(cur.x + cur.w - xs[i]) < 0.01) {
      cur.text += t.text;
      cur.w += t.w;
    } else {
      cur = { key, text: t.text, x: xs[i], w: t.w, font: t.font, size: t.size, u: t.u, s: t.s, color: t.color, highlight: t.highlight, shade: t.shade, href: t.href, raise: t.raise, iA: (m.asc + m.gap / 2) * t.size, iD: (m.desc + m.gap / 2) * t.size };
      items.push(cur);
    }
  });
  if (!toks.length || (!A && !D)) {
    const m = fb.metrics(o.emptyFont);
    A = (m.asc + m.gap / 2) * o.emptySize;
    D = (m.desc + m.gap / 2) * o.emptySize;
  }
  natural = A + D;
  let h = natural;
  const ls = o.line;
  if (ls && ls.val) {
    if (ls.rule === 'exact') h = ls.val / 20;
    else if (ls.rule === 'atLeast') h = Math.max(natural, ls.val / 20);
    else h = natural * (ls.val / 240);
  }
  const base = A + (h - natural);
  const availRight = o.width - o.right;
  let shift = 0;
  let justify = 0;
  if (!o.noWrap) {
    if (o.align === 'center') shift = (availRight - endX) / 2;
    else if (o.align === 'right') shift = availRight - endX;
    else if (o.align === 'both' && flags.canJustify) {
      const spaces = items.reduce((a, it) => a + (it.text ? (it.text.match(/ /g) || []).length : 0), 0);
      if (spaces && endX < availRight) justify = (availRight - endX) / spaces;
    }
  }
  return { items, w: endX, h, base, shift: Math.max(0, shift) || 0, justify, pageBreak: !!flags.pageBreak, empty: !toks.length };
}

/**
 * o: { width, left, right, first, align, tabs, defTab, line:{val,rule}, emptyFont, emptySize, noWrap }
 * All x values are measured from the left edge of the text area.
 */
export function layoutParagraph(fb, runs, o) {
  o = { left: 0, right: 0, first: 0, align: 'left', tabs: [], defTab: 36, emptySize: 11, ...o };
  const all = [];
  for (const r of runs) {
    if (r.br) all.push({ br: true, page: r.page });
    else if (r.tab) all.push({ tab: true, font: fb.get(r.fam || 'carlito', r.b, r.i), size: r.size || 11, color: r.color });
    else if (r.img) all.push({ img: r.img, w: r.img.w, h: r.img.h, raise: r.raise || 0 });
    else tokenize(fb, r, all);
  }
  if (!o.emptyFont) o.emptyFont = fb.get('carlito', false, false);

  const lines = [];
  let line = [];
  let first = true;
  const startX = () => o.left + (first ? o.first : 0);
  const right = () => o.width - o.right;
  const push = (flags) => {
    lines.push(finishLine(fb, line, startX(), o, flags));
    line = [];
    first = false;
  };
  for (let i = 0; i < all.length; i++) {
    const t = all[i];
    if (t.br) {
      push({ canJustify: false, pageBreak: !!t.page });
      continue;
    }
    if (t.space && !line.length && !first && !o.keepLeadingSpaces) continue; // no leading spaces after a wrap
    if (!o.noWrap && !t.space && line.length && place(line.concat(t), startX(), o).endX > right() + 0.01) {
      // Text that continues straight across a style change ("car" bold + "/vehicle") is one word: move it whole.
      let moved = [];
      if (!t.tab && !t.img) {
        let k = line.length;
        while (k > 0 && !line[k - 1].space && !line[k - 1].tab) k--;
        if (k > 0 && k < line.length) moved = line.splice(k);
      }
      push({ canJustify: true });
      line = moved;
    }
    if (!o.noWrap && !t.space && !t.tab && !t.img && !line.length && t.w > right() - startX() && t.text && t.text.length > 1) {
      // a single word wider than the line: break it by characters
      let chunk = '';
      for (const ch of t.text) {
        const cand = chunk + ch;
        if (chunk && t.font.widthOfTextAtSize(cand, t.size) > right() - startX()) {
          line.push({ ...t, text: chunk, w: t.font.widthOfTextAtSize(chunk, t.size) });
          push({ canJustify: false });
          chunk = ch;
        } else chunk = cand;
      }
      if (chunk) line.push({ ...t, text: chunk, w: t.font.widthOfTextAtSize(chunk, t.size) });
      continue;
    }
    line.push(t);
  }
  push({ canJustify: false });
  return lines;
}

/** Draw one laid-out line whose top edge is at yTop and whose left text-area edge is at x0. */
export function drawLine(doc, page, fb, line, x0, yTop) {
  const baseline = yTop - line.base;
  let off = 0;
  for (const it of line.items) {
    const ix = x0 + line.shift + it.x + off;
    if (it.img) {
      page.drawImage(it.img.emb, { x: ix, y: baseline + (it.raise || 0), width: it.w, height: it.h });
      continue;
    }
    const parts = line.justify && it.text.includes(' ') ? it.text.split(' ') : [it.text];
    const spaceW = line.justify ? it.font.widthOfTextAtSize(' ', it.size) + line.justify : 0;
    const totalW = it.w + (parts.length - 1) * line.justify;
    const y = baseline + (it.raise || 0);
    const color = it.color ? hex(it.color) : undefined;
    const bg = it.highlight || it.shade;
    if (bg) page.drawRectangle({ x: ix, y: y - it.iD, width: totalW, height: it.iA + it.iD, color: hex(bg) });
    let px = ix;
    parts.forEach((p, k) => {
      if (p) page.drawText(p, { x: px, y, size: it.size, font: it.font, color });
      px += it.font.widthOfTextAtSize(p, it.size) + (k < parts.length - 1 ? spaceW : 0);
    });
    if (it.u) page.drawLine({ start: { x: ix, y: y - it.size * 0.1 }, end: { x: ix + totalW, y: y - it.size * 0.1 }, thickness: Math.max(0.4, it.size * 0.05), color });
    if (it.s) page.drawLine({ start: { x: ix, y: y + it.size * 0.3 }, end: { x: ix + totalW, y: y + it.size * 0.3 }, thickness: Math.max(0.4, it.size * 0.05), color });
    if (it.href) addUriLink(doc, page, [ix, y - it.iD, ix + totalW, y + it.iA], it.href);
    off += (parts.length - 1) * line.justify;
  }
}

/** Natural width of a string in a given font (used for index / footer text). */
export function textWidth(fb, text, { fam = 'carlito', b = false, i = false, size = 10 } = {}) {
  return fb.get(fam, b, i).widthOfTextAtSize(text, size);
}
