// Text layout: wraps styled runs into lines, and draws lines onto a page.
import { LINE_H, sanitize, hex, addUriLink } from './pdfKit.js';

const styleKey = (t) => [t.fk, t.size, t.u ? 1 : 0, t.s ? 1 : 0, t.href || '', t.color || ''].join('|');

/**
 * runs: [{text, b, i, u, s, href, color, scale} | {br:true}]
 * returns lines: [{items:[{text,x,w,fk,size,u,s,href,color}], w, h}]
 */
export function layoutRuns(fonts, runs, width, size) {
  const lines = [];
  let toks = [];
  let x = 0;

  const measure = (fk, sz, t) => fonts[fk].widthOfTextAtSize(t, sz);

  const endLine = () => {
    while (toks.length && toks[toks.length - 1].space) toks.pop();
    const items = [];
    let cx = 0;
    let maxSize = 0;
    for (const t of toks) {
      maxSize = Math.max(maxSize, t.size);
      const last = items[items.length - 1];
      if (last && last.key === styleKey(t)) {
        last.text += t.text;
        last.w += t.w;
      } else {
        items.push({ key: styleKey(t), text: t.text, x: cx, w: t.w, fk: t.fk, size: t.size, u: t.u, s: t.s, href: t.href, color: t.color });
      }
      cx += t.w;
    }
    lines.push({ items, w: cx, h: (maxSize || size) * LINE_H });
    toks = [];
    x = 0;
  };

  for (const run of runs) {
    if (run.br) {
      endLine();
      continue;
    }
    const fk = (run.b ? 'b' : '') + (run.i ? 'i' : '') || 'r';
    const sz = size * (run.scale || 1);
    const base = { fk, size: sz, u: run.u || !!run.href, s: run.s, href: run.href, color: run.color || (run.href ? '#1F4E96' : null) };
    for (const p of sanitize(run.text).split(/( +)/)) {
      if (p === '') continue;
      const w = measure(fk, sz, p);
      if (p[0] === ' ') {
        if (!toks.length) continue; // no leading spaces on a line
        toks.push({ ...base, text: p, w, space: true });
        x += w;
        continue;
      }
      if (x + w > width && toks.length) endLine();
      if (w > width) {
        // Single word wider than the line: break by characters.
        let chunk = '';
        for (const ch of p) {
          const cand = chunk + ch;
          if (x + measure(fk, sz, cand) > width && chunk) {
            toks.push({ ...base, text: chunk, w: measure(fk, sz, chunk) });
            endLine();
            chunk = ch;
          } else chunk = cand;
        }
        if (chunk) {
          const cw = measure(fk, sz, chunk);
          toks.push({ ...base, text: chunk, w: cw });
          x += cw;
        }
      } else {
        toks.push({ ...base, text: p, w });
        x += w;
      }
    }
  }
  if (toks.length || !lines.length) endLine();
  return lines;
}

/** Natural (unwrapped) width and longest-word width of a run list. */
export function measureRuns(fonts, runs, size) {
  let natural = 0;
  let longest = 0;
  let cur = 0;
  for (const run of runs) {
    if (run.br) {
      natural = Math.max(natural, cur);
      cur = 0;
      continue;
    }
    const fk = (run.b ? 'b' : '') + (run.i ? 'i' : '') || 'r';
    const sz = size * (run.scale || 1);
    for (const p of sanitize(run.text).split(/( +)/)) {
      if (!p) continue;
      const w = fonts[fk].widthOfTextAtSize(p, sz);
      cur += w;
      if (p[0] !== ' ') longest = Math.max(longest, w);
    }
  }
  return { natural: Math.max(natural, cur), longest };
}

/** Draw a laid-out line. (x, baseline) is the line's left origin; align 'right' uses `width`. */
export function drawLine(doc, page, fonts, line, x, baseline, { align = 'left', width = 0 } = {}) {
  const off = align === 'right' ? Math.max(0, width - line.w) : align === 'center' ? Math.max(0, (width - line.w) / 2) : 0;
  for (const it of line.items) {
    const ix = x + off + it.x;
    if (!it.text) continue;
    const color = it.color ? hex(it.color) : undefined;
    page.drawText(it.text, { x: ix, y: baseline, size: it.size, font: fonts[it.fk], color });
    if (it.u) page.drawLine({ start: { x: ix, y: baseline - it.size * 0.12 }, end: { x: ix + it.w, y: baseline - it.size * 0.12 }, thickness: 0.5, color });
    if (it.s) page.drawLine({ start: { x: ix, y: baseline + it.size * 0.3 }, end: { x: ix + it.w, y: baseline + it.size * 0.3 }, thickness: 0.5, color });
    if (it.href) addUriLink(doc, page, [ix, baseline - it.size * 0.25, ix + it.w, baseline + it.size * 0.85], it.href);
  }
}
