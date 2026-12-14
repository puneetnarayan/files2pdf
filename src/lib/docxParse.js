// Reads a .docx package into a layout-ready model (styles, numbering, paragraphs, tables, sections).
import { famFor } from './fonts.js';
import { highlightColor } from './layout.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// ---------- xml helpers ----------
const kids = (el) => (el ? [...el.children] : []);
export const child = (el, name) => kids(el).find((c) => c.localName === name) || null;
const childs = (el, name) => kids(el).filter((c) => c.localName === name);
export const attr = (el, name) => (el ? el.getAttributeNS(W, name) ?? el.getAttribute('w:' + name) : null);
const rattr = (el, name) => (el ? el.getAttributeNS(R, name) ?? el.getAttribute('r:' + name) : null);
const twip = (v) => (v == null || v === '' ? undefined : Number(v) / 20);
const onOff = (el) => {
  if (!el) return undefined;
  const v = attr(el, 'val');
  return !(v === '0' || v === 'false' || v === 'off');
};
const defined = (o) => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined));

// ---------- property parsing ----------
const THEME_ALIAS = { text1: 'dk1', background1: 'lt1', text2: 'dk2', background2: 'lt2', dark1: 'dk1', light1: 'lt1', dark2: 'dk2', light2: 'lt2', hyperlink: 'hlink', followedHyperlink: 'folHlink' };

export function parseRPr(el, T) {
  const r = {};
  if (!el) return r;
  for (const c of el.children) {
    switch (c.localName) {
      case 'b': r.b = onOff(c); break;
      case 'i': r.i = onOff(c); break;
      case 'u': r.u = attr(c, 'val') !== 'none'; break;
      case 'strike': case 'dstrike': r.s = onOff(c); break;
      case 'caps': case 'smallCaps': r.caps = onOff(c); break;
      case 'vanish': r.vanish = onOff(c); break;
      case 'sz': r.size = Number(attr(c, 'val')) / 2; break;
      case 'rStyle': r.rStyle = attr(c, 'val'); break;
      case 'color': {
        const v = attr(c, 'val');
        const tc = attr(c, 'themeColor');
        r.color = v && v !== 'auto' ? '#' + v : tc ? T.color(tc) : v === 'auto' ? '#000000' : undefined;
        break;
      }
      case 'highlight': { const v = attr(c, 'val'); r.highlight = v === 'none' ? null : highlightColor(v); break; }
      case 'shd': { const f = attr(c, 'fill'); r.shade = f && f !== 'auto' ? '#' + f : f === 'auto' ? null : undefined; break; }
      case 'vertAlign': { const v = attr(c, 'val'); r.vert = v === 'superscript' ? 'sup' : v === 'subscript' ? 'sub' : null; break; }
      case 'rFonts': {
        const n = attr(c, 'ascii') || attr(c, 'hAnsi');
        const th = attr(c, 'asciiTheme') || attr(c, 'hAnsiTheme');
        r.font = n || (th ? (/major/i.test(th) ? T.major : T.minor) : undefined);
        break;
      }
      default: break;
    }
  }
  return defined(r);
}

function parseBorder(c) {
  if (!c) return undefined;
  const val = attr(c, 'val');
  if (!val || val === 'nil' || val === 'none') return null;
  const col = attr(c, 'color');
  return { val, w: Math.max(0.25, Number(attr(c, 'sz') || 4) / 8), color: col && col !== 'auto' ? '#' + col : '#000000' };
}
export function parseBorders(el) {
  if (!el) return undefined;
  const o = {};
  for (const n of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'start', 'end']) {
    const b = parseBorder(child(el, n));
    if (b !== undefined) o[n === 'start' ? 'left' : n === 'end' ? 'right' : n] = b;
  }
  return o;
}
const parseMar = (el) => {
  if (!el) return undefined;
  const o = {};
  for (const [k, n] of [['top', 'top'], ['bottom', 'bottom'], ['left', 'left'], ['left', 'start'], ['right', 'right'], ['right', 'end']]) {
    const c = child(el, n);
    if (c) o[k] = twip(attr(c, 'w'));
  }
  return o;
};

export function parseSect(el) {
  const pg = child(el, 'pgSz');
  const mar = child(el, 'pgMar');
  let w = twip(attr(pg, 'w')) || 612;
  let h = twip(attr(pg, 'h')) || 792;
  if (attr(pg, 'orient') === 'landscape' && w < h) [w, h] = [h, w];
  const refs = (name) => {
    const o = {};
    for (const c of childs(el, name)) o[attr(c, 'type') || 'default'] = rattr(c, 'id');
    return o;
  };
  const t = (n, d) => twip(attr(mar, n)) ?? d;
  return {
    w, h, landscape: w > h,
    top: t('top', 72), bottom: t('bottom', 72), left: t('left', 72) + t('gutter', 0), right: t('right', 72),
    header: t('header', 36), footer: t('footer', 36),
    titlePg: !!onOff(child(el, 'titlePg')),
    type: attr(child(el, 'type'), 'val') || 'nextPage',
    headers: refs('headerReference'), footers: refs('footerReference'),
    cols: Number(attr(child(el, 'cols'), 'num') || 1),
  };
}

export function parsePPr(el, T) {
  const p = {};
  if (!el) return p;
  for (const c of el.children) {
    switch (c.localName) {
      case 'pStyle': p.pStyle = attr(c, 'val'); break;
      case 'jc': { const v = attr(c, 'val'); p.jc = v === 'start' ? 'left' : v === 'end' ? 'right' : v; break; }
      case 'keepNext': p.keepNext = onOff(c); break;
      case 'keepLines': p.keepLines = onOff(c); break;
      case 'pageBreakBefore': p.pageBreakBefore = onOff(c); break;
      case 'widowControl': p.widow = onOff(c); break;
      case 'contextualSpacing': p.ctx = onOff(c); break;
      case 'ind': {
        const left = twip(attr(c, 'left') ?? attr(c, 'start'));
        const right = twip(attr(c, 'right') ?? attr(c, 'end'));
        const fl = twip(attr(c, 'firstLine'));
        const hg = twip(attr(c, 'hanging'));
        p.ind = defined({ left, right, first: hg != null ? -hg : fl });
        break;
      }
      case 'spacing': {
        const auto = (n) => ['1', 'true', 'on'].includes(attr(c, n));
        p.sp = defined({
          before: auto('beforeAutospacing') ? 14 : twip(attr(c, 'before')),
          after: auto('afterAutospacing') ? 14 : twip(attr(c, 'after')),
          line: attr(c, 'line') != null ? Number(attr(c, 'line')) : undefined,
          rule: attr(c, 'line') != null ? attr(c, 'lineRule') || 'auto' : undefined,
        });
        break;
      }
      case 'tabs':
        p.tabs = childs(c, 'tab').map((t) => ({ pos: twip(attr(t, 'pos')), type: attr(t, 'val') || 'left', leader: attr(t, 'leader') }));
        break;
      case 'numPr': p.numPr = { numId: attr(child(c, 'numId'), 'val'), ilvl: attr(child(c, 'ilvl'), 'val') ?? undefined }; break;
      case 'shd': { const f = attr(c, 'fill'); if (f && f !== 'auto') p.shade = '#' + f; break; }
      case 'pBdr': p.bdr = parseBorders(c); break;
      case 'rPr': p.mark = parseRPr(c, T); break;
      case 'sectPr': p.sectPr = parseSect(c); break;
      default: break;
    }
  }
  return p;
}

export const mergeR = (a, b) => ({ ...a, ...defined(b || {}) });
export function mergeP(a, b) {
  if (!b) return a;
  const o = { ...a, ...defined({ ...b, ind: undefined, sp: undefined, tabs: undefined, mark: undefined, numPr: undefined, bdr: undefined }) };
  if (b.ind) o.ind = { ...a.ind, ...b.ind };
  if (b.sp) o.sp = { ...a.sp, ...b.sp };
  if (b.numPr) o.numPr = b.numPr;
  if (b.bdr) o.bdr = { ...a.bdr, ...b.bdr };
  if (b.mark) o.mark = mergeR(a.mark, b.mark);
  if (b.tabs) {
    const list = (a.tabs || []).slice();
    for (const t of b.tabs) {
      const k = list.findIndex((x) => Math.abs(x.pos - t.pos) < 0.5);
      if (k >= 0) list.splice(k, 1);
      if (t.type !== 'clear') list.push(t);
    }
    o.tabs = list;
  }
  return o;
}

// ---------- package ----------
export async function loadPackage(zip) {
  const text = async (p) => (zip.file(p) ? zip.file(p).async('string') : null);
  const xml = async (p) => {
    const t = await text(p);
    return t ? new DOMParser().parseFromString(t, 'application/xml') : null;
  };
  const rels = async (part) => {
    const d = await xml(part.replace(/([^/]+)$/, '_rels/$1.rels'));
    const m = {};
    if (d) {
      for (const r of d.getElementsByTagName('Relationship')) {
        const ext = r.getAttribute('TargetMode') === 'External';
        let target = r.getAttribute('Target');
        if (!ext) {
          const parts = part.split('/').slice(0, -1);
          if (target.startsWith('/')) target = target.slice(1);
          else for (const seg of target.split('/')) seg === '..' ? parts.pop() : seg !== '.' && parts.push(seg);
          if (!r.getAttribute('Target').startsWith('/')) target = parts.join('/');
        }
        m[r.getAttribute('Id')] = { target, ext, type: r.getAttribute('Type') };
      }
    }
    return m;
  };
  const theme = await xml('word/theme/theme1.xml');
  const palette = {};
  let major = 'Calibri Light';
  let minor = 'Calibri';
  if (theme) {
    for (const n of ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) {
      const el = theme.getElementsByTagNameNS('*', n)[0];
      const c = el && el.firstElementChild;
      const v = c && (c.getAttribute('val') && c.localName === 'srgbClr' ? c.getAttribute('val') : c.getAttribute('lastClr'));
      if (v) palette[n] = '#' + v.toUpperCase();
    }
    major = theme.getElementsByTagNameNS('*', 'majorFont')[0]?.getElementsByTagNameNS('*', 'latin')[0]?.getAttribute('typeface') || major;
    minor = theme.getElementsByTagNameNS('*', 'minorFont')[0]?.getElementsByTagNameNS('*', 'latin')[0]?.getAttribute('typeface') || minor;
  }
  const T = {
    major, minor,
    color: (name) => palette[THEME_ALIAS[name] || name] || undefined,
  };
  const settings = await xml('word/settings.xml');
  const defTab = twip(attr(settings && settings.getElementsByTagNameNS('*', 'defaultTabStop')[0], 'val')) || 36;
  const compat = Number(attr([...(settings ? settings.getElementsByTagNameNS('*', 'compatSetting') : [])].find((c) => attr(c, 'name') === 'compatibilityMode'), 'val') || 12);
  return {
    zip, xml, rels, T, defTab, compat,
    document: await xml('word/document.xml'),
    stylesDoc: await xml('word/styles.xml'),
    numberingDoc: await xml('word/numbering.xml'),
    docRels: await rels('word/document.xml'),
  };
}

// ---------- styles ----------
export function buildStyles(pkg) {
  const { T, stylesDoc } = pkg;
  const S = { defaults: { p: {}, r: {} }, byId: new Map(), defaultPara: null, defaultTable: null };
  if (!stylesDoc) return S;
  const dd = child(stylesDoc.documentElement, 'docDefaults');
  S.defaults.r = parseRPr(child(child(dd, 'rPrDefault'), 'rPr'), T);
  S.defaults.p = parsePPr(child(child(dd, 'pPrDefault'), 'pPr'), T);
  for (const st of childs(stylesDoc.documentElement, 'style')) {
    const id = attr(st, 'styleId');
    const type = attr(st, 'type');
    const tp = child(st, 'tblPr');
    S.byId.set(id, {
      id, type,
      basedOn: attr(child(st, 'basedOn'), 'val'),
      p: parsePPr(child(st, 'pPr'), T),
      r: parseRPr(child(st, 'rPr'), T),
      tbl: tp ? { borders: parseBorders(child(tp, 'tblBorders')), mar: parseMar(child(tp, 'tblCellMar')) } : null,
    });
    if (attr(st, 'default') === '1') {
      if (type === 'paragraph') S.defaultPara = id;
      if (type === 'table') S.defaultTable = id;
    }
  }
  const memo = new Map();
  const chain = (id) => {
    const out = [];
    for (let s = S.byId.get(id), n = 0; s && n < 25; s = S.byId.get(s.basedOn), n++) out.unshift(s);
    return out;
  };
  S.resolve = (id) => {
    if (memo.has(id)) return memo.get(id);
    let p = {};
    let r = {};
    let tbl = {};
    for (const s of chain(id)) {
      p = mergeP(p, s.p);
      r = mergeR(r, s.r);
      if (s.tbl) tbl = { borders: { ...tbl.borders, ...s.tbl.borders }, mar: { ...tbl.mar, ...s.tbl.mar } };
    }
    const out = { p, r, tbl };
    memo.set(id, out);
    return out;
  };
  return S;
}

// ---------- numbering ----------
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
// Symbol / Wingdings private-use bullets -> characters our fonts can draw.
function bulletChar(txt, font) {
  const cp = txt.codePointAt(0) || 0x2022;
  if (cp >= 0xf000 && cp <= 0xf0ff) {
    const low = cp & 0xff;
    return low === 0xa7 || low === 0xfc ? '▪' : low === 0xd8 ? '➢' : low === 0x76 ? '❖' : low === 0xb7 ? '•' : '•';
  }
  if (txt === 'o' && /courier/i.test(font || '')) return '◦';
  if (txt === '§') return '▪';
  return txt || '•';
}

export function buildNumbering(pkg) {
  const { T, numberingDoc } = pkg;
  const abstracts = {};
  const nums = {};
  if (numberingDoc) {
    for (const a of numberingDoc.getElementsByTagNameNS(W, 'abstractNum')) {
      const lv = {};
      for (const l of childs(a, 'lvl')) {
        lv[attr(l, 'ilvl')] = {
          start: parseInt(attr(child(l, 'start'), 'val') ?? '1', 10),
          fmt: attr(child(l, 'numFmt'), 'val') || 'decimal',
          text: attr(child(l, 'lvlText'), 'val') ?? '',
          suff: attr(child(l, 'suff'), 'val') || 'tab',
          p: parsePPr(child(l, 'pPr'), T),
          r: parseRPr(child(l, 'rPr'), T),
        };
      }
      abstracts[attr(a, 'abstractNumId')] = lv;
    }
    for (const n of numberingDoc.getElementsByTagNameNS(W, 'num')) {
      const overrides = {};
      for (const o of childs(n, 'lvlOverride')) {
        const so = child(o, 'startOverride');
        if (so) overrides[attr(o, 'ilvl')] = parseInt(attr(so, 'val'), 10);
      }
      nums[attr(n, 'numId')] = { abs: attr(child(n, 'abstractNumId'), 'val'), overrides };
    }
  }
  const counters = {};
  const seen = new Set();
  /** Advance the list counter for a numbered paragraph; returns {label, suff, p, r, bullet} or null. */
  return (numId, ilvl = '0') => {
    if (!numId || numId === '0' || !nums[numId]) return null;
    const { abs, overrides } = nums[numId];
    const levels = abstracts[abs];
    const lvl = levels && levels[ilvl];
    if (!lvl) return null;
    const cnt = (counters[abs] = counters[abs] || []);
    const L = parseInt(ilvl, 10);
    if (!seen.has(numId)) {
      seen.add(numId);
      for (const [k, v] of Object.entries(overrides)) cnt[k] = v - 1;
    }
    cnt[L] = (cnt[L] === undefined ? lvl.start - 1 : cnt[L]) + 1;
    for (let k = L + 1; k < cnt.length; k++) cnt[k] = undefined;
    let label;
    let bullet = false;
    if (lvl.fmt === 'bullet') {
      label = bulletChar(lvl.text, lvl.r.font);
      bullet = true;
    } else if (lvl.fmt === 'none') label = '';
    else {
      label = lvl.text.replace(/%(\d)/g, (_, d) => {
        const k = parseInt(d, 10) - 1;
        const lk = levels[String(k)] || lvl;
        return formatNum(cnt[k] === undefined ? lk.start : cnt[k], lk.fmt);
      });
    }
    return { label, bullet, suff: lvl.suff, p: lvl.p, r: lvl.r };
  };
}

// ---------- body ----------
export class Parser {
  constructor(pkg, styles, nextNumber, part, rels, images, warnings) {
    Object.assign(this, { pkg, styles, nextNumber, part, rels, images, warnings });
    this.sections = [];
    this.tblCtx = null;
    this.fstack = [];
  }

  /** Parse the children of a container (body, cell, header...) into blocks. */
  blocks(el) {
    const out = [];
    for (const c of el.children) {
      switch (c.localName) {
        case 'p': out.push(this.paragraph(c)); break;
        case 'tbl': out.push(this.table(c)); break;
        case 'sdt': { const sc = child(c, 'sdtContent'); if (sc) out.push(...this.blocks(sc)); break; }
        case 'customXml': out.push(...this.blocks(c)); break;
        default: break;
      }
    }
    return out;
  }

  paragraph(p) {
    const T = this.pkg.T;
    const direct = parsePPr(child(p, 'pPr'), T);
    const styleId = direct.pStyle || this.styles.defaultPara;
    const st = this.styles.resolve(styleId);
    const tbl = this.tblCtx;
    let eff = mergeP(mergeP(mergeP({}, this.styles.defaults.p), tbl && tbl.p), st.p);
    const numPr = direct.numPr || st.p.numPr;
    const num = numPr ? this.nextNumber(numPr.numId, numPr.ilvl ?? '0') : null;
    if (num) eff = mergeP(eff, { ind: num.p.ind, tabs: num.p.tabs });
    eff = mergeP(eff, { ...direct, numPr: undefined });
    let baseR = mergeR(mergeR(this.styles.defaults.r, tbl && tbl.r), st.r);
    const markR = mergeR(baseR, eff.mark);
    const state = { runs: [], anchors: [], baseR, href: null };
    this.walkInline(p, state);
    let label = null;
    if (num && num.label !== '') {
      const lr = mergeR(markR, num.r);
      label = { text: num.label, r: lr, suff: num.suff };
    }
    const sec = this.sections.length;
    if (direct.sectPr) this.sections.push(direct.sectPr);
    return { type: 'p', eff, runs: state.runs, anchors: state.anchors, label, markR, styleId, sec };
  }

  runStyle(base, rp) {
    const cs = rp.rStyle ? this.styles.resolve(rp.rStyle).r : null;
    return mergeR(mergeR(base, cs), rp);
  }

  walkInline(node, state) {
    for (const c of node.children) {
      switch (c.localName) {
        case 'r': this.run(c, state); break;
        case 'hyperlink': {
          const prev = state.href;
          const rid = rattr(c, 'id');
          const rel = rid && this.rels[rid];
          if (rel && rel.ext && /^(https?:|mailto:)/i.test(rel.target)) state.href = rel.target;
          this.walkInline(c, state);
          state.href = prev;
          break;
        }
        case 'fldSimple': {
          const ins = (attr(c, 'instr') || '').trim().toUpperCase();
          const m = /^(PAGE|NUMPAGES|SECTIONPAGES)\b/.exec(ins);
          if (m) {
            const rp = parseRPr(child(child(c, 'r'), 'rPr'), this.pkg.T);
            state.runs.push({ field: m[1], ...this.runObj(this.runStyle(state.baseR, rp)) });
          } else this.walkInline(c, state);
          break;
        }
        case 'ins': case 'moveTo': case 'smartTag': case 'customXml': case 'bdo': case 'dir': this.walkInline(c, state); break;
        case 'sdt': { const sc = child(c, 'sdtContent'); if (sc) this.walkInline(sc, state); break; }
        default: break; // del, moveFrom, pPr, bookmarks, proofErr...
      }
    }
  }

  runObj(r) {
    const size = r.size || 10;
    const raise = r.vert === 'sup' ? size * 0.35 : r.vert === 'sub' ? -size * 0.14 : 0;
    return {
      fam: famFor(r.font || 'Times New Roman'), b: r.b, i: r.i, u: r.u, s: r.s, color: r.color,
      highlight: r.highlight, shade: r.shade, size: r.vert ? size * 0.65 : size, raise,
    };
  }

  run(r, state) {
    const rp = parseRPr(child(r, 'rPr'), this.pkg.T);
    const eff = this.runStyle(state.baseR, rp);
    if (eff.vanish) return;
    const base = this.runObj(eff);
    if (state.href) {
      base.href = state.href;
      base.u = base.u ?? true;
      base.color = base.color || '#0563C1';
    }
    const skipping = () => this.fstack.some((f) => f.skip);
    const push = (o) => { if (!skipping()) state.runs.push({ ...base, ...o }); };
    const text = (t) => push({ text: eff.caps ? t.toUpperCase() : t });
    const walk = (node) => {
      for (const c of node.children) {
        switch (c.localName) {
          case 't': text(c.textContent); break;
          case 'tab': push({ tab: true }); break;
          case 'br': case 'cr': {
            const type = attr(c, 'type');
            if (type === 'page') push({ br: true, page: true });
            else push({ br: true });
            break;
          }
          case 'noBreakHyphen': text('-'); break;
          case 'sym': { const cp = parseInt(attr(c, 'char') || '0', 16); text(bulletChar(String.fromCodePoint(cp || 0x2022))); break; }
          case 'fldChar': {
            const t = attr(c, 'fldCharType');
            if (t === 'begin') this.fstack.push({ instr: '', skip: false });
            else if (t === 'separate' && this.fstack.length) {
              const f = this.fstack[this.fstack.length - 1];
              const ins = f.instr.trim().toUpperCase();
              const m = /^(PAGE|NUMPAGES|SECTIONPAGES)\b/.exec(ins);
              if (m) { if (!skipping()) state.runs.push({ field: m[1], ...base }); f.skip = true; }
              const h = /^HYPERLINK\s+"([^"]+)"/i.exec(f.instr.trim());
              if (h && /^(https?:|mailto:)/i.test(h[1]) && !state.href) { f.prevHref = state.href; state.href = h[1]; f.hl = true; base.href = h[1]; base.u = true; base.color = base.color || '#0563C1'; }
            } else if (t === 'end') {
              const f = this.fstack.pop();
              if (f && f.hl) state.href = f.prevHref;
            }
            break;
          }
          case 'instrText': if (this.fstack.length) this.fstack[this.fstack.length - 1].instr += c.textContent; break;
          case 'drawing': this.drawing(c, state, base); break;
          case 'pict': this.pict(c, state, base); break;
          case 'footnoteReference': case 'endnoteReference': this.warnings.push('Footnotes/endnotes are not rendered.'); break;
          case 'AlternateContent': {
            const fb = child(c, 'Fallback') || child(c, 'Choice');
            if (fb) walk(fb);
            break;
          }
          default: break;
        }
      }
    };
    walk(r);
  }

  drawing(d, state, base) {
    if (this.fstack.some((f) => f.skip)) return;
    const holder = d.getElementsByTagNameNS('*', 'inline')[0] || d.getElementsByTagNameNS('*', 'anchor')[0];
    const blip = d.getElementsByTagNameNS('*', 'blip')[0];
    if (!holder || !blip) {
      this.warnings.push('A drawing, shape or text box was not rendered.');
      return;
    }
    const ext = holder.getElementsByTagNameNS('*', 'extent')[0];
    const img = this.images.get(rattr(blip, 'embed'));
    if (!img || !ext) {
      this.warnings.push('An image in an unsupported format was skipped.');
      return;
    }
    const w = Number(ext.getAttribute('cx')) / 12700;
    const h = Number(ext.getAttribute('cy')) / 12700;
    if (holder.localName === 'anchor' && holder.getAttribute('behindDoc') === '1') {
      const pos = (name) => {
        const p = holder.getElementsByTagNameNS('*', name)[0];
        const off = p && p.getElementsByTagNameNS('*', 'posOffset')[0];
        const al = p && p.getElementsByTagNameNS('*', 'align')[0];
        return { from: p && p.getAttribute('relativeFrom'), off: off ? Number(off.textContent) / 12700 : 0, align: al && al.textContent };
      };
      state.anchors.push({ emb: img.emb, w, h, h_: pos('positionH'), v_: pos('positionV') });
      return;
    }
    state.runs.push({ img: { emb: img.emb, w, h }, raise: 0 });
  }

  pict(p, state) {
    if (this.fstack.some((f) => f.skip)) return;
    const im = p.getElementsByTagNameNS('*', 'imagedata')[0];
    if (!im) {
      this.warnings.push('A drawing, shape or text box was not rendered.');
      return;
    }
    const img = this.images.get(rattr(im, 'id'));
    const shape = im.parentNode;
    const style = (shape && shape.getAttribute && shape.getAttribute('style')) || '';
    const num = (n) => {
      const m = new RegExp(n + ':\\s*([\\d.]+)(pt|px|in)?').exec(style);
      return m ? Number(m[1]) * (m[2] === 'in' ? 72 : m[2] === 'px' ? 0.75 : 1) : null;
    };
    if (!img) return void this.warnings.push('An image in an unsupported format was skipped.');
    const w = num('width') || img.w * 0.75;
    const h = num('height') || img.h * 0.75;
    state.runs.push({ img: { emb: img.emb, w, h }, raise: 0 });
  }

  table(tbl) {
    const T = this.pkg.T;
    const tp = child(tbl, 'tblPr');
    const styleId = attr(child(tp, 'tblStyle'), 'val') || this.styles.defaultTable;
    const ts = styleId ? this.styles.resolve(styleId) : { p: {}, r: {}, tbl: {} };
    const borders = { ...(ts.tbl && ts.tbl.borders), ...parseBorders(child(tp, 'tblBorders')) };
    const mar = { left: 5.4, right: 5.4, top: 0, bottom: 0, ...(ts.tbl && ts.tbl.mar), ...parseMar(child(tp, 'tblCellMar')) };
    const grid = childs(child(tbl, 'tblGrid'), 'gridCol').map((g) => twip(attr(g, 'w')));
    const info = {
      type: 'tbl', borders, mar, grid,
      ind: twip(attr(child(tp, 'tblInd'), 'w')) || 0,
      jc: attr(child(tp, 'jc'), 'val') || 'left',
      sec: this.sections.length,
      rows: [],
    };
    const prev = this.tblCtx;
    this.tblCtx = { p: mergeP(prev ? prev.p : {}, ts.p), r: mergeR(prev ? prev.r : {}, ts.r) };
    for (const tr of childs(tbl, 'tr')) {
      const trp = child(tr, 'trPr');
      const hEl = child(trp, 'trHeight');
      const row = {
        height: hEl ? twip(attr(hEl, 'val')) : 0,
        rule: hEl ? attr(hEl, 'hRule') || 'atLeast' : 'auto',
        header: !!onOff(child(trp, 'tblHeader')),
        cantSplit: !!onOff(child(trp, 'cantSplit')),
        gridBefore: Number(attr(child(trp, 'gridBefore'), 'val') || 0),
        cells: [],
      };
      let col = row.gridBefore;
      for (const tc of childs(tr, 'tc')) {
        const cp = child(tc, 'tcPr');
        const span = Number(attr(child(cp, 'gridSpan'), 'val') || 1);
        const vm = child(cp, 'vMerge');
        const shd = attr(child(cp, 'shd'), 'fill');
        row.cells.push({
          col, span,
          vmerge: vm ? (attr(vm, 'val') === 'restart' ? 'restart' : 'continue') : null,
          borders: parseBorders(child(cp, 'tcBorders')),
          shade: shd && shd !== 'auto' ? '#' + shd : null,
          valign: attr(child(cp, 'vAlign'), 'val') || 'top',
          mar: parseMar(child(cp, 'tcMar')),
          blocks: this.blocks(tc),
        });
        col += span;
      }
      info.rows.push(row);
    }
    this.tblCtx = prev;
    return info;
  }
}
