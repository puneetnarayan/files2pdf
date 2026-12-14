// Font manager. Word-compatible metrics: Carlito = Calibri, Caladea = Cambria, Liberation = Arial / Times New Roman / Courier New.
// DejaVu Sans Condensed is the fallback for glyphs the other fonts lack (e.g. some symbols).
import fontkit from '@pdf-lib/fontkit';

const urls = import.meta.glob('../assets/fonts/*.ttf', { query: '?url', import: 'default', eager: true });
const FILE = { carlito: 'Carlito', caladea: 'Caladea', sans: 'LiberationSans', serif: 'LiberationSerif', mono: 'LiberationMono', dejavu: 'DejaVuSansCondensed' };
const VARIANT = { r: 'Regular', b: 'Bold', i: 'Italic', bi: 'BoldItalic' };

/** Map a Word/Excel font name to one of the bundled families. */
export function famFor(name) {
  const n = (name || '').toLowerCase();
  if (/calibri|carlito/.test(n)) return 'carlito';
  if (/cambria|caladea/.test(n)) return 'caladea';
  if (/courier|consolas|monospace|lucida console|liberation mono/.test(n)) return 'mono';
  if (/times|georgia|garamond|book antiqua|palatino|century|liberation serif|^serif$/.test(n)) return 'serif';
  if (/arial|helvetica|verdana|tahoma|segoe|trebuchet|liberation sans|sans-serif|^sans$/.test(n)) return 'sans';
  return 'carlito';
}

const loadBytes = async (url) => {
  const res = await fetch(url);
  if (!res.ok) throw new Error('Could not load a font file');
  return new Uint8Array(await res.arrayBuffer());
};

export class FontBook {
  constructor(doc, loader = loadBytes) {
    this.doc = doc;
    this.loader = loader;
    this.fonts = new Map(); // fam -> {r,b,i,bi}
    this.sets = new Map(); // PDFFont -> Set(codepoints)
    this.met = new Map(); // PDFFont -> {asc, desc, gap}
  }

  async ensure(fam) {
    if (this.fonts.has(fam)) return;
    const entry = {};
    this.fonts.set(fam, entry);
    await Promise.all(
      Object.entries(VARIANT).map(async ([k, v]) => {
        const url = urls[`../assets/fonts/${FILE[fam]}-${v}.ttf`];
        const f = await this.doc.embedFont(await this.loader(url), { subset: true });
        entry[k] = f;
        this.sets.set(f, new Set(f.getCharacterSet()));
        const fk = f.embedder.font;
        this.met.set(f, { asc: fk.ascent / fk.unitsPerEm, desc: Math.abs(fk.descent) / fk.unitsPerEm, gap: (fk.lineGap || 0) / fk.unitsPerEm });
      }),
    );
  }

  get(fam, b, i) {
    const k = b && i ? 'bi' : b ? 'b' : i ? 'i' : 'r';
    return (this.fonts.get(fam) || this.fonts.get('dejavu'))[k];
  }
  has(font, cp) {
    return this.sets.get(font).has(cp);
  }
  /** Ascent / descent / line gap as fractions of the font size. */
  metrics(font) {
    return this.met.get(font);
  }
}
