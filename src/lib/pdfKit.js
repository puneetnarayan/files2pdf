// Shared PDF helpers: fonts, page constants, text sanitising, link annotations.
import { PDFDocument, PDFName, PDFString, rgb } from 'pdf-lib';
import fontkit from '@pdf-lib/fontkit';
import regularUrl from 'dejavu-fonts-ttf/ttf/DejaVuSansCondensed.ttf?url';
import boldUrl from 'dejavu-fonts-ttf/ttf/DejaVuSansCondensed-Bold.ttf?url';
import italicUrl from 'dejavu-fonts-ttf/ttf/DejaVuSansCondensed-Oblique.ttf?url';
import boldItalicUrl from 'dejavu-fonts-ttf/ttf/DejaVuSansCondensed-BoldOblique.ttf?url';

export const A4 = [595.28, 841.89];
// Margins in points. Larger left gutter (1 in) for hole punching; 0.55 in elsewhere.
export const MARGINS = { left: 72, top: 40, right: 40, bottom: 48 };
export const FOOTER_SIZE = 8;
export const LINE_H = 1.28;

let charset = null;

export function hex(h) {
  const n = parseInt(h.replace('#', ''), 16);
  return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
}

export async function createDoc() {
  const doc = await PDFDocument.create();
  doc.registerFontkit(fontkit);
  const load = async (url) => {
    const res = await fetch(url);
    if (!res.ok) throw new Error('Could not load font file');
    return new Uint8Array(await res.arrayBuffer());
  };
  const [r, b, i, bi] = await Promise.all([regularUrl, boldUrl, italicUrl, boldItalicUrl].map(load));
  const fonts = {
    r: await doc.embedFont(r, { subset: true }),
    b: await doc.embedFont(b, { subset: true }),
    i: await doc.embedFont(i, { subset: true }),
    bi: await doc.embedFont(bi, { subset: true }),
  };
  charset = new Set(fonts.r.getCharacterSet());
  return { doc, fonts };
}

// Collapse whitespace oddities and replace glyphs the embedded font lacks.
export function sanitize(text) {
  let out = '';
  for (const ch of String(text ?? '')
    .replace(/ | | /g, ' ')
    .replace(/[​-‍﻿­]/g, '')
    .replace(/\t/g, ' ')
    .replace(/[\r\n\v\f]+/g, ' ')) {
    const cp = ch.codePointAt(0);
    if (cp < 32) continue;
    out += !charset || charset.has(cp) ? ch : '?';
  }
  return out;
}

export function addUriLink(doc, page, rect, url) {
  const ref = doc.context.register(
    doc.context.obj({
      Type: 'Annot',
      Subtype: 'Link',
      Rect: rect,
      Border: [0, 0, 0],
      A: { Type: 'Action', S: 'URI', URI: PDFString.of(url) },
    }),
  );
  page.node.addAnnot(ref);
}

export function addPageLink(doc, page, rect, targetPage) {
  const ref = doc.context.register(
    doc.context.obj({
      Type: 'Annot',
      Subtype: 'Link',
      Rect: rect,
      Border: [0, 0, 0],
      Dest: [targetPage.ref, PDFName.of('Fit')],
    }),
  );
  page.node.addAnnot(ref);
}

export const tick = () => new Promise((r) => setTimeout(r, 0));
