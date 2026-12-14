// Shared PDF helpers: fonts, page constants, text sanitising, link annotations.
import { PDFDocument, PDFName, PDFString, rgb } from 'pdf-lib';
import fontkit from '@pdf-lib/fontkit';
import { FontBook } from './fonts.js';

export const A4 = [595.28, 841.89];
// Margins in points for pages we design ourselves (index, Excel). Word pages use the document's own margins.
export const MIN_MARGIN = 46.8; // 0.65 in, the smallest margin on any page
export const MARGINS = { left: 72, top: 47, right: 47, bottom: 52 };
export const FOOTER_SIZE = 8;

export function hex(h) {
  const n = parseInt(h.replace('#', ''), 16);
  return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
}

export async function createDoc() {
  const doc = await PDFDocument.create();
  doc.registerFontkit(fontkit);
  const fb = new FontBook(doc);
  await Promise.all([fb.ensure('dejavu'), fb.ensure('carlito')]);
  return { doc, fb };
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
