// Orchestrates the whole job: convert each file in order, add the clickable index, bookmarks and footers.
import { PDFName, PDFHexString } from 'pdf-lib';
import { A4, MARGINS, MIN_MARGIN, FOOTER_SIZE, createDoc, hex, addPageLink, tick } from './pdfKit.js';

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const fmtDate = (d) => `${String(d.getDate()).padStart(2, '0')}-${MONTHS[d.getMonth()]}-${d.getFullYear()}`;

const IDX = { rowH: 20, headH: 22, titleBlock: 84, size: 9 };
const IDX_COLS = [
  { key: 'n', label: '#', w: 26 },
  { key: 'name', label: 'File', w: 400 },
  { key: 'pages', label: 'Pages', w: 50, right: true },
];

const F = (fb, bold = false) => fb.get('carlito', bold, false);
function put(page, fb, text, x, baseline, { size = 9, bold = false, color = '#000000', align = 'left', width = 0, underline = false } = {}) {
  const font = F(fb, bold);
  const w = font.widthOfTextAtSize(text, size);
  const px = align === 'right' ? x + width - w : align === 'center' ? x + (width - w) / 2 : x;
  page.drawText(text, { x: px, y: baseline, size, font, color: hex(color) });
  if (underline) page.drawLine({ start: { x: px, y: baseline - 1.5 }, end: { x: px + w, y: baseline - 1.5 }, thickness: 0.5, color: hex(color) });
}

function ellipsize(font, text, size, maxW) {
  if (font.widthOfTextAtSize(text, size) <= maxW) return text;
  let t = text;
  while (t.length > 1 && font.widthOfTextAtSize(t + '…', size) > maxW) t = t.slice(0, -1);
  return t + '…';
}

function addOutline(doc, items) {
  if (!items.length) return;
  const ctx = doc.context;
  const root = ctx.nextRef();
  const refs = items.map(() => ctx.nextRef());
  items.forEach((it, i) => {
    const d = { Title: PDFHexString.fromText(it.title), Parent: root, Dest: [it.page.ref, PDFName.of('Fit')] };
    if (i > 0) d.Prev = refs[i - 1];
    if (i < items.length - 1) d.Next = refs[i + 1];
    ctx.assign(refs[i], ctx.obj(d));
  });
  ctx.assign(root, ctx.obj({ Type: 'Outlines', First: refs[0], Last: refs[refs.length - 1], Count: items.length }));
  doc.catalog.set(PDFName.of('Outlines'), root);
  doc.catalog.set(PDFName.of('PageMode'), PDFName.of('UseOutlines'));
}

/**
 * files: [{ id, name, kind: 'docx' | 'xlsx', file: File }] in the desired order.
 * onProgress(doneCount, total, currentName)
 */
export async function convertAll(files, { onProgress = () => {}, outputName = 'Combined.pdf', listingTitle = '' } = {}) {
  const { doc, fb } = await createDoc();
  const results = []; // per file: {name, kind, start, pages, orientation, warnings, error}
  let docxMod = null;
  let xlsxMod = null;

  for (let i = 0; i < files.length; i++) {
    const f = files[i];
    onProgress(i, files.length, f.name);
    await tick();
    const start = doc.getPageCount();
    const rec = { id: f.id, name: f.name, kind: f.kind, start, pages: 0, orientation: '-', warnings: [], error: null };
    try {
      const buf = await f.file.arrayBuffer();
      if (f.kind === 'docx') {
        docxMod = docxMod || (await import('./docx.js'));
        const r = await docxMod.renderDocx({ doc, fb }, buf);
        rec.orientation = r.orientation;
        rec.warnings = r.warnings;
      } else {
        xlsxMod = xlsxMod || (await import('./xlsx.js'));
        const r = await xlsxMod.renderXlsx({ doc, fb }, buf);
        rec.orientation = r.orientation;
        rec.warnings = r.warnings;
      }
      rec.pages = doc.getPageCount() - start;
      if (!rec.pages) rec.error = 'Nothing to print (no content found).';
    } catch (e) {
      // Remove any partial pages from a failed file.
      while (doc.getPageCount() > start) doc.removePage(doc.getPageCount() - 1);
      rec.pages = 0;
      console.error(`Could not convert ${f.name}`, e);
      rec.error = 'Could not read this file. It may be corrupt, password protected, or not a real .docx/.xlsx.';
    }
    results.push(rec);
  }
  onProgress(files.length, files.length, 'Building index');
  await tick();

  const ok = results.filter((r) => !r.error);
  if (!ok.length) return { bytes: null, results };

  // ---- index pages ----
  const usable = A4[1] - MARGINS.top - MARGINS.bottom;
  const cap1 = Math.floor((usable - IDX.titleBlock - IDX.headH) / IDX.rowH);
  const capN = Math.floor((usable - IDX.headH) / IDX.rowH);
  let nIdx = 1;
  if (ok.length > cap1) nIdx += Math.ceil((ok.length - cap1) / capN);
  const idxPages = [];
  for (let k = 0; k < nIdx; k++) idxPages.push(doc.insertPage(k, A4));
  for (const r of ok) r.start += nIdx; // first page index of the file in the final PDF

  const tableW = IDX_COLS.reduce((a, c) => a + c.w, 0);
  const x0 = MARGINS.left;
  const total = doc.getPageCount();
  let cursor = 0;
  idxPages.forEach((pg, k) => {
    let y = A4[1] - MARGINS.top;
    if (k === 0) {
      let ty = y;
      if (listingTitle) {
        put(pg, fb, ellipsize(F(fb, true), listingTitle, 12, tableW), x0, ty - 12, { size: 12, bold: true, color: '#0B0B0B', align: 'center', width: tableW });
        ty -= 22;
      }
      put(pg, fb, 'Index', x0, ty - 20, { size: 20, bold: true, color: '#0B0B0B', align: 'center', width: tableW });
      put(pg, fb, `${ok.length} file${ok.length === 1 ? '' : 's'}  |  ${total - nIdx} page${total - nIdx === 1 ? '' : 's'}  |  ${fmtDate(new Date())}`, x0, ty - 38, { size: 9, color: '#52514E', align: 'center', width: tableW });
      y -= IDX.titleBlock;
    }
    // header row
    pg.drawRectangle({ x: x0, y: y - IDX.headH, width: tableW, height: IDX.headH, color: hex('#F4B084'), borderColor: hex('#8C8C8C'), borderWidth: 0.5 });
    let cx = x0;
    for (const c of IDX_COLS) {
      put(pg, fb, c.label, cx + 5, y - IDX.headH / 2 - IDX.size * 0.35, { size: IDX.size, bold: true, align: c.right ? 'right' : 'left', width: c.w - 10 });
      cx += c.w;
    }
    y -= IDX.headH;
    const cap = k === 0 ? cap1 : capN;
    for (let n = 0; n < cap && cursor < ok.length; n++, cursor++) {
      const r = ok[cursor];
      const first = r.start + 1;
      const last = r.start + r.pages;
      const cells = {
        n: String(cursor + 1),
        name: ellipsize(F(fb), r.name, IDX.size, IDX_COLS[1].w - 10),
        pages: first === last ? `${first}` : `${first} - ${last}`,
      };
      pg.drawRectangle({ x: x0, y: y - IDX.rowH, width: tableW, height: IDX.rowH, color: n % 2 ? hex('#EEF3F9') : undefined, borderColor: hex('#B7B7B7'), borderWidth: 0.5 });
      cx = x0;
      for (const c of IDX_COLS) {
        const isLink = c.key === 'name';
        put(pg, fb, cells[c.key], cx + 5, y - IDX.rowH / 2 - IDX.size * 0.35, { size: IDX.size, color: isLink ? '#1F4E96' : '#000000', underline: isLink, align: c.right ? 'right' : 'left', width: c.w - 10 });
        cx += c.w;
      }
      addPageLink(doc, pg, [x0, y - IDX.rowH, x0 + tableW, y], doc.getPage(r.start));
      y -= IDX.rowH;
    }
  });

  // ---- bookmarks ----
  addOutline(doc, [{ title: 'Index', page: idxPages[0] }, ...ok.map((r) => ({ title: r.name, page: doc.getPage(r.start) }))]);

  // ---- footers (8 pt): filename on the left, page x of y on the right; 'Back to index' link at top right ----
  const labelFor = new Array(total).fill('Index');
  for (const r of ok) for (let p = r.start; p < r.start + r.pages; p++) labelFor[p] = r.name;
  const pages = doc.getPages();
  pages.forEach((pg, p) => {
    const { width } = pg.getSize();
    const right = width - MIN_MARGIN;
    const pageTxt = `Page ${p + 1} of ${total}`;
    const pw = F(fb).widthOfTextAtSize(pageTxt, FOOTER_SIZE);
    const maxName = (width - MARGINS.left - MARGINS.right) * 0.62;
    const name = ellipsize(F(fb), labelFor[p], FOOTER_SIZE, maxName);
    const nw = F(fb).widthOfTextAtSize(name, FOOTER_SIZE);
    const base = 24;
    pg.drawText(pageTxt, { x: right - pw, y: base, size: FOOTER_SIZE, font: F(fb), color: hex('#444444') });
    pg.drawText(name, { x: MIN_MARGIN, y: base, size: FOOTER_SIZE, font: F(fb), color: hex('#444444') });
    if (p >= nIdx) {
      const t = 'Back to index';
      const tw = F(fb).widthOfTextAtSize(t, FOOTER_SIZE);
      const ty = pg.getSize().height - 26;
      pg.drawText(t, { x: right - tw, y: ty, size: FOOTER_SIZE, font: F(fb), color: hex('#1F4E96') });
      addPageLink(doc, pg, [right - tw, ty - 2, right, ty + FOOTER_SIZE + 1], idxPages[0]);
    }
  });

  doc.setTitle(outputName.replace(/\.pdf$/i, ''));
  doc.setProducer('Files to PDF');
  doc.setCreationDate(new Date());
  const bytes = await doc.save();
  return { bytes, results, indexPages: nIdx, totalPages: total };
}
