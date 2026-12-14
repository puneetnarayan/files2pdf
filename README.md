# Files to PDF

Drop `.docx` and `.xlsx` files (or a folder) into the page, set the order, and download one PDF with a clickable index.
Everything runs in the browser; files are never uploaded.

- **Order**: drag rows or use the arrows. List order = PDF order.
- **Word**: the OOXML is parsed directly and laid out with the document's own page size, margins, sections, styles, numbering, tabs, alignment, highlight, table geometry, headers/footers and images, to match Word's own PDF as closely as a browser engine can.
- **Excel**: each visible sheet follows the workbook's own page setup (paper size, orientation, margins, scale or fit-to-width, print area, repeated title rows, centring, header/footer codes). If columns would still run off the page they are shrunk to fit the width (Excel would split them). Fills, fonts, borders, merges, wrapping and images are kept.
- **Index**: page 1 (more if needed) lists every file with its page range as links. The PDF also has bookmarks, a "Back to index" link on every page, and a footer with file name and page number (8 pt).
- The index page uses a 1 in left gutter. Word and Excel pages use the file's own margins.

## Develop

```bash
npm install
npm run dev      # local
npm run build    # static output in dist/
```

Deploy on Vercel as a Vite project (no server code, no environment variables).

## Fonts

Calibri, Cambria, Arial, Times New Roman and Courier New are replaced by metric-compatible Carlito, Caladea and Liberation fonts (SIL OFL 1.1, see `src/assets/fonts/licenses`), plus DejaVu Sans Condensed as glyph fallback. Layout matches Word, but glyph shapes are the substitutes. Output cannot be byte-identical to Word's own PDF export; that needs a local Office helper.

## Known limits

Text boxes, footnotes, multi-column sections, EMF/WMF/SVG images, floating-image text wrapping and table-style conditional formatting in Word; Old `.doc`/`.xls`, charts, text boxes, password-protected files, vertical cell merges in Word tables (drawn as a tall first cell), and Word images other than PNG/JPEG.
