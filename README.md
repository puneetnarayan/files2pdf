# Files to PDF

Drop `.docx` and `.xlsx` files (or a folder) into the page, set the order, and download one PDF with a clickable index.
Everything runs in the browser; files are never uploaded.

- **Order**: drag rows or use the arrows. List order = PDF order.
- **Word**: each document keeps the page size and orientation saved in the file. Word's own list numbering is recomputed (including continued lists).
- **Excel**: each visible sheet is fitted to one page wide; portrait or landscape is chosen per sheet. Fills, fonts, borders, merged cells, wrapping, print area, repeated title rows and images inside the used range are kept.
- **Index**: page 1 (more if needed) lists every file with its page range as links. The PDF also has bookmarks, a "Back to index" link on every page, and a footer with file name and page number (8 pt).
- Margins: 1 in left gutter for hole punching, about 0.55 in elsewhere.

## Develop

```bash
npm install
npm run dev      # local
npm run build    # static output in dist/
```

Deploy on Vercel as a Vite project (no server code, no environment variables).

## Known limits

Old `.doc`/`.xls`, charts, text boxes, password-protected files, vertical cell merges in Word tables (drawn as a tall first cell), and Word images other than PNG/JPEG.
