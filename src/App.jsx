import React, { useCallback, useEffect, useRef, useState } from 'react';
import { classify, filesFromDrop, fmtSize, naturalSort } from './lib/files.js';
import { MAX_VENDORS, safeName, folderFor, hasMaster, canPickFolder, rootFolderOf, pickDestination, buildPacks, writePacks, zipPacks } from './lib/vendors.js';

const Icon = ({ d, size = 16 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    {d.split('|').map((p, i) => <path key={i} d={p} />)}
  </svg>
);
const I = {
  convert: 'M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z|M14 3v6h6|M9 15l2 2 4-4',
  help: 'M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z|M9.1 9a3 3 0 0 1 5.8 1c0 2-3 3-3 3|M12 17h.01',
  up: 'M18 15l-6-6-6 6', down: 'M6 9l6 6 6-6', x: 'M18 6L6 18|M6 6l12 12',
  grip: 'M9 6h.01|M9 12h.01|M9 18h.01|M15 6h.01|M15 12h.01|M15 18h.01',
  sun: 'M12 17a5 5 0 1 0 0-10 5 5 0 0 0 0 10z|M12 1v2|M12 21v2|M4.2 4.2l1.4 1.4|M18.4 18.4l1.4 1.4|M1 12h2|M21 12h2|M4.2 19.8l1.4-1.4|M18.4 5.6l1.4-1.4',
  dl: 'M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4|M7 10l5 5 5-5|M12 15V3',
};

// Newest first. Tabs show what each version contains; the app itself always runs the latest.
const VERSIONS = [
  { v: 'v1.1', notes: ['Vendor folders: up to 7 vendors, "Master" in file names replaced per vendor', 'One BHQ_foldername_vendor folder per vendor with its combined indexed PDF (saved to a chosen folder in Chrome/Edge, else ZIP)', 'Native-fidelity Word and Excel layout, min 0.65 in margins', 'Back to index at top right; footer with file name left and page x of y right', 'Font shrunk slightly to avoid a trailing blank page'] },
  { v: 'v1.0', notes: ['Drag and drop .docx and .xlsx, reorder, one combined PDF', 'Clickable index, bookmarks, per-page Back to index link'] },
];

export default function App() {
  const [theme, setTheme] = useState(() => localStorage.getItem('theme') || '');
  const [nav, setNav] = useState('convert');
  const [items, setItems] = useState([]);
  const [notice, setNotice] = useState('');
  const [dragId, setDragId] = useState(null);
  const [over, setOver] = useState(null); // {id, after}
  const [fileHover, setFileHover] = useState(false);
  const [busy, setBusy] = useState(null); // {done,total,name}
  const [result, setResult] = useState(null);
  const [outName, setOutName] = useState('Combined.pdf');
  const [showPreview, setShowPreview] = useState(true);
  const [vendors, setVendors] = useState(() => {
    try { const v = JSON.parse(localStorage.getItem('vendors')); if (Array.isArray(v)) return Array.from({ length: MAX_VENDORS }, (_, i) => v[i] || ''); } catch { /* ignore */ }
    return Array(MAX_VENDORS).fill('');
  });
  const [folderName, setFolderName] = useState('');
  const [packBusy, setPackBusy] = useState(null); // {text, done, total}
  const [packRes, setPackRes] = useState(null);
  const fileInput = useRef(null);
  const dirInput = useRef(null);

  useEffect(() => { localStorage.setItem('vendors', JSON.stringify(vendors)); }, [vendors]);

  useEffect(() => {
    if (theme) document.documentElement.setAttribute('data-theme', theme);
    else document.documentElement.removeAttribute('data-theme');
    localStorage.setItem('theme', theme);
  }, [theme]);

  // Detect Word orientation on add (reads the page setup stored in each .docx).
  const detect = useCallback(async (added) => {
    const docs = added.filter((x) => x.kind === 'docx');
    if (!docs.length) return;
    const { detectDocxPage } = await import('./lib/docx.js');
    for (const d of docs) {
      const p = await detectDocxPage(await d.file.arrayBuffer());
      setItems((cur) => cur.map((x) => (x.id === d.id ? { ...x, orient: p.landscape ? 'Landscape' : 'Portrait' } : x)));
    }
  }, []);

  const addFiles = useCallback(async (files) => {
    const { items: added, rejected } = classify(files);
    const rf = rootFolderOf(files);
    if (rf) setFolderName(rf);
    setPackRes(null);
    setItems((cur) => {
      const seen = new Set(cur.map((x) => `${x.name}|${x.size}`));
      const fresh = added.filter((x) => !seen.has(`${x.name}|${x.size}`));
      return [...cur, ...fresh];
    });
    setNotice(rejected.length ? `Skipped ${rejected.length} unsupported file(s): ${rejected.slice(0, 3).join(', ')}${rejected.length > 3 ? '...' : ''}. Only .docx and .xlsx are supported.` : '');
    setResult(null);
    detect(added);
  }, [detect]);

  const isFileDrag = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
  const onZoneDrop = async (e) => {
    if (!isFileDrag(e)) return;
    e.preventDefault();
    setFileHover(false);
    addFiles(await filesFromDrop(e.dataTransfer));
  };

  // Reordering
  const move = (id, delta) => setItems((cur) => {
    const i = cur.findIndex((x) => x.id === id);
    const j = i + delta;
    if (i < 0 || j < 0 || j >= cur.length) return cur;
    const next = cur.slice();
    [next[i], next[j]] = [next[j], next[i]];
    return next;
  });
  const dropOn = (targetId, after) => {
    if (!dragId || dragId === targetId) return;
    setItems((cur) => {
      const moving = cur.find((x) => x.id === dragId);
      const rest = cur.filter((x) => x.id !== dragId);
      let at = rest.findIndex((x) => x.id === targetId);
      if (after) at++;
      rest.splice(at, 0, moving);
      return rest;
    });
    setResult(null);
  };

  const run = async () => {
    setResult(null);
    setBusy({ done: 0, total: items.length, name: 'Starting' });
    try {
      const { convertAll } = await import('./lib/convert.js');
      const name = (outName.trim() || 'Combined').replace(/\.pdf$/i, '') + '.pdf';
      const r = await convertAll(items, { outputName: name, onProgress: (done, total, n) => setBusy({ done, total, name: n }) });
      const url = r.bytes ? URL.createObjectURL(new Blob([r.bytes], { type: 'application/pdf' })) : null;
      setResult({ ...r, url, name });
    } catch (e) {
      setResult({ fatal: e.message || String(e), results: [] });
    }
    setBusy(null);
  };
  const activeVendors = vendors.map((v) => safeName(v)).filter(Boolean);
  const dupes = new Set(activeVendors.map((v) => v.toLowerCase())).size !== activeVendors.length;
  const runPacks = async () => {
    setPackRes(null);
    let dir = null;
    try {
      dir = await pickDestination(); // must happen on the click, before the long conversion
    } catch (e) {
      if (e && e.name === 'AbortError') return;
      setPackRes({ fatal: 'Could not open the folder picker: ' + (e.message || e) });
      return;
    }
    setPackBusy({ text: 'Starting', done: 0, total: 1 });
    try {
      const packs = await buildPacks({
        items, folder: safeName(folderName), vendors: activeVendors,
        onProgress: (v, nv, vendor, done, total, n) => setPackBusy({ text: `${vendor} (${v + 1}/${nv}): ${n}`, done: v * total + done, total: nv * total }),
      });
      let saved = 'zip', zipUrl = null;
      if (dir) { await writePacks(dir, packs); saved = dir.name; }
      else zipUrl = URL.createObjectURL(await zipPacks(packs));
      setPackRes({ packs, saved, zipUrl });
    } catch (e) {
      setPackRes({ fatal: e.message || String(e) });
    }
    setPackBusy(null);
  };

  useEffect(() => () => result?.url && URL.revokeObjectURL(result.url), [result?.url]);

  const counts = { docx: items.filter((x) => x.kind === 'docx').length, xlsx: items.filter((x) => x.kind === 'xlsx').length };

  return (
    <div className="app">
      <aside className="sidebar">
        <div className="brand"><span className="logo">PDF</span><div><b>Files to PDF</b><small>Word + Excel, merged</small></div></div>
        <nav>
          <button className={nav === 'convert' ? 'active' : ''} onClick={() => setNav('convert')}><Icon d={I.convert} /> Convert</button>
          <button className={nav === 'help' ? 'active' : ''} onClick={() => setNav('help')}><Icon d={I.help} /> How it works</button>
        </nav>
        <div className="section">Versions</div>
        <div className="vtabs">
          {VERSIONS.map((x, i) => (
            <button key={x.v} className={nav === x.v ? 'active' : ''} onClick={() => setNav(x.v)}>{x.v} {i === 0 && <em>latest</em>}</button>
          ))}
        </div>
        <div className="spacer" />
        <button className="ghost" onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')}><Icon d={I.sun} /> {theme === 'dark' ? 'Light' : 'Dark'} mode</button>
      </aside>

      <main
        onDragOver={(e) => { if (isFileDrag(e)) { e.preventDefault(); setFileHover(true); } }}
        onDragLeave={(e) => { if (e.currentTarget === e.target) setFileHover(false); }}
        onDrop={onZoneDrop}
      >
        {nav === 'help' ? <Help /> : VERSIONS.some((x) => x.v === nav) ? <VersionNotes ver={VERSIONS.find((x) => x.v === nav)} onOpen={() => setNav('convert')} /> : (
          <div className="content">
            <header><h1>Convert</h1><span className="crumb">Drop files, set the order, get one indexed PDF</span></header>

            <div className={'drop' + (fileHover ? ' hover' : '')}>
              <div><b>Drag and drop .docx and .xlsx files or a whole folder here</b><span>Files stay in your browser. Nothing is uploaded.</span></div>
              <div className="btns">
                <button className="pastel blue" onClick={() => fileInput.current.click()}>Browse files</button>
                <button className="pastel lav" onClick={() => dirInput.current.click()}>Browse folder</button>
              </div>
              <input ref={fileInput} type="file" multiple accept=".docx,.xlsx" hidden onChange={(e) => { addFiles([...e.target.files]); e.target.value = ''; }} />
              <input ref={dirInput} type="file" webkitdirectory="" directory="" hidden onChange={(e) => { addFiles([...e.target.files]); e.target.value = ''; }} />
            </div>
            {notice && <div className="notice">{notice}</div>}

            {items.length > 0 && (
              <section className="card">
                <div className="cardhead">
                  <b>Order ({items.length})</b>
                  <span className="muted">{counts.docx} Word, {counts.xlsx} Excel. Drag rows or use the arrows. The first row becomes the first entry in the index.</span>
                  <div className="spacer" />
                  <button className="link" onClick={() => setItems((c) => c.slice().sort(naturalSort))}>Sort A-Z</button>
                  <button className="link" onClick={() => { setItems([]); setResult(null); }}>Clear all</button>
                </div>
                <ol className="list">
                  {items.map((it, i) => (
                    <li
                      key={it.id}
                      draggable
                      className={(dragId === it.id ? 'dragging ' : '') + (over?.id === it.id ? (over.after ? 'ins-after' : 'ins-before') : '')}
                      onDragStart={(e) => { setDragId(it.id); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', it.id); }}
                      onDragEnd={() => { setDragId(null); setOver(null); }}
                      onDragOver={(e) => {
                        if (!dragId) return;
                        e.preventDefault(); e.stopPropagation();
                        const r = e.currentTarget.getBoundingClientRect();
                        setOver({ id: it.id, after: e.clientY > r.top + r.height / 2 });
                      }}
                      onDrop={(e) => { if (!dragId) return; e.preventDefault(); e.stopPropagation(); dropOn(it.id, over?.after); setDragId(null); setOver(null); }}
                    >
                      <span className="grip" title="Drag to reorder"><Icon d={I.grip} size={14} /></span>
                      <span className="num">{i + 1}</span>
                      <span className={'tag ' + it.kind}>{it.kind === 'docx' ? 'Word' : 'Excel'}</span>
                      <span className="fname" title={it.name}>{it.name}</span>
                      <span className="chip">{it.orient}</span>
                      <span className="muted size">{fmtSize(it.size)}</span>
                      <button className="icon" title="Move up" disabled={i === 0} onClick={() => move(it.id, -1)}><Icon d={I.up} size={14} /></button>
                      <button className="icon" title="Move down" disabled={i === items.length - 1} onClick={() => move(it.id, 1)}><Icon d={I.down} size={14} /></button>
                      <button className="icon" title="Remove" onClick={() => { setItems((c) => c.filter((x) => x.id !== it.id)); setResult(null); }}><Icon d={I.x} size={14} /></button>
                    </li>
                  ))}
                </ol>
                <div className="actions">
                  <label>Output file <input value={outName} onChange={(e) => setOutName(e.target.value)} spellCheck="false" /></label>
                  <button className="pastel mint big" disabled={!!busy} onClick={run}>{busy ? 'Converting...' : `Convert ${items.length} file${items.length === 1 ? '' : 's'} to PDF`}</button>
                </div>
                {busy && (
                  <div className="progress"><div style={{ width: `${(busy.done / Math.max(1, busy.total)) * 100}%` }} /><span>{busy.done}/{busy.total}  {busy.name}</span></div>
                )}
              </section>
            )}

            {items.length > 0 && (
              <section className="card">
                <div className="cardhead">
                  <b>Vendor folders</b>
                  <span className="muted">In file names, "Master" is replaced by each vendor. One folder per vendor with its own combined, indexed PDF. Blank fields are skipped.</span>
                </div>
                <div className="vgrid">
                  <label className="vfield wide">Folder name <input value={folderName} onChange={(e) => setFolderName(e.target.value)} placeholder="Name of the dragged folder" spellCheck="false" /></label>
                  {vendors.map((v, i) => (
                    <label key={i} className="vfield">Vendor {i + 1} <input value={v} onChange={(e) => setVendors((c) => c.map((x, k) => (k === i ? e.target.value : x)))} spellCheck="false" /></label>
                  ))}
                </div>
                {activeVendors.length > 0 && safeName(folderName) && (
                  <div className="muted vprev">Will create: {activeVendors.slice(0, 3).map((v) => folderFor(folderName, v)).join(', ')}{activeVendors.length > 3 ? ` and ${activeVendors.length - 3} more` : ''}</div>
                )}
                {!hasMaster(items) && <div className="notice">No file name contains "Master", so every vendor's PDF will have the same file names.</div>}
                {dupes && <div className="notice">Two vendor names are the same. They would write to the same folder.</div>}
                {!canPickFolder() && <div className="notice">This browser cannot save into a folder directly, so you will get one ZIP with the vendor folders inside. Chrome or Edge saves them straight to a folder.</div>}
                <div className="actions">
                  <button className="pastel lav big" disabled={!!packBusy || !!busy || !activeVendors.length || !safeName(folderName) || dupes} onClick={runPacks}>
                    {packBusy ? 'Creating...' : `Create ${activeVendors.length || ''} vendor folder${activeVendors.length === 1 ? '' : 's'}`}
                  </button>
                </div>
                {packBusy && <div className="progress"><div style={{ width: `${(packBusy.done / Math.max(1, packBusy.total)) * 100}%` }} /><span>{packBusy.text}</span></div>}
                {packRes && <PackResult res={packRes} />}
              </section>
            )}

            {result && <Result result={result} showPreview={showPreview} setShowPreview={setShowPreview} />}
          </div>
        )}
      </main>
    </div>
  );
}

function Result({ result, showPreview, setShowPreview }) {
  if (result.fatal) return <div className="card pad err">Conversion failed: {result.fatal}</div>;
  const bad = result.results.filter((r) => r.error);
  return (
    <section className="card">
      <div className="cardhead">
        <b>{result.bytes ? 'Done' : 'Nothing was converted'}</b>
        {result.bytes && <span className="muted">{result.results.length - bad.length} file(s), {result.totalPages - result.indexPages} content page(s) plus {result.indexPages} index page(s)</span>}
        <div className="spacer" />
        {result.url && <>
          <button className="link" onClick={() => setShowPreview(!showPreview)}>{showPreview ? 'Hide' : 'Show'} preview</button>
          <a className="pastel mint dl" href={result.url} download={result.name}><Icon d={I.dl} size={14} /> Download {result.name}</a>
        </>}
      </div>
      <table className="res">
        <thead><tr><th>#</th><th>File</th><th>Pages</th><th>Orientation</th><th>Notes</th></tr></thead>
        <tbody>
          {result.results.map((r, i) => (
            <tr key={r.id} className={r.error ? 'bad' : ''}>
              <td>{i + 1}</td><td>{r.name}</td>
              <td>{r.error ? '-' : r.pages === 1 ? r.start + 1 : `${r.start + 1} - ${r.start + r.pages}`}</td>
              <td>{r.error ? '-' : r.orientation}</td>
              <td>{r.error ? <b>Failed: {r.error}</b> : r.warnings.length ? r.warnings.join(' ') : 'OK'}</td>
            </tr>
          ))}
        </tbody>
      </table>
      {result.url && showPreview && <iframe className="preview" src={result.url} title="PDF preview" />}
    </section>
  );
}

function PackResult({ res }) {
  if (res.fatal) return <div className="err pad">Failed: {res.fatal}</div>;
  return (
    <div className="pad">
      <div>{res.saved === 'zip' ? 'Vendor folders are ready in a ZIP.' : `Saved into the folder "${res.saved}".`}
        {res.zipUrl && <a className="pastel mint dl" style={{ marginLeft: 8 }} href={res.zipUrl} download="Vendor_folders.zip"><Icon d={I.dl} size={14} /> Download ZIP</a>}</div>
      <table className="res">
        <thead><tr><th>Folder</th><th>Pages</th><th>Notes</th></tr></thead>
        <tbody>{res.packs.map((p) => {
          const bad = p.results.filter((r) => r.error);
          return <tr key={p.dir} className={!p.bytes || bad.length ? 'bad' : ''}><td>{p.dir}/{p.fileName}</td><td>{p.bytes ? p.totalPages : '-'}</td><td>{!p.bytes ? 'Nothing converted' : bad.length ? `${bad.length} file(s) failed: ${bad.map((r) => r.name).join(', ')}` : 'OK'}</td></tr>;
        })}</tbody>
      </table>
    </div>
  );
}

function VersionNotes({ ver, onOpen }) {
  return (
    <div className="content narrow">
      <header><h1>{ver.v}</h1><span className="crumb">What this version added</span></header>
      <section className="card pad prose">
        <ul>{ver.notes.map((n) => <li key={n}>{n}</li>)}</ul>
        <button className="pastel blue" onClick={onOpen}>Back to Convert</button>
      </section>
    </div>
  );
}

function Help() {
  return (
    <div className="content narrow">
      <header><h1>How it works</h1></header>
      <section className="card pad prose">
        <p><b>Everything runs in your browser.</b> Files are not uploaded anywhere.</p>
        <p><b>Order.</b> The list order is the PDF order. Drag a row, or use the arrows.</p>
        <p><b>Word.</b> Each document uses the page size and orientation saved in the file. Headings, paragraphs, lists, tables, images (PNG/JPEG) and hyperlinks are reproduced. Layout is clean and readable, not a pixel copy of Word.</p>
        <p><b>Excel.</b> Each visible sheet is fitted to one page wide. Portrait or landscape is chosen per sheet, whichever gives the larger text. Fills, fonts, borders, merged cells, wrapping and images placed inside the used range are kept. Print area and repeated title rows are honoured if the sheet defines them.</p>
        <p><b>Index.</b> Page 1 lists every file with its page range. Each row is a link, and the PDF also gets bookmarks. Every page has a Back to index link, the file name and the page number in the footer.</p>
        <p><b>Vendor folders.</b> Enter up to 7 vendors. In file names "Master" is replaced by each vendor. The app creates BHQ_foldername_vendor folders, each with one combined PDF, in the folder you pick (Chrome or Edge) or in a ZIP.</p>
        <p><b>Not supported.</b> .doc and .xls (old formats), charts and text boxes, password protected files, tracked-change views.</p>
      </section>
    </div>
  );
}
