// File intake: drop/browse handling, kind detection, natural sort.
export const kindOf = (name) => {
  const m = /\.([a-z0-9]+)$/i.exec(name);
  const ext = m ? m[1].toLowerCase() : '';
  return ext === 'docx' ? 'docx' : ext === 'xlsx' ? 'xlsx' : null;
};

export const naturalSort = (a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });

export const fmtSize = (n) => (n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(0)} KB` : `${(n / 1048576).toFixed(1)} MB`);

const readEntries = (reader) => new Promise((res, rej) => reader.readEntries(res, rej));
const entryFile = (entry) => new Promise((res, rej) => entry.file(res, rej));

async function walk(entry, out) {
  if (entry.isFile) out.push(await entryFile(entry));
  else if (entry.isDirectory) {
    const reader = entry.createReader();
    for (;;) {
      const batch = await readEntries(reader);
      if (!batch.length) break;
      for (const e of batch) await walk(e, out);
    }
  }
}

/** Files from a drop event, including files inside dropped folders. */
export async function filesFromDrop(dt) {
  const out = [];
  const entries = [...(dt.items || [])].map((i) => (i.kind === 'file' && i.webkitGetAsEntry ? i.webkitGetAsEntry() : null));
  if (entries.some(Boolean)) {
    for (const e of entries) {
      if (!e) continue;
      const before = out.length;
      await walk(e, out);
      if (e.isDirectory) for (let k = before; k < out.length; k++) out[k].rootFolder = e.name; // remember the dragged folder's name
    }
    return out;
  }
  return [...dt.files];
}

/** Splits files into accepted items and rejected names (with reasons). */
export function classify(files) {
  const items = [];
  const rejected = [];
  for (const f of files) {
    if (f.name.startsWith('~$')) continue; // Office lock files
    const kind = kindOf(f.name);
    if (!kind) rejected.push(f.name);
    else items.push({ id: crypto.randomUUID(), name: f.name, kind, file: f, size: f.size, orient: kind === 'xlsx' ? 'Auto per sheet' : '...' });
  }
  return { items: items.sort(naturalSort), rejected };
}
