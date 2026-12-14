// Vendor packs: one folder per vendor holding the combined, indexed PDF with 'Master' in file names replaced by the vendor.
import JSZip from 'jszip';

export const MAX_VENDORS = 7;
export const safeName = (s) => (s || '').replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '');
export const replaceMaster = (name, vendor) => name.replace(/master/gi, vendor);
export const folderFor = (folder, vendor) => `BHQ_${safeName(folder)}_${safeName(vendor)}`;
export const hasMaster = (items) => items.some((x) => /master/i.test(x.name));
export const canPickFolder = () => typeof window !== 'undefined' && typeof window.showDirectoryPicker === 'function';

/** Name of the folder the files came from (dropped folder or browsed folder), or ''. */
export const rootFolderOf = (files) => {
  for (const f of files) {
    if (f.rootFolder) return f.rootFolder;
    if (f.webkitRelativePath && f.webkitRelativePath.includes('/')) return f.webkitRelativePath.split('/')[0];
  }
  return '';
};

/** Asks the user for the destination folder. Must be called straight from a click. Returns null for ZIP fallback. */
export async function pickDestination() {
  if (!canPickFolder()) return null;
  return window.showDirectoryPicker({ mode: 'readwrite' });
}

/** Converts the same ordered files once per vendor. Returns [{vendor, dir, fileName, bytes, results, totalPages, indexPages}]. */
export async function buildPacks({ items, folder, vendors, onProgress }) {
  const { convertAll } = await import('./convert.js');
  const packs = [];
  for (let v = 0; v < vendors.length; v++) {
    const vendor = vendors[v];
    const dir = folderFor(folder, vendor);
    const named = items.map((x) => ({ ...x, name: replaceMaster(x.name, vendor) }));
    const r = await convertAll(named, {
      outputName: dir + '.pdf',
      listingTitle: `Listing for BHQ ${safeName(folder)} ${safeName(vendor)} mandatory files`,
      onProgress: (done, total, n) => onProgress(v, vendors.length, vendor, done, total, n),
    });
    packs.push({ vendor, dir, fileName: dir + '.pdf', ...r });
  }
  return packs;
}

export async function writePacks(dirHandle, packs) {
  for (const p of packs) {
    if (!p.bytes) continue;
    const sub = await dirHandle.getDirectoryHandle(p.dir, { create: true });
    const fh = await sub.getFileHandle(p.fileName, { create: true });
    const w = await fh.createWritable();
    await w.write(p.bytes);
    await w.close();
  }
}

export async function zipPacks(packs) {
  const zip = new JSZip();
  for (const p of packs) if (p.bytes) zip.folder(p.dir).file(p.fileName, p.bytes);
  return zip.generateAsync({ type: 'blob', compression: 'STORE' });
}
