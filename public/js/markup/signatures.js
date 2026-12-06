// Signatures and stamps kept in this browser (IndexedDB tusu-stamps), shared by Sign in the PDF and Image editors and
// by the Signature Creator. A record: { id, src (a PNG or JPEG data URL), w, h, name, at, mine? }. Records marked mine
// (saved in the Signature Creator) are never dropped to make room; of the others, the newest STAMP_MAX are kept.

export const STAMP_PX = 800; // the longer side of a kept image, in pixels
const STAMP_MAX = 12;

export const uid = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;

// Paper see-through: pixels lighter than `cut` fade out (fully gone at cut, ink below cut - 55), so a signature
// photographed on white paper sits on the page like ink. ink: null keeps the photo's colour, or '#rrggbb' recolours it.
export function clearPaper(ctx, w, h, cut = 235, ink = null) {
  const d = ctx.getImageData(0, 0, w, h); const p = d.data;
  const rgb = ink ? [1, 3, 5].map((i) => parseInt(ink.slice(i, i + 2), 16)) : null;
  for (let i = 0; i < p.length; i += 4) {
    const l = (p[i] + p[i + 1] + p[i + 2]) / 3;
    if (l >= cut) p[i + 3] = 0; else if (l > cut - 55) p[i + 3] = Math.round(p[i + 3] * (cut - l) / 55);
    if (rgb && p[i + 3]) { p[i] = rgb[0]; p[i + 1] = rgb[1]; p[i + 2] = rgb[2]; }
  }
  ctx.putImageData(d, 0, 0);
}

// The part of a canvas that holds ink (alpha over 8), with `pad` pixels around it, as a new canvas; null if empty.
export function trimToInk(c, pad = 8) {
  const { width: w, height: h } = c; const a = c.getContext('2d').getImageData(0, 0, w, h).data;
  let x0 = w; let y0 = h; let x1 = -1; let y1 = -1;
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (a[(y * w + x) * 4 + 3] > 8) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < 0) return null;
  x0 = Math.max(0, x0 - pad); y0 = Math.max(0, y0 - pad); x1 = Math.min(w - 1, x1 + pad); y1 = Math.min(h - 1, y1 + pad);
  const k = Math.min(1, STAMP_PX / Math.max(x1 - x0 + 1, y1 - y0 + 1));
  const out = document.createElement('canvas'); out.width = Math.max(1, Math.round((x1 - x0 + 1) * k)); out.height = Math.max(1, Math.round((y1 - y0 + 1) * k));
  const o = out.getContext('2d'); o.imageSmoothingQuality = 'high'; o.drawImage(c, x0, y0, x1 - x0 + 1, y1 - y0 + 1, 0, 0, out.width, out.height);
  return out;
}

// An image file as a record's picture, at most STAMP_PX on its longer side; white: paper see-through.
export async function stampImage(file, white) {
  const bmp = await createImageBitmap(file);
  const k = Math.min(1, STAMP_PX / Math.max(bmp.width, bmp.height));
  const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(bmp.width * k)); c.height = Math.max(1, Math.round(bmp.height * k));
  const ctx = c.getContext('2d'); ctx.drawImage(bmp, 0, 0, c.width, c.height); bmp.close?.();
  if (white) clearPaper(ctx, c.width, c.height);
  const png = white || !/jpe?g/i.test(file.type || file.name);
  const src = c.toDataURL(png ? 'image/png' : 'image/jpeg', 0.88); const { width: w, height: h } = c; c.width = c.height = 0;
  return { src, w, h, name: file.name };
}

const stampDb = () => new Promise((res, rej) => { const q = indexedDB.open('tusu-stamps', 1); q.onupgradeneeded = () => q.result.createObjectStore('images', { keyPath: 'id' }); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); });
const stampDo = async (mode, fn) => { const db = await stampDb(); return new Promise((res, rej) => { const tx = db.transaction('images', mode); const r = fn(tx.objectStore('images')); tx.oncomplete = () => res(r?.result); tx.onerror = () => rej(tx.error); }); };
/** Every kept image, newest first; the Signature Creator's own first of all. */
export const recentStamps = async () => { try { return ((await stampDo('readonly', (s) => s.getAll())) || []).sort((a, b) => (b.mine ? 1 : 0) - (a.mine ? 1 : 0) || b.at - a.at); } catch { return []; } };
/** Keeps rec; false if this browser keeps nothing (private window, storage off). */
export async function keepStamp(rec) {
  try {
    await stampDo('readwrite', (s) => s.put(rec));
    const others = (await recentStamps()).filter((x) => !x.mine);
    if (others.length > STAMP_MAX) await stampDo('readwrite', (s) => others.slice(STAMP_MAX).forEach((x) => s.delete(x.id)));
    dispatchEvent(new Event('tusu-stamps'));
    return true;
  } catch { return false; }
}
export const dropStamp = async (id) => { await stampDo('readwrite', (s) => s.delete(id)).catch(() => {}); dispatchEvent(new Event('tusu-stamps')); };

// The picture on the clipboard as a File: from a paste event (Ctrl/⌘+V), or, with no event, read from a button
// (navigator.clipboard.read: Safari asks with its own Paste bubble, Chrome asks once for the site). null: no picture.
// Throws 'unsupported' where the browser cannot read pictures from the clipboard.
export async function clipboardImage(e = null) {
  if (e) {
    for (const it of e.clipboardData?.items || []) if (it.kind === 'file' && /^image\//.test(it.type)) { const f = it.getAsFile(); if (f) return new File([f], f.name && f.name !== 'image.png' ? f.name : 'Pasted picture.png', { type: f.type }); }
    return null;
  }
  if (!navigator.clipboard?.read) throw new Error('unsupported');
  for (const it of await navigator.clipboard.read()) {
    const ty = it.types.find((x) => /^image\//.test(x));
    if (ty) return new File([await it.getType(ty)], `Pasted picture.${ty.split('/')[1].replace('jpeg', 'jpg')}`, { type: ty });
  }
  return null;
}

// What to say when reading the clipboard failed.
export const pasteFailed = (err, t = (en) => en) => (err?.message === 'unsupported'
  ? t('This browser cannot read pictures from the clipboard here. Press Ctrl+V (⌘+V on a Mac or iPad keyboard), or save the picture and use Add image.', 'เบราว์เซอร์นี้อ่านรูปจากคลิปบอร์ดตรงนี้ไม่ได้ กด Ctrl+V (⌘+V บน Mac หรือคีย์บอร์ด iPad) หรือบันทึกรูปแล้วใช้เพิ่มรูป')
  : err?.name === 'NotAllowedError'
    ? t('The browser did not allow reading the clipboard. Press Ctrl+V (⌘+V), or allow clipboard access for this site.', 'เบราว์เซอร์ไม่อนุญาตให้อ่านคลิปบอร์ด กด Ctrl+V (⌘+V) หรืออนุญาตให้เว็บนี้อ่านคลิปบอร์ด')
    : t('The clipboard could not be read. Copy the picture again, then paste.', 'อ่านคลิปบอร์ดไม่ได้ คัดลอกรูปอีกครั้งแล้ววาง'));

// A record's picture as a PNG blob (a JPEG record is drawn again as PNG), for Download and Copy.
export async function pngOf(src) {
  const b = await (await fetch(src)).blob(); if (b.type === 'image/png') return b;
  const bmp = await createImageBitmap(b); const c = document.createElement('canvas'); c.width = bmp.width; c.height = bmp.height;
  c.getContext('2d').drawImage(bmp, 0, 0); bmp.close?.();
  return new Promise((res) => c.toBlob(res, 'image/png'));
}
/** Puts a record's picture on the clipboard as PNG, to paste into Word, LINE, Canva… */
export async function copyPicture(src) {
  if (!navigator.clipboard?.write || typeof ClipboardItem === 'undefined') throw new Error('unsupported');
  await navigator.clipboard.write([new ClipboardItem({ 'image/png': pngOf(src) })]); // a promise, so Safari keeps the tap's permission
}
