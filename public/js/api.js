// Every read and write goes to the Apps Script web app (apps-script/Code.gs), which runs as the sheet owner.
import { SCRIPT_URL } from './config.js';
import { idToken } from './firebase.js';
import { tr } from './i18n.js';
import { dateTimeFmt } from './ui.js';

const MAX_MB = 12; // keep in step with MAX_BYTES in Code.gs (v2.12: 12 MB)
const TTL = 60e3;
const cache = new Map(); // reads only: key → { t, p }

// Server busy (too many requests at once, or a save waited too long for the lock): nothing was saved, so the same
// call is tried again, up to twice, after 1.5 s and 3 s. Errors in English or Thai (the script owner's language).
const BUSY = /lock timeout|หมดเวลาการล็อก|simultaneous|พร้อมกันมากเกินไป|invoked too many|^BUSY/i;

// Reads (cached) give up after READ_WAIT and are tried once more (v2.13): a hung server no longer leaves the page
// loading for ever; the error says to press Refresh. Saves have no time limit, since one cut off may still be written.
const READ_WAIT = 30e3;

export async function call(action, body = {}, { wait = 0 } = {}) {
  for (let tries = 0; ; tries++) {
    try {
      return await once(action, body, wait);
    } catch (e) {
      if (e.code === 'TIMEOUT' ? tries >= 1 : tries >= 2 || !BUSY.test(e.message)) throw e;
      await new Promise((r) => { setTimeout(r, 1500 * (tries + 1)); });
    }
  }
}

async function once(action, body, wait) {
  const ac = new AbortController();
  const timer = wait ? setTimeout(() => ac.abort(), wait) : 0;
  let res; let text;
  try {
    // text/plain keeps this a "simple" CORS request (Apps Script can't answer preflights).
    res = await fetch(SCRIPT_URL, {
      method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ ...body, action, idToken: await idToken() }), signal: ac.signal,
    });
    text = await res.text();
  } catch (e) {
    if (e.name !== 'AbortError') throw e;
    throw Object.assign(new Error(tr('The server did not answer in {s} seconds. Press Refresh to try again.', 'เซิร์ฟเวอร์ไม่ตอบภายใน {s} วินาที กรุณากดรีเฟรชเพื่อลองใหม่', { s: wait / 1000 })), { code: 'TIMEOUT' });
  } finally {
    clearTimeout(timer);
  }
  let out;
  try { out = JSON.parse(text); } catch { throw new Error(tr('BUSY: the server is busy — please try again', 'BUSY: เซิร์ฟเวอร์ไม่ว่าง — กรุณาลองใหม่')); } // Google's "too many" page
  if (!out.ok) throw Object.assign(new Error(message(out.error)), { code: out.error });
  newVersion(out.v);
  return out;
}

// This page's release; keep in step with CODE_VERSION in Code.gs. A page opened before a release keeps running its
// old code, so when the server answers with another version a lasting notice asks for a reload (once per page).
const VERSION = 'v2.28';
let told = false;
function newVersion(v) {
  if (told || !v || v === VERSION) return;
  told = true;
  const n = document.createElement('div');
  n.className = 'notice orange new-version';
  n.setAttribute('role', 'status');
  n.innerHTML = `<span>${tr('A new version of the site is out. Save your work, then reload.', 'มีเว็บไซต์เวอร์ชันใหม่ กรุณาบันทึกงาน แล้วโหลดหน้าใหม่')}</span><button type="button" class="btn primary">${tr('Reload', 'โหลดใหม่')}</button>`;
  n.querySelector('button').onclick = () => location.reload();
  document.body.append(n);
}

// Save conflicts (v2.8) come back as codes: someone else saved after this page loaded, so nothing was written.
// Every other error is shown as the server wrote it.
function message(err) {
  if (!err) return 'Request failed';
  if (err === 'CONFLICT_USERS') return tr('Someone else changed the user list after this page loaded, so nothing was saved. Reload the page and make your changes again.', 'มีคนอื่นแก้ไขรายชื่อผู้ใช้หลังจากเปิดหน้านี้ จึงยังไม่ได้บันทึก กรุณาโหลดหน้าใหม่แล้วแก้ไขอีกครั้ง');
  if (err.startsWith('CONFLICT:')) {
    let c = {};
    try { c = JSON.parse(err.slice(9)); } catch { /* shown without names */ }
    return tr('{who} saved this at {when}, after this page loaded, so your changes were not saved. Copy what you typed, reload the page, then save again.', '{who} บันทึกรายการนี้เมื่อ {when} หลังจากเปิดหน้านี้ จึงยังไม่ได้บันทึกการแก้ไขของคุณ กรุณาคัดลอกสิ่งที่พิมพ์ไว้ โหลดหน้าใหม่ แล้วบันทึกอีกครั้ง', { who: c.by || tr('Someone', 'มีคน'), when: c.at ? dateTimeFmt(c.at) : '—' });
  }
  return err;
}

// Same read again within a minute → the same answer, no network. Views mutate the answer after a save.
// Every answer is also kept on this device (per signed-in email) so the next visit can show it at once: peek().
export function cached(action, body = {}) {
  const k = action + JSON.stringify(body);
  const c = cache.get(k);
  if (c && Date.now() - c.t < TTL) return c.p;
  const p = call(action, body, { wait: READ_WAIT }).then((v) => { keep(k, v); return v; }).catch((e) => { cache.delete(k); throw e; });
  cache.set(k, { t: Date.now(), p });
  return p;
}
export const forget = (action) => { for (const k of cache.keys()) if (k.startsWith(action)) cache.delete(k); };
// Refresh (v2.13): every read is asked of the server again.
export const forgetAll = () => cache.clear();

/* ---------- copies kept on this device ---------- */
let who = '';
export const setWho = (email) => { who = email || ''; };
const sk = (k) => `swr:${who}:${k}`;
function keep(k, v) { try { localStorage.setItem(sk(k), JSON.stringify(v)); } catch {} }
// The last answer this device saw, or null. Views show it first, then the fresh answer from cached().
export function peek(action, body = {}) { try { return JSON.parse(localStorage.getItem(sk(action + JSON.stringify(body))) || 'null'); } catch { return null; } }
// After a view changed an answer in place (a save), keep the changed copy.
export const remember = (action, body, v) => keep(action + JSON.stringify(body), v);
export function clearKept() { try { Object.keys(localStorage).filter((k) => k.startsWith('swr:')).forEach((k) => localStorage.removeItem(k)); } catch {} }

const MIME = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pdf: 'application/pdf',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  doc: 'application/msword', // v2.15: only = 'word' (Noted documents)
};
const EXCEL = ['xlsx', 'xls'];
export const toBase64 = (blob) => new Promise((res, rej) => {
  const r = new FileReader();
  r.onload = () => res(String(r.result).split(',')[1]);
  r.onerror = rej;
  r.readAsDataURL(blob);
});

// Upload one file to Drive. only = 'docx' | 'pdf' | 'word' (.docx or .doc, v2.15) | 'excel' (.xlsx or .xls) |
// 'any' (.xlsx, .xls, .docx or PDF) | '' (.docx or PDF). ref = the project; org = the organization for purposes 'form' (budget-form feedback) and
// 'excel' (Correct Excel file, v2.9). onProgress(fraction) drives the progress bar. Resolves { id, name }.
// v2.9: the file goes straight from the browser to Google Drive (a resumable session the server opens in the
// organization's folder), with no base64 and no Apps Script in between. If that route fails (network, or the
// browser blocks it), the file goes the old way: base64 through the server.
// more (v2.19): optional fields for the server, such as unlocked (the Excel editor's unlocked cells, for its log).
export const upload = async (file, where, onProgress, more = {}) => (await send(file, where, more, onProgress)).file;
// The editor's Save (v2.17): the same upload, and the server puts the file into its card in the same call
// (card = the editor's slot, cardOrg = its organization). Resolves the server's answer: { file, pitch | orgPitch }; a
// server from before v2.17 answers { file } only, and the caller saves the card itself.
export const uploadToCard = (file, where, card, cardOrg, onProgress, more = {}) => send(file, where, { ...more, card, cardOrg }, onProgress);
async function send(file, { ref, org, purpose, only = '' }, extra, onProgress = () => {}) {
  const kind = (String(file.name).match(/\.([a-z0-9]+)$/i) || [])[1]?.toLowerCase();
  const fits = only === 'word' ? kind === 'docx' || kind === 'doc' : kind === 'doc' ? false
    : only === 'any' ? !!MIME[kind] : only === 'excel' ? EXCEL.includes(kind) : MIME[kind] && !EXCEL.includes(kind) && (!only || kind === only);
  if (!fits) {
    throw new Error(only === 'word' ? tr('Only a Word file (.docx or .doc) can go here', 'ช่องนี้รับเฉพาะไฟล์ Word (.docx หรือ .doc)')
      : only === 'docx' ? tr('Only a Word file (.docx) can go here', 'ช่องนี้รับเฉพาะไฟล์ Word (.docx)')
      : only === 'pdf' ? tr('Only a PDF file can go here', 'ช่องนี้รับเฉพาะไฟล์ PDF')
        : only === 'excel' ? tr('Only an Excel file (.xlsx or .xls) can go here', 'ช่องนี้รับเฉพาะไฟล์ Excel (.xlsx หรือ .xls)')
          : only === 'any' ? tr('Only .xlsx, .xls, .docx or PDF files', 'รับเฉพาะไฟล์ .xlsx, .xls, .docx หรือ PDF')
            : tr('Only .docx or PDF files', 'รับเฉพาะไฟล์ .docx หรือ PDF'));
  }
  if (file.size > MAX_MB * 1048576) throw new Error(tr('File is larger than {mb} MB', 'ไฟล์ใหญ่เกิน {mb} MB', { mb: MAX_MB }));
  const what = { ref, org, purpose, only: only === 'any' ? '' : only, name: file.name, mime: MIME[kind] };
  // The server's checks (role, phase, closed case, type) refuse here, before anything goes to Drive.
  const start = await call('uploadStart', { ...what, size: file.size, origin: location.origin }).catch((e) => {
    if (/^Drive upload could not start/.test(e.message)) return null; // the old way below
    throw e;
  });
  if (start) {
    try {
      const id = await put(start.url, file, MIME[kind], onProgress);
      return await call('uploadDone', { ref, org, purpose, id, name: file.name, ...extra });
    } catch { /* the old way below */ }
  }
  onProgress(0.5);
  const out = await call('upload', { ...what, ...extra, data: await toBase64(file) });
  onProgress(1);
  return out;
}

// The raw file to a Drive resumable-upload session; resolves the new file's id.
function put(url, file, mime, onProgress) {
  return new Promise((res, rej) => {
    const x = new XMLHttpRequest();
    x.open('PUT', url);
    x.setRequestHeader('Content-Type', mime);
    x.upload.onprogress = (e) => { if (e.lengthComputable) onProgress(e.loaded / e.total); };
    x.onload = () => {
      let id = '';
      try { id = JSON.parse(x.responseText).id || ''; } catch { /* rejected below */ }
      if (x.status >= 200 && x.status < 300 && id) res(id); else rej(new Error(`Drive ${x.status}`));
    };
    x.onerror = () => rej(new Error('Drive upload failed'));
    x.send(file);
  });
}

/* ---------- saves kept on this device until the server has them (v2.9) ---------- */
// A save that can't reach the server (no network, or still busy after the retries) is kept on this device and sent
// again: when the network comes back, every minute while one waits, and on the next visit (flushOutbox, app.js).
// One waiting save per item (key): a newer save of the same item replaces it. Each result is announced with an
// 'outbox' event ({ key, ok, message }).
const boxKey = () => `outbox:${who}`;
const readBox = () => { try { return JSON.parse(localStorage.getItem(boxKey()) || '{}'); } catch { return {}; } };
const writeBox = (b) => { try { if (Object.keys(b).length) localStorage.setItem(boxKey(), JSON.stringify(b)); else localStorage.removeItem(boxKey()); } catch { /* private mode */ } };
const unreachable = (e) => e instanceof TypeError || BUSY.test(e.message);
const drop = (key, t) => { const b = readBox(); if (b[key] && (t === undefined || b[key].t === t)) { delete b[key]; writeBox(b); } };
export const waiting = (key) => !!readBox()[key];

// A save: like call(), but kept on this device when the server can't be reached; it then throws code 'QUEUED'.
export async function save(action, body, key) {
  try {
    const out = await call(action, body);
    drop(key);
    return out;
  } catch (e) {
    if (!unreachable(e)) throw e;
    const b = readBox();
    b[key] = { action, body, t: Date.now() };
    writeBox(b);
    arm();
    throw Object.assign(new Error(tr('The server can’t be reached right now. Your save is kept on this device and will be sent automatically.', 'ขณะนี้ติดต่อเซิร์ฟเวอร์ไม่ได้ การบันทึกของคุณถูกเก็บไว้ในเครื่องนี้และจะส่งให้อัตโนมัติ')), { code: 'QUEUED' });
  }
}

let timer = 0;
let flushing = false;
const arm = () => { if (!timer) timer = setInterval(flushOutbox, 60e3); };
addEventListener('online', () => flushOutbox());
export async function flushOutbox() {
  const b = readBox();
  if (!Object.keys(b).length) { clearInterval(timer); timer = 0; return; }
  if (flushing || !who) return;
  flushing = true;
  try {
    for (const [key, item] of Object.entries(b)) {
      try {
        await call(item.action, item.body);
        drop(key, item.t);
        dispatchEvent(new CustomEvent('outbox', { detail: { key, ok: true } }));
      } catch (e) {
        if (unreachable(e)) { arm(); break; }
        drop(key, item.t); // refused for good (e.g. someone else saved first): announced, not retried
        dispatchEvent(new CustomEvent('outbox', { detail: { key, ok: false, message: e.message } }));
      }
    }
  } finally { flushing = false; }
}

// Drive links: view page and direct download.
const idOf = (u) => (String(u || '').match(/\/d\/([\w-]+)|[?&]id=([\w-]+)/) || []).slice(1).find(Boolean) || '';
export const fileId = (u) => (typeof u === 'string' ? idOf(u) : u?.id || '');
export const viewUrl = (u) => { const id = fileId(u); return id ? `https://drive.google.com/file/d/${encodeURIComponent(id)}/view` : ''; };
// Drive's own viewer (PDF and .docx), shown inside the site by openPreview() in project.js.
export const previewUrl = (u) => { const id = fileId(u); return id ? `https://drive.google.com/file/d/${encodeURIComponent(id)}/preview` : ''; };
// Straight to Drive's download host (v2.17): drive.google.com/uc only redirects there, one more round trip before the
// file starts; confirm=t skips the "can't scan for viruses" page.
export const downloadUrl = (u) => { const id = fileId(u); return id ? `https://drive.usercontent.google.com/download?id=${encodeURIComponent(id)}&export=download&confirm=t` : ''; };
