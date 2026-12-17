// Pieces shared by the three detail tabs: the project card top, the read-only calendar, file links, the pitching
// slot and the progress banner (unfinished projects + the "unfinished only" filter).
import { tr, locale } from './i18n.js';
import { esc, icon, num2, moneyOr, dateTimeFmt, toast } from './ui.js';
import { downloadUrl, viewUrl, previewUrl, fileId } from './api.js';
import { renameBtn } from './rename.js';

const pad = (n) => String(n).padStart(2, '0');
const near = (iso, n) => { const [y, m, d] = iso.split('-').map(Number); const t = new Date(y, m - 1, d + n); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`; };

// The pitching site's calendar, read-only: one month grid per month from the first to the last project day.
// A run of consecutive days is a tinted band with a solid circle at each end (classes as in its form.css):
// l / r = the day before / after is a project day too; lc / rc = the band breaks at the row or month edge.
// Until the dummy data ends (31 Oct 2026 18:00 Bangkok, DUMMY_UNTIL in Code.gs), only months with project days are
// drawn: the dummy dates have year typos (2027-04-01 .. 2038-04-30) that would draw years of empty months.
const USED_MONTHS_UNTIL = Date.parse('2026-10-31T18:00:00+07:00');
export function calendar(dates) {
  const on = new Set((dates || []).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)));
  const ds = [...on].sort();
  if (!ds.length) return `<p class="muted small">${tr('No project dates', 'ไม่มีวันที่จัดโครงการ')}</p>`;
  const wk = Array.from({ length: 7 }, (_, d) => new Date(2024, 0, 1 + d).toLocaleDateString(locale(), { weekday: 'narrow' }));
  const [y0, m0] = ds[0].split('-').map(Number);
  const [y1, m1] = ds.at(-1).split('-').map(Number);
  const months = [];
  const used = new Set(ds.map((d) => d.slice(0, 7)));
  const onlyUsed = Date.now() < USED_MONTHS_UNTIL;
  for (let y = y0, m = m0; y < y1 || (y === y1 && m <= m1); m === 12 ? (y++, m = 1) : m++) {
    if (onlyUsed && !used.has(`${y}-${pad(m)}`)) continue;
    const lead = (new Date(y, m - 1, 1).getDay() + 6) % 7; // Monday first
    const last = new Date(y, m, 0).getDate();
    const cells = Array.from({ length: lead }, () => '<span></span>');
    for (let d = 1; d <= last; d++) {
      const iso = `${y}-${pad(m)}-${pad(d)}`;
      const wd = new Date(y, m - 1, d).getDay();
      const sel = on.has(iso);
      const L = sel && on.has(near(iso, -1));
      const R = sel && on.has(near(iso, 1));
      const cls = ['day', sel && 'on', L && 'l', R && 'r', L && (wd === 1 || d === 1) && 'lc', R && (wd === 0 || d === last) && 'rc'].filter(Boolean).join(' ');
      cells.push(`<span class="${cls}">${d}</span>`);
    }
    months.push(`<div class="month"><div class="mname">${esc(new Date(y, m - 1, 1).toLocaleDateString(locale(), { month: 'long', year: 'numeric' }))}</div>
      <div class="days">${wk.map((w) => `<span class="wd">${esc(w)}</span>`).join('')}${cells.join('')}</div></div>`);
  }
  return `<div class="cal">${months.join('')}</div><p class="cal-sum"><b>${(ds.length > 1 ? tr('{n} days', '{n} วัน', { n: ds.length }) : tr('{n} day', '{n} วัน', { n: ds.length }))}</b></p>`;
}

// File button for a Drive link or a { id } file: the label opens a preview, the arrow downloads at once.
// Greyed out when there is no file.
export const dlBtn = (src, label) => {
  const u = downloadUrl(src);
  if (!u) return `<span class="btn split" aria-disabled="true">${icon('eye', 16)}${esc(label)}</span>`;
  return `<span class="split"><button type="button" class="btn" data-preview="${esc(previewUrl(src))}" data-view="${esc(viewUrl(src))}" data-dl="${esc(u)}" data-title="${esc(label)}">${icon('eye', 16)}${esc(label)}</button><a class="btn" href="${esc(u)}" download rel="noopener" title="${esc(tr('Download', 'ดาวน์โหลด'))}" aria-label="${esc(tr('Download {file}', 'ดาวน์โหลด {file}', { file: label }))}">${icon('download', 16)}</a></span>`;
};

// Preview window: Drive's viewer in an iframe, with Open in Drive, Download and Close. Esc or a click outside closes.
export function openPreview({ preview, view, dl, title }) {
  const back = document.createElement('div');
  back.className = 'modal-back';
  back.innerHTML = `<div class="viewer" role="dialog" aria-modal="true" aria-label="${esc(title)}">
    <header><b class="grow">${esc(title)}</b>
      <a class="btn plain" href="${esc(view)}" target="_blank" rel="noopener">${tr('Open in Drive', 'เปิดใน Drive')}</a>
      <a class="btn" href="${esc(dl)}" download rel="noopener">${icon('download', 16)}${tr('Download', 'ดาวน์โหลด')}</a>
      <button type="button" class="icon-btn" data-close aria-label="${esc(tr('Close', 'ปิด'))}">${icon('x', 20)}</button></header>
    <iframe src="${esc(preview)}" title="${esc(title)}" allow="autoplay"></iframe>
    <p class="muted small">${tr('Nothing showing? You may need access to this file in Google Drive — use Open in Drive.', 'ไม่แสดงไฟล์? คุณอาจต้องมีสิทธิ์เข้าถึงไฟล์นี้ใน Google Drive — กดเปิดใน Drive')}</p></div>`;
  const close = () => { back.remove(); document.removeEventListener('keydown', key); };
  const key = (e) => { if (e.key === 'Escape') close(); };
  back.addEventListener('click', (e) => { if (e.target === back || e.target.closest('[data-close]')) close(); });
  document.addEventListener('keydown', key);
  document.body.append(back);
  back.querySelector('[data-close]').focus();
}
// One listener for every preview button and file name on the page.
document.addEventListener('click', (e) => {
  const b = e.target.closest('[data-preview]');
  if (!b) return;
  e.preventDefault();
  openPreview({ preview: b.dataset.preview, view: b.dataset.view, dl: b.dataset.dl, title: b.dataset.title });
});

// Download links (v2.17): the connection to Drive's download host is opened as the pointer or focus reaches one, so
// the click doesn't wait for DNS and TLS. Again after a minute, since an idle connection is closed.
let warmAt = 0;
const warm = (e) => {
  if (!e.target.closest?.('a[download][href^="https://drive.usercontent.google.com/"]') || Date.now() - warmAt < 60e3) return;
  warmAt = Date.now();
  const l = document.createElement('link');
  l.rel = 'preconnect'; l.href = 'https://drive.usercontent.google.com';
  document.head.append(l);
  setTimeout(() => l.remove(), 60e3);
};
document.addEventListener('pointerover', warm, { passive: true });
document.addEventListener('focusin', warm);

// A saved file: name (opens the preview) and a download link.
// opt.unsaved (v2.13): the file was uploaded or sent from the Edit page but not kept with Save yet.
export const fileChip = (f, opt) => (f?.id ? `<span class="fchip">${icon('file', 16)}<a href="${esc(viewUrl(f))}" data-preview="${esc(previewUrl(f))}" data-view="${esc(viewUrl(f))}" data-dl="${esc(downloadUrl(f))}" data-title="${esc(f.name || f.id)}" title="${esc(tr('Preview', 'ดูตัวอย่าง'))}">${esc(f.name || f.id)}</a>
  ${opt?.rename ? renameBtn(f) : ''}<a class="icon-btn" href="${esc(downloadUrl(f))}" download title="${esc(tr('Download', 'ดาวน์โหลด'))}">${icon('download', 16)}</a></span>${opt?.unsaved ? notSaved() : ''}` : '');

/* ---------- unsaved work (v2.13) ---------- */
// The "Not saved" tag on a file, card or box until Save is pressed.
export const notSaved = () => `<span class="pill orange not-saved">${esc(tr('Not saved', 'ยังไม่บันทึก'))}</span>`;
// The files in a working copy that the saved data doesn't have (by id).
export const newFiles = (work, saved) => {
  const have = new Set([].concat(saved || []).filter(Boolean).map((f) => f.id));
  return [].concat(work || []).filter((f) => f?.id && !have.has(f.id));
};
// The tag in a card's (or box's) heading: on while it has unsaved changes.
export function markCard(sec, on) {
  const head = sec?.querySelector('.pcard-head, h4'); if (!head) return;
  const tag = head.querySelector(':scope > .not-saved');
  if (on && !tag) head.insertAdjacentHTML('beforeend', notSaved());
  if (!on && tag) tag.remove();
}
// Unsaved work kept on this device, per person, organization and tab. Safari on iPad doesn't ask before a tab is
// closed, so each tab keeps its unsaved parts here (on every change and when hidden) and offers them back.
export const kept = {
  read: (k) => { try { return JSON.parse(localStorage.getItem(k) || 'null'); } catch { return null; } },
  write: (k, v) => { try { if (v) localStorage.setItem(k, JSON.stringify(v)); else localStorage.removeItem(k); } catch { /* private mode */ } },
};
// "You have unsaved changes from earlier": a notice at the top of a tab. names = what is kept (codes and file names).
export function earlierNotice(el, { at, names }, onRestore, onDiscard) {
  el.querySelector(':scope > .earlier')?.remove();
  const box = document.createElement('div');
  box.className = 'notice orange earlier';
  box.innerHTML = `${icon('alert', 18)}<span class="grow">${esc(tr('You have unsaved changes from earlier (kept on this device {when}):', 'คุณมีการแก้ไขที่ยังไม่บันทึกจากก่อนหน้านี้ (เก็บไว้ในเครื่องนี้เมื่อ {when}):', { when: at ? new Date(at).toLocaleString(locale()) : '—' }))}
    <small class="earlier-list">${names.map((n) => esc(n)).join('<br>')}</small></span>
    <button class="btn" data-discard>${esc(tr('Discard', 'ทิ้ง'))}</button><button class="btn primary" data-restore>${esc(tr('Restore', 'กู้คืน'))}</button>`;
  el.prepend(box);
  box.querySelector('[data-restore]').onclick = () => { box.remove(); onRestore(); };
  box.querySelector('[data-discard]').onclick = () => { box.remove(); onDiscard(); };
}

// Edit a file in the site (v2.12): opens the editor (views/markup.js); in the same tab since v2.16.3 (Back and Save and
// quit return to the organization page). src = a Drive link or { id, name };
// kind = 'pdf' | 'docx' | 'xlsx' (other types get no button); slot = where the result goes, read by that tab's
// onMarked handler: 'pre:<ref>:pdf' | 'pre:<ref>:docx' | 'form' | 'xl' | 'noted:<ref>:pdf' | 'noted:<ref>:docx' (v2.15).
// master (v2.16.2) = the submitted file the slot started from, for the editor's Reset All.
export const KIND_OF = (name) => ((String(name || '').match(/\.(pdf|docx|xlsx)$/i) || [])[1] || '').toLowerCase();
export function editBtn(src, { org, slot, kind = KIND_OF(src?.name), plain = false, master = '' }) {
  const id = fileId(src);
  if (!id || !kind) return '';
  const q = new URLSearchParams({ org, id, kind, slot, ...(fileId(master) ? { master: fileId(master) } : {}) });
  // .docx / .xlsx open in the page's own editor (v2.13); Google Docs / Sheets is a choice on that page. Every kind
  // reads Edit (v2.16; a PDF was "Mark up").
  const label = tr('Edit', 'แก้ไข');
  return `<a class="${plain ? 'icon-btn' : 'btn'}" href="#/markup?${esc(q)}" title="${esc(label)}">${icon('pen', 16)}${plain ? '' : esc(label)}</a>`;
}

// The editor tab sends each file it saved to the site on this channel; the open organization tab that owns the slot
// puts it in its working copy (handler returns true) and answers 'ack', so the editor knows it landed.
const channel = typeof BroadcastChannel === 'function' ? new BroadcastChannel('markup') : null;
let marked = null;
export const onMarked = (fn) => { marked = fn; };
channel?.addEventListener('message', (e) => {
  const m = e.data || {};
  if (m.type === 'saved' && marked?.(m)) channel.postMessage({ type: 'ack', n: m.n });
});
// From the editor: resolves true when an organization tab took the file within 2 s.
export function sendMarked(m) {
  if (!channel) return Promise.resolve(false);
  const n = Math.random().toString(36).slice(2);
  return new Promise((res) => {
    const done = (v) => { channel.removeEventListener('message', on); clearTimeout(t); res(v); };
    const on = (e) => { if (e.data?.type === 'ack' && e.data.n === n) done(true); };
    const t = setTimeout(() => done(false), 2000);
    channel.addEventListener('message', on);
    channel.postMessage({ ...m, type: 'saved', n });
  });
}

// Number = the project's position in the submission (the -P<nn> end of its code).
export const projNo = (ref) => Number(String(ref).match(/-P(\d+)$/)?.[1]) || '';

// Feedback questions the Owner can mark Required / Not required (Control tab). d.required (from the org call)
// holds the Owner's choices; a question not in it keeps its default. Keep in step with QUESTIONS in Code.gs.
export const QUESTIONS = [
  // v2.22: Pre-pitch is tracked: its note (1. or 2. filled) and "Mark as done"
  { id: 'pre.note', tab: 'prepitch', req: true, label: () => tr('Note (1. or 2.)', 'บันทึก (ข้อ 1. หรือ 2.)') },
  { id: 'pre.approvedBudget', tab: 'prepitch', req: false, label: () => tr('Estimated Approved budget', 'งบประมาณที่คาดว่าจะได้รับอนุมัติ') },
  { id: 'pre.finished', tab: 'prepitch', req: false, label: () => tr('Project marked done', 'ทำเครื่องหมายโครงการว่าเสร็จแล้ว') },
  // v2.22: the Excel boxes (one per organization, count for each of its projects)
  { id: 'pre.formNote', tab: 'prepitch', req: false, label: () => tr('Budget form note', 'บันทึกแบบฟอร์มงบประมาณ') },
  { id: 'pre.formFinished', tab: 'prepitch', req: false, label: () => tr('Budget form marked done', 'ทำเครื่องหมายแบบฟอร์มงบประมาณว่าเสร็จแล้ว') },
  { id: 'pitch.summary', tab: 'pitching', req: false, label: () => tr('Summary (1. or 2.)', 'สรุป (ข้อ 1. หรือ 2.)') },
  { id: 'pitch.finalBudget', tab: 'pitching', req: true, label: () => tr('Final approved budget', 'งบประมาณอนุมัติขั้นสุดท้าย') },
  { id: 'pitch.noted', tab: 'pitching', req: false, label: () => tr('Noted documents', 'เอกสารบันทึก') },
  // v2.21: "Mark as finished" on the card, and on the organization's Correct Excel box (counts for each of its projects)
  { id: 'pitch.finished', tab: 'pitching', req: false, label: () => tr('Project marked finished', 'ทำเครื่องหมายโครงการว่าเสร็จสิ้น') },
  { id: 'pitch.excelFinished', tab: 'pitching', req: false, label: () => tr('Correct Excel file marked finished', 'ทำเครื่องหมายไฟล์ Excel ฉบับแก้ไขว่าเสร็จสิ้น') },
  { id: 'pitch.excelNote', tab: 'pitching', req: false, label: () => tr('Correct Excel note', 'บันทึกไฟล์ Excel ฉบับแก้ไข') },
  { id: 'resub.decision', tab: 'resubmit', req: true, label: () => tr('Decision', 'ผลการพิจารณา') },
];
export const isReq = (d, id) => (d?.required && id in d.required ? !!d.required[id] : !!QUESTIONS.find((q) => q.id === id)?.req);
// Pitching phases (admin console): a phase is on unless switched off. Off = its tab shows "Pending Phase".
export const phaseOn = (d, k) => d?.phases?.[k] !== false;
export const PENDING = () => tr('Pending Phase', 'รอเปิดช่วง');
export const star = (d, id) => (isReq(d, id) ? `<span class="req" title="${esc(tr('Required', 'จำเป็น'))}">*</span>` : '');

// Card top: name + ref, lead (e.g. the pitching slot), calendar, budget line(s), extra (download buttons).
export function cardTop(p, budgets, extra = '', lead = '') {
  const n = projNo(p.ref);
  return `<header class="pcard-head"><span class="eyebrow">${esc(tr('Project {n}', 'โครงการที่ {n}', { n }))}</span><h3>${esc(p.name || '—')}</h3><span class="code">${esc(p.ref)}</span></header>
    <div class="pcard-body">${lead}${calendar(p.dates)}
      <dl class="budgets">${budgets.map(([k, v]) => `<div><dt>${esc(k)}</dt><dd class="num">${v == null || v === '' ? '—' : num2(v)}</dd></div>`).join('')}</dl>
      ${extra ? `<div class="dl-row">${extra}</div>` : ''}</div>`;
}

// Pitching slot from the scheduling site: { date: 'yyyy-mm-dd', start, end, room, link } (link = the Meeting Link
// column, https only). Pitching is all online in Microsoft Teams (v2.9): the room is no longer shown; the place reads
// "Microsoft Teams" and the link "Join on Teams" (a room that is itself a link still opens).
const TEAMS = 'Microsoft Teams';
const teamsUrl = (s) => s?.link || (/^https:\/\/\S+$/.test(s?.room || '') ? s.room : '');
const dayOf = (s) => { const d = new Date(`${s.date}T00:00`); return Number.isNaN(+d) ? s.date : d.toLocaleDateString(locale(), { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }); };
export function slotLine(s, link) { // link: the meeting-link html to show instead of meetLink(s) (v2.27: the 15-minute rule)
  if (!s?.date) return `<p class="slot none">${icon('clock', 18)}${tr('Pitching time not scheduled yet', 'ยังไม่มีกำหนดเวลานำเสนอ')}</p>`;
  return `<p class="slot">${icon('clock', 18)}<span class="muted">${tr('Pitching', 'นำเสนอ')}</span><b>${esc(dayOf(s))}</b><b class="num">${esc(s.start)}${s.end ? `–${esc(s.end)}` : ''}</b><span>${TEAMS}</span>${link ?? meetLink(s)}</p>`;
}

// The slot's meeting link ("Join on Teams", new tab), or `empty` when there is none.
export function meetLink(s, empty = '') {
  const u = teamsUrl(s);
  return u ? `<a href="${esc(u)}" target="_blank" rel="noopener">${icon('ext', 14)}${tr('Join on Teams', 'เข้าร่วมใน Teams')}</a>` : empty;
}

// The same slot as plain text (print, My projects): "Tue 20 Oct 2026 · 13:00–13:20 · Microsoft Teams".
export function slotText(s) {
  if (!s?.date) return tr('Pitching time not scheduled yet', 'ยังไม่มีกำหนดเวลานำเสนอ');
  return [dayOf(s), `${s.start || ''}${s.end ? `–${s.end}` : ''}`, TEAMS].filter(Boolean).join(' · ');
}

// Time left to a slot (My projects, v2.9), in one unit: "3 days", "5 hours", "12 mins"; "Now" during the slot,
// "Pitched" after it, '' when not scheduled. Slot times are Bangkok time; a slot without an end lasts 20 minutes.
export function timeLeft(s, now = Date.now()) {
  if (!s?.date || !/^\d{1,2}:\d{2}$/.test(s.start || '')) return '';
  const at = (t) => Date.parse(`${s.date}T${t.padStart(5, '0')}:00+07:00`);
  const start = at(s.start);
  const end = /^\d{1,2}:\d{2}$/.test(s.end || '') ? at(s.end) : start + 20 * 60e3;
  if (Number.isNaN(start)) return '';
  if (now >= end) return tr('Pitched', 'นำเสนอแล้ว');
  if (now >= start) return tr('Now', 'ขณะนี้');
  const ms = start - now;
  const n = (u) => Math.floor(ms / u);
  if (ms >= 864e5) return n(864e5) === 1 ? tr('1 day', '1 วัน') : tr('{n} days', '{n} วัน', { n: n(864e5) });
  if (ms >= 36e5) return n(36e5) === 1 ? tr('1 hour', '1 ชั่วโมง') : tr('{n} hours', '{n} ชั่วโมง', { n: n(36e5) });
  const m = Math.max(1, Math.ceil(ms / 60e3));
  return m === 1 ? tr('1 min', '1 นาที') : tr('{n} mins', '{n} นาที', { n: m });
}

// Under every upload button (v2.9): the size limit and the file types the slot takes.
export const capNote = (types) => `<small class="muted cap">${esc(tr('Max 12 MB · {types}', 'ไม่เกิน 12 MB · {types}', { types }))}</small>`;

// What "unfinished" means on each tab: a required question unanswered (Code.gs preDone_ / pitchDone_ / resubDone_).
// v2.22: a two-section note counts when either section has text.
const noted = (x) => !!(String(x?.note ?? x?.summary ?? '').trim() || String(x?.disc || '').trim());
// Required answers of a Pitching card still empty (what "Mark as finished" waits for).
export const MISSING = (d, p) => {
  const x = d.pitch[p.ref] || {};
  return (isReq(d, 'pitch.summary') && !noted(x)) || (isReq(d, 'pitch.finalBudget') && x.finalBudget == null)
    || (isReq(d, 'pitch.noted') && !(x.noted || []).length);
};
// Required answers of a Pre-pitch card still empty (what "Mark as done" waits for).
export const PRE_MISSING = (d, p) => (isReq(d, 'pre.note') && !noted(d.pre?.[p.ref]))
  || (isReq(d, 'pre.approvedBudget') && d.pre?.[p.ref]?.approvedBudget == null);
// The Excel boxes' required note (v2.22): what their "Mark as done / finished" waits for.
export const FORM_MISSING = (d) => isReq(d, 'pre.formNote') && !noted(d.orgPre);
export const XL_MISSING = (d) => isReq(d, 'pitch.excelNote') && !noted(d.orgPitch);
export const UNFINISHED = {
  prepitch: (d, p) => PRE_MISSING(d, p) || (isReq(d, 'pre.finished') && !d.pre?.[p.ref]?.finished)
    || FORM_MISSING(d) || (isReq(d, 'pre.formFinished') && !d.orgPre?.finished),
  pitching: (d, p) => MISSING(d, p) || (isReq(d, 'pitch.finished') && !d.pitch[p.ref]?.finished)
    || (isReq(d, 'pitch.excelFinished') && !d.orgPitch?.finished) || XL_MISSING(d),
  resubmit: (d, p) => isReq(d, 'resub.decision') && !d.resub?.[p.ref]?.decision,
};
const DONE = {
  prepitch: () => tr('Every project has its required notes', 'ทุกโครงการมีบันทึกที่จำเป็นครบแล้ว'),
  pitching: () => tr('Every project has its required answers', 'ทุกโครงการตอบคำถามที่จำเป็นครบแล้ว'),
  resubmit: () => tr('Every project has a decision', 'ทุกโครงการตัดสินแล้ว'),
};
// The organization's own box, when one of its rules keeps every project unfinished: [selector, label].
const BOX = {
  prepitch: (d) => (FORM_MISSING(d) || (isReq(d, 'pre.formFinished') && !d.orgPre?.finished)) && ['.budget-form', tr('Budget proposal form', 'แบบฟอร์มรายการงบประมาณ')],
  pitching: (d) => (XL_MISSING(d) || (isReq(d, 'pitch.excelFinished') && !d.orgPitch?.finished)) && ['.xl-box', tr('Correct Excel file', 'ไฟล์ Excel ฉบับแก้ไข')],
  resubmit: () => false,
};
let onlyOpen = false; // "Unfinished only": kept while moving between tabs and organizations

// Banner at the top of a tab (an element with data-progress inside el): unfinished count, meter, a link to each
// unfinished project, and the filter that hides finished cards. Call again after every save.
export function progress(el, d, tab) {
  const host = el.querySelector('[data-progress]');
  const open = d.projects.filter((p) => UNFINISHED[tab](d, p));
  const n = open.length; const all = d.projects.length; let box;
  host.className = `progress ${n ? 'open' : 'done'}`;
  host.refresh = () => progress(el, d, tab);
  host.innerHTML = `<div class="pg-main">${icon(n ? 'alert' : 'check', 28)}
      <div class="grow"><b>${n ? tr('{n} of {all} projects unfinished', 'ยังไม่ครบ {n} จาก {all} โครงการ', { n, all }) : esc(DONE[tab]())}</b>
        <div class="meter" role="meter" aria-valuemin="0" aria-valuemax="${all}" aria-valuenow="${all - n}" aria-label="${esc(tr('Finished projects', 'โครงการที่ครบแล้ว'))}"><i style="width:${all ? ((all - n) / all) * 100 : 100}%"></i></div></div>
      ${n ? `<label class="check"><input type="checkbox" data-only ${onlyOpen ? 'checked' : ''}>${tr('Unfinished only', 'เฉพาะที่ยังไม่ครบ')}</label>` : ''}</div>
    ${n ? `<div class="pg-jump">${(box = BOX[tab](d)) ? `<a href="#" data-jump-box="${box[0]}">${esc(box[1])}</a>` : ''}${open.map((p) => `<a href="#" data-jump="${esc(p.ref)}" title="${esc(p.name || '')}">${esc(tr('Project {n}', 'โครงการที่ {n}', { n: projNo(p.ref) }))}</a>`).join('')}</div>` : ''}`;
  const keep = new Set(open.map((p) => p.ref));
  el.querySelectorAll('.pcard[data-ref]').forEach((c) => { c.hidden = onlyOpen && n > 0 && !keep.has(c.dataset.ref); });
}
document.addEventListener('change', (e) => {
  if (!e.target.matches('[data-only]')) return;
  onlyOpen = e.target.checked;
  e.target.closest('[data-progress]').refresh();
});
document.addEventListener('click', (e) => {
  const j = e.target.closest('[data-jump], [data-jump-box]');
  if (!j) return;
  e.preventDefault();
  document.querySelector(j.dataset.jumpBox || `.pcard[data-ref="${CSS.escape(j.dataset.jump)}"]`)?.scrollIntoView({ behavior: 'smooth', block: 'start' });
});

/* ---------- a card's saved data, read only (v2.18) ---------- */
// The Pitching tab's "Show Pre-pitch data" and the Edit page's "Card data" panel draw the same rows.
const yesNo = (v) => (v === 'Yes' ? tr('Yes', 'ใช่') : v === 'No' ? tr('No', 'ไม่') : '—');
const multi = (s) => (s ? esc(s).replace(/\n/g, '<br>') : '—');
const kvRow = (k, v) => `<dt>${esc(k)}</dt><dd>${v}</dd>`;
const has = (v) => v != null && v !== '' && !(Array.isArray(v) && !v.length);
// A project's Pre-pitch answers (d.pre[ref]).
export const preRows = (x = {}, nameOf = (e) => e) => [
  kvRow(tr('Estimated Approved budget', 'งบประมาณที่คาดว่าจะได้รับอนุมัติ'), esc(moneyOr(x.approvedBudget))),
  kvRow(tr('Approved project .docx?', 'อนุมัติไฟล์โครงการ .docx?'), `${esc(yesNo(x.docxOk))} ${fileChip(x.docxFile)}`),
  kvRow(tr('Approved project PDF?', 'อนุมัติไฟล์โครงการ PDF?'), `${esc(yesNo(x.pdfOk))} ${fileChip(x.pdfFile)}`),
  kvRow(`${tr('Note', 'บันทึก')} · ${SEC1()}`, multi(x.note)),
  kvRow(`${tr('Note', 'บันทึก')} · ${SEC2()}`, multi(x.disc)),
  kvRow(tr('Documents', 'เอกสาร'), (x.docs || []).map((f) => fileChip(f)).join(' ') || '—'),
  ...(x.finished ? [kvRow(tr('Done', 'เสร็จแล้ว'), esc(tr('{when} by {who}', '{when} โดย {who}', { when: dateTimeFmt(x.finished.at), who: nameOf(x.finished.by) })))] : []),
].join('');
// The organization's budget-form feedback (d.orgPre).
export const orgPreRows = (x = {}) => kvRow(tr('Feedback on the budget form', 'ข้อเสนอแนะต่อแบบฟอร์มงบประมาณ'), `${multi(x.note)} ${fileChip(x.file)}`);
// A project's Pitching answers (d.pitch[ref]).
export const pitchRows = (x = {}, nameOf = (e) => e) => [
  kvRow(`${tr('Summary', 'สรุป')} · ${SEC1()}`, multi(x.summary)),
  kvRow(`${tr('Summary', 'สรุป')} · ${SEC2()}`, multi(x.disc)),
  kvRow(tr('Final approved budget', 'งบประมาณอนุมัติขั้นสุดท้าย'), esc(moneyOr(x.finalBudget))),
  kvRow(tr('Noted documents', 'เอกสารบันทึก'), (x.noted || []).map((f) => fileChip(f)).join(' ') || '—'),
  ...(x.finished ? [kvRow(tr('Finished', 'เสร็จสิ้น'), esc(tr('{when} by {who}', '{when} โดย {who}', { when: dateTimeFmt(x.finished.at), who: nameOf(x.finished.by) })))] : []),
].join('');
// The organization's Correct Excel file (d.orgPitch).
export const orgPitchRows = (x = {}) => kvRow(tr('Correct Excel file', 'ไฟล์ Excel ฉบับแก้ไข'), `${x.note ? `${multi(x.note)} ` : ''}${fileChip(x.file) || '—'}`);
// Whether anything was saved: the panel shows a part only when it has data.
export const hasPre = (x) => !!x && ['approvedBudget', 'docxOk', 'pdfOk', 'note', 'disc', 'docs', 'docxFile', 'pdfFile'].some((k) => has(x[k]?.id ?? x[k])) || !!x.finished;
export const hasOrgPre = (x) => !!x && (has(x.note) || !!x.file?.id);
export const hasPitch = (x) => !!x && (has(x.summary) || has(x.disc) || has(x.finalBudget) || has(x.noted) || !!x.finished);
export const hasOrgPitch = (x) => !!x?.file?.id || has(x?.note);

/* ---------- two-section notes (v2.22) ---------- */
// Pre-pitch Note, Pitching Summary and Re-submission feedback: 1. Regulations Related (stored where the single note was,
// so earlier notes read as section 1) and 2. Discretion Adjustment. Each shows an example that can be copied.
export const SEC1 = () => tr('1. Regulations Related', '1. ระเบียบที่เกี่ยวข้อง');
export const SEC2 = () => tr('2. Discretion Adjustment', '2. ปรับตามดุลยพินิจ');
// Shown text is the briefed example; Copy gives the fill-in template.
const EXAMPLES = ['1. รายการงบประมาณที่ … ค่าอาหารเห็นควรปรับลดมื้อละ 50 ตามมติที่ 6 พฤศจิกายน 2569\n2. รายการงบประมาณที่ … ค่าสถานที่ ตามระเบียบ ข้อที่ … ไม่มีใบเสนอราคาจึงขอให้ทาง….แนบใบ', '1. รายการงบประมาณที่ … ค่า...เห็นควรให้ปรับลด... เนื่องจาก'];
const TEMPLATES = ['รายการงบประมาณที่ … ค่า...เห็นควรให้ปรับลด... ตาม', 'รายการงบประมาณที่ … ค่า...เห็นควรให้ปรับลด... เนื่องจาก'];
// keys = the two textareas' data-k values; values = their text; max = each one's limit; dis = 'disabled' or ''.
export function noteSections([k1, k2], [v1, v2], max, dis = '') {
  const hints = [tr('The regulation the budget does not follow. Example:', 'ระเบียบที่งบประมาณขององค์กรไม่เป็นไปตาม ตัวอย่าง:'),
    tr('Your own judgement. Example:', 'ความเห็นตามดุลยพินิจของผู้พิจารณา ตัวอย่าง:')];
  return [[k1, v1, SEC1()], [k2, v2, SEC2()]].map(([k, v, label], i) => `<div class="note-sec"><b class="note-k">${esc(label)}</b>
    <small class="muted note-ex${i ? '' : ' own'}">${esc(hints[i])} <q>${esc(EXAMPLES[i])}</q><button type="button" class="btn plain note-copy" data-copy="${i}">${tr('Copy', 'คัดลอก')}</button></small>
    <textarea data-k="${k}" maxlength="${max}" aria-label="${esc(label)}" ${dis}>${esc(v || '')}</textarea></div>`).join('');
}
document.addEventListener('click', async (e) => {
  const b = e.target.closest('[data-copy]');
  if (!b) return;
  try { await navigator.clipboard.writeText(TEMPLATES[Number(b.dataset.copy)]); toast(tr('Template copied', 'คัดลอกแบบฟอร์มแล้ว')); } catch { toast(tr('Couldn’t copy — select the text instead', 'คัดลอกไม่สำเร็จ — เลือกข้อความแทน')); }
});
// Top of Pre-pitch and Pitching (v2.22): marked files are not sent to the organizations, so marking is optional.
export const caution = () => `<div class="notice orange" role="note">${icon('alert', 18)}<span class="grow">${tr('Files are not sent to organizations (ชุมนุม). Marking documents is optional.', 'ระบบจะไม่ส่งไฟล์ให้ชุมนุม การมาร์กเอกสารจึงไม่บังคับ')}</span></div>`;
