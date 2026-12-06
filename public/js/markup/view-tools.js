// View tools shared by the PDF, Excel and Word editors: icon buttons, zoom by Ctrl/⌘ + wheel or pinch (trackpad, finger),
// a zoom control, and full screen with the tools on top.
const svg = (d) => `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
export const ICON = {
  undo: svg('<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/>'),
  redo: svg('<path d="m15 14 5-5-5-5"/><path d="M20 9H9.5a5.5 5.5 0 0 0 0 11H13"/>'),
  del: svg('<path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="m19 6-1 14H6L5 6"/><path d="M10 11v6M14 11v6"/>'),
  full: svg('<path d="M8 3H3v5M16 3h5v5M3 16v5h5M21 16v5h-5"/>'),
  unfull: svg('<path d="M3 8h5V3M21 8h-5V3M3 16h5v5M21 16h-5v5"/>'),
  zin: svg('<path d="M12 5v14M5 12h14"/>'),
  zout: svg('<path d="M5 12h14"/>'),
  sort: svg('<path d="M7 4v16M3 8l4-4 4 4M17 20V4M13 16l4 4 4-4"/>'),
  sample: svg('<path d="M12 3l1.9 4.6 4.6 1.9-4.6 1.9L12 16l-1.9-4.6-4.6-1.9 4.6-1.9z"/><path d="M19 15l.9 2.1L22 18l-2.1.9L19 21l-.9-2.1L16 18l2.1-.9z"/>'),
  save: svg('<path d="M5 3h11l3 3v13a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2z"/><path d="M8 3v5h7V3M8 21v-7h8v7"/>'),
  open: svg('<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v1"/><path d="M3 7v10a2 2 0 0 0 2 2h13l3-9H8l-3 9"/>'),
  help: svg('<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.5 2.3c-.6.3-1 .9-1 1.6v.6"/><circle cx="12" cy="17" r=".6" fill="currentColor"/>'),
  dl: svg('<path d="M12 3v12M7 10l5 5 5-5"/><path d="M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/>'),
  chev: svg('<path d="m6 9 6 6 6-6"/>'),
  prev: svg('<path d="m15 18-6-6 6-6"/>'), next: svg('<path d="m9 18 6-6-6-6"/>'),
  hl: svg('<path d="m9 11-6 6v3h9l3-3"/><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/>'),
};
// Line icons for the batch tools (Merge PDFs, Rename files). Kept here so Rename does not load the PDF editor.
export const BI = {
  up: svg('<path d="M12 19V5M6 11l6-6 6 6"/>'), down: svg('<path d="M12 5v14M6 13l6 6 6-6"/>'),
  left: svg('<path d="M19 12H5M11 6l-6 6 6 6"/>'), right: svg('<path d="M5 12h14M13 6l6 6-6 6"/>'),
  turn: svg('<path d="M20 11a8 8 0 1 0-2.3 5.7"/><path d="M20 4v7h-7"/>'), remove: svg('<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>'),
  undo: svg('<path d="M9 14 4 9l5-5"/><path d="M4 9h11a5 5 0 0 1 0 10h-3"/>'), close: svg('<path d="M6 6l12 12M18 6 6 18"/>'),
  add: svg('<path d="M12 5v14M5 12h14"/>'), save: svg('<path d="M12 4v11M7 10l5 5 5-5M5 20h14"/>'), merge: '<svg class="ed-ic" width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M8 3H5a2 2 0 0 0-2 2v10a2 2 0 0 0 2 2h3"/><path d="M14 7h5a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2h-7a2 2 0 0 1-2-2v-5"/><path d="M10 10h6M13 7v6"/></svg>',
};
export const ZOOM_MIN = 0.5; export const ZOOM_MAX = 4;
export const clampZoom = (z) => Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, Math.round(z * 100) / 100));
export const iconBtn = (id, label, face) => `<button type="button" id="${id}" class="vt-ic" title="${label}" aria-label="${label}">${face}</button>`;
// Zoom − / % / + and Save draft, Download, Undo, Redo, Delete, Full screen, as one markup string. `t(en, th)` translates.
// Save draft and Download sit here so they work in full screen too; the page wires them (index.html, fileActions).
// opts.open: an Open button first (the PDF editor, which has no File tab); opts.help: a "?" button last (tips);
// opts.pages: the page box after zoom (‹ Page [n] / N ›, wired by pageNav).
export const viewBar = (p, t = (en) => en, { open = false, help = false, pages = false } = {}) => `<div class="vt-zoom" role="group" aria-label="${t('Zoom', 'ซูม')}">${iconBtn(`${p}-zout`, t('Zoom out', 'ซูมออก'), ICON.zout)}<button type="button" id="${p}-zfit" class="vt-zpct" title="${t('Back to 100%', 'กลับเป็น 100%')}">100%</button>${iconBtn(`${p}-zin`, t('Zoom in', 'ซูมเข้า'), ICON.zin)}</div>${pages ? `<div class="vt-pages" role="group" aria-label="${t('Pages', 'หน้า')}">${iconBtn(`${p}-pgprev`, t('Previous page', 'หน้าก่อน'), ICON.prev)}<label><span class="vt-sr">${t('Page', 'หน้า')}</span><input type="number" id="${p}-pgnum" inputmode="numeric" min="1" value="1" title="${t('Page: type a number and press Enter', 'หน้า: พิมพ์เลขหน้าแล้วกด Enter')}"></label><span id="${p}-pgof" class="vt-pn">/ 1</span>${iconBtn(`${p}-pgnext`, t('Next page', 'หน้าถัดไป'), ICON.next)}</div>` : ''}
  <div class="vt-acts">${open ? iconBtn(`${p}-open`, t('Open another file', 'เปิดไฟล์อื่น'), ICON.open) : ''}${iconBtn(`${p}-draft`, t('Save draft on this device', 'บันทึกฉบับร่างในเครื่องนี้'), ICON.save)}${iconBtn(`${p}-dl`, t('Download', 'ดาวน์โหลด'), ICON.dl)}${iconBtn(`${p}-undo`, t('Undo (Ctrl+Z)', 'เลิกทำ (Ctrl+Z)'), ICON.undo)}${iconBtn(`${p}-redo`, t('Redo (Ctrl+Y)', 'ทำซ้ำ (Ctrl+Y)'), ICON.redo)}${iconBtn(`${p}-del`, t('Delete', 'ลบ'), ICON.del)}${iconBtn(`${p}-full`, t('Full screen', 'เต็มจอ'), ICON.full)}${help ? iconBtn(`${p}-help`, t('Tips and shortcuts', 'เคล็ดลับและคีย์ลัด'), ICON.help) : ''}</div>`;

// Zoom gestures on `el`: Ctrl/⌘ + wheel (Chrome and Edge also send a trackpad pinch this way; a plain wheel still
// scrolls), and finger pinch: Safari (iPad, Mac trackpad) sends gesture events with the scale, other browsers two
// touches. zoomTo(z, clientX, clientY) gets the new zoom and the screen point that should stay put.
export function pinchZoom(el, getZoom, zoomTo) {
  el.addEventListener('wheel', (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    e.preventDefault(); zoomTo(getZoom() * Math.exp(-e.deltaY * 0.0025), e.clientX, e.clientY);
  }, { passive: false });
  if ('ongesturestart' in window) {
    let z0 = 1;
    el.addEventListener('gesturestart', (e) => { e.preventDefault(); z0 = getZoom(); });
    el.addEventListener('gesturechange', (e) => { e.preventDefault(); zoomTo(z0 * e.scale, e.clientX, e.clientY); });
    el.addEventListener('gestureend', (e) => e.preventDefault());
    return;
  }
  let pinch = null;
  const dist = (ts) => Math.hypot(ts[0].clientX - ts[1].clientX, ts[0].clientY - ts[1].clientY);
  el.addEventListener('touchstart', (e) => { if (e.touches.length === 2) pinch = { d: dist(e.touches), z: getZoom() }; }, { passive: true });
  el.addEventListener('touchmove', (e) => {
    if (!pinch || e.touches.length !== 2) return;
    e.preventDefault();
    zoomTo(pinch.z * dist(e.touches) / pinch.d, (e.touches[0].clientX + e.touches[1].clientX) / 2, (e.touches[0].clientY + e.touches[1].clientY) / 2);
  }, { passive: false });
  el.addEventListener('touchend', (e) => { if (e.touches.length < 2) pinch = null; });
}

// Keeps the content point under (cx, cy) in place while `scroller`'s content grows or shrinks by k = new / old zoom.
// apply() resizes the content. No point: the centre of the scroller.
export function zoomAround(scroller, k, cx, cy, apply) {
  const r = scroller.getBoundingClientRect();
  if (cx == null) { cx = r.left + r.width / 2; cy = r.top + r.height / 2; }
  const ox = scroller.scrollLeft + cx - r.left; const oy = scroller.scrollTop + cy - r.top;
  apply();
  scroller.scrollLeft = ox * k - (cx - r.left); scroller.scrollTop = oy * k - (cy - r.top);
}

// Zoom by CSS `zoom` on the element content() returns (Excel grid, Word page); gestures, keys (Ctrl/⌘ + = − 0 while
// the focus is inside `box`) and the −/%/+ buttons with id prefix p.
export function cssZoom(box, scroller, content, p) {
  let z = 1;
  const pct = box.querySelector(`#${p}-zfit`);
  const zoomTo = (nz, cx, cy) => {
    nz = clampZoom(nz); if (nz === z) return;
    const k = nz / z; z = nz;
    zoomAround(scroller, k, cx, cy, () => { const c = content(); if (c) c.style.zoom = z; });
    pct.textContent = `${Math.round(z * 100)}%`;
  };
  pinchZoom(scroller, () => z, zoomTo);
  box.querySelector(`#${p}-zin`).onclick = () => zoomTo(z * 1.25);
  box.querySelector(`#${p}-zout`).onclick = () => zoomTo(z / 1.25);
  pct.onclick = () => zoomTo(1);
  box.addEventListener('keydown', (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    if (e.key === '=' || e.key === '+') { e.preventDefault(); zoomTo(z * 1.25); }
    else if (e.key === '-') { e.preventDefault(); zoomTo(z / 1.25); }
    else if (e.key === '0') { e.preventDefault(); zoomTo(1); }
  });
  return { get: () => z, zoomTo };
}

// The page box (viewBar opts.pages): pages() lists the page elements inside `scroller`. The number follows scrolling;
// typing a number (Enter) or pressing ‹ › scrolls that page to the top, just under the floating toolbar. Returns a
// function to call when the pages change (the Word editor lays its pages out again as you type).
export function pageNav(root, p, scroller, pages) {
  const inp = root.querySelector(`#${p}-pgnum`); const of = root.querySelector(`#${p}-pgof`);
  const prev = root.querySelector(`#${p}-pgprev`); const next = root.querySelector(`#${p}-pgnext`);
  if (!inp) return () => {};
  const bar = root.querySelector('.mk-bar, .oe-bar');
  const off = () => Math.max(0, (bar?.getBoundingClientRect().bottom ?? 0) - scroller.getBoundingClientRect().top) + 12;
  const current = () => {
    const line = scroller.getBoundingClientRect().top + off() + 48; let k = 0;
    pages().forEach((el, i) => { if (el.getBoundingClientRect().top <= line) k = i; });
    return k;
  };
  const show = () => {
    const n = pages().length; const k = current();
    of.textContent = `/ ${n || 1}`; inp.max = n || 1;
    if (document.activeElement !== inp) inp.value = k + 1;
    prev.disabled = k <= 0; next.disabled = k >= n - 1;
  };
  const go = (i) => {
    const ps = pages(); if (!ps.length) return;
    const el = ps[Math.max(0, Math.min(ps.length - 1, i))];
    scroller.scrollTop += el.getBoundingClientRect().top - scroller.getBoundingClientRect().top - off();
    show();
  };
  let frame = 0;
  scroller.addEventListener('scroll', () => { if (!frame) frame = requestAnimationFrame(() => { frame = 0; show(); }); }, { passive: true });
  inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); go(Math.round(+inp.value) - 1); inp.blur(); } else if (e.key === 'Escape') { inp.blur(); } });
  inp.addEventListener('change', () => go(Math.round(+inp.value) - 1));
  inp.addEventListener('blur', show);
  prev.onclick = () => go(current() - 1); next.onclick = () => go(current() + 1);
  show();
  show.current = current; // the page at the top (index)
  return show;
}

// A toolbar floating over the content that scrolls under it: keeps --bar-h on `box` equal to the bar's height (it
// wraps onto more rows on narrow screens), so the content and sticky headers start below it.
export function floatBar(box, bar) {
  const set = () => box.style.setProperty('--bar-h', `${bar.offsetHeight}px`);
  new ResizeObserver(set).observe(bar); set();
  // iPad: the on-screen keyboard scrolls the window to the caret and the bar went off the top with it. While the
  // keyboard is up (the visible area is shorter than the window), the bar moves down to the top of the visible area,
  // never past the bottom of `box`.
  const vv = window.visualViewport; if (!vv) return;
  const follow = () => {
    if (!bar.isConnected) { vv.removeEventListener('resize', follow); vv.removeEventListener('scroll', follow); window.removeEventListener('scroll', follow); return; }
    const keyboard = vv.height < document.documentElement.clientHeight - 80;
    const r = box.getBoundingClientRect();
    const dy = keyboard ? Math.min(Math.max(0, vv.offsetTop - r.top), Math.max(0, r.height - bar.offsetHeight - 16)) : 0;
    bar.style.transform = dy ? `translateY(${Math.round(dy)}px)` : '';
  };
  vv.addEventListener('resize', follow); vv.addEventListener('scroll', follow); window.addEventListener('scroll', follow, { passive: true });
}

// Full screen for `box`: class `cls` makes the box fill the browser window (Escape leaves). The button with id `${p}-full` toggles it and swaps its icon.
export function fullScreen(box, p, cls, t = (en) => en, onChange = () => {}) {
  const fsEl = () => document.fullscreenElement || document.webkitFullscreenElement;
  const btn = box.querySelector(`#${p}-full`);
  let api = false;
  const isOn = () => box.classList.contains(cls);
  const set = (on) => {
    if (on === isOn()) return;
    box.classList.toggle(cls, on);
    const label = on ? t('Exit full screen', 'ออกจากเต็มจอ') : t('Full screen', 'เต็มจอ');
    btn.innerHTML = on ? ICON.unfull : ICON.full; btn.title = label; btn.setAttribute('aria-label', label);
    onChange(on);
  };
  const names = ['fullscreenchange', 'webkitfullscreenchange'];
  const onFs = () => {
    if (!box.isConnected) { names.forEach((n) => document.removeEventListener(n, onFs)); return; }
    if (fsEl() === box) api = true; else if (api) { api = false; set(false); }
  };
  names.forEach((n) => document.addEventListener(n, onFs));
  const onKey = (e) => {
    if (!box.isConnected) { document.removeEventListener('keydown', onKey); return; }
    if (e.key !== 'Escape' || e.defaultPrevented || !isOn() || fsEl() || /INPUT|SELECT/.test(e.target.tagName)) return; // typing in the text or page still leaves
    set(false);
  };
  document.addEventListener('keydown', onKey);
  btn.onclick = async () => {
    document.activeElement?.blur?.();
    if (isOn()) { if (fsEl()) (document.exitFullscreen || document.webkitExitFullscreen).call(document); set(false); return; }
    // The editor fills the browser window. The browser's own full screen is not used: Microsoft Edge's scareware
    // blocker flags pages that take over the screen (seen on 10 Nov 2026). F11 still makes the window full screen.
    set(true);
  };
  return { isOn };
}

// Tips and shortcuts under the "?" button: a small panel in the editor box (so it shows in full screen too); the button
// opens and closes it, as do Escape and a click outside.
export function helpPop(btn, html) {
  btn.setAttribute('aria-expanded', 'false');
  btn.onclick = () => {
    const box = btn.closest('.oe, .mk') || document.body;
    let m = box.querySelector(':scope > .vt-help');
    if (m && !m.hidden) { m.hidden = true; btn.setAttribute('aria-expanded', 'false'); return; }
    if (!m) { m = document.createElement('div'); m.className = 'vt-help'; m.setAttribute('role', 'dialog'); m.setAttribute('aria-label', 'Tips and shortcuts'); m.tabIndex = -1; box.append(m); }
    m.innerHTML = `<h3>Tips and shortcuts</h3>${html}`;
    const r = btn.getBoundingClientRect();
    m.hidden = false; m.style.top = `${r.bottom + 6}px`; m.style.left = `${Math.max(8, Math.min(r.right - 340, innerWidth - 348))}px`;
    btn.setAttribute('aria-expanded', 'true'); m.focus({ preventScroll: true });
    const close = (e) => { if (e && (m.contains(e.target) || btn.contains(e.target))) return; m.hidden = true; btn.setAttribute('aria-expanded', 'false'); removeEventListener('pointerdown', close, true); removeEventListener('keydown', key, true); };
    const key = (e) => { if (e.key === 'Escape') { e.stopPropagation(); close(); btn.focus(); } };
    addEventListener('pointerdown', close, true); addEventListener('keydown', key, true);
  };
}

// A short message inside `box` (an editor in full screen, where the page's status line is out of sight).
export function toast(box, text, ms = 3500) {
  let el = box.querySelector(':scope > .vt-toast');
  if (!el) { el = document.createElement('div'); el.className = 'vt-toast'; el.setAttribute('role', 'status'); box.append(el); }
  el.textContent = text; el.hidden = false; clearTimeout(el.timer); el.timer = setTimeout(() => { el.hidden = true; }, ms);
}

// A small menu under `btn` (the Download button's file formats): items [[value, label, note]]; onPick(value). Placed
// in the button's editor box, so it shows in full screen too; Escape or a click outside closes it.
// `focus`: the value of the item that takes the focus when the menu opens (the first item if not given).
export function actionMenu(btn, items, onPick, { focus = null } = {}) {
  const box = btn.closest('.oe, .mk') || document.body; // in the editor, so the menu is not behind it in full screen
  let m = box.querySelector(':scope > .vt-menu');
  if (!m) { m = document.createElement('div'); m.className = 'vt-menu'; m.setAttribute('role', 'menu'); box.append(m); }
  m.innerHTML = items.map(([v, label, note]) => `<button type="button" role="menuitem" data-v="${v}">${label}<small>${note}</small></button>`).join('');
  btn.setAttribute('aria-haspopup', 'menu');
  // Placed by its real width (long notes make it wider than its minimum): right-aligned to the button, 8px from
  // the window edges, and never wider than the window.
  const r = btn.getBoundingClientRect();
  m.hidden = false; m.style.top = `${r.bottom + 6}px`; m.style.left = '8px'; // measured where it has room (width cap: view-tools.css)
  const w = m.offsetWidth; m.style.left = `${Math.max(8, Math.min(r.right - w, innerWidth - w - 8))}px`;
  (m.querySelector(`button[data-v="${focus}"]`) || m.querySelector('button')).focus();
  const close = (e) => { if (e && m.contains(e.target)) return; m.hidden = true; removeEventListener('pointerdown', close, true); removeEventListener('keydown', key, true); };
  const key = (e) => {
    if (e.key === 'Escape') { e.stopPropagation(); e.preventDefault(); close(); btn.focus(); return; }
    const all = [...m.querySelectorAll('button')]; const i = all.indexOf(document.activeElement);
    const to = { ArrowDown: i + 1, ArrowUp: i - 1, Home: 0, End: all.length - 1 }[e.key]; if (to == null) return;
    e.preventDefault(); all[(to + all.length) % all.length].focus();
  };
  addEventListener('pointerdown', close, true); addEventListener('keydown', key, true);
  m.onclick = (e) => { const b = e.target.closest('[data-v]'); if (!b) return; close(); onPick(b.dataset.v); };
}

const escH = (t) => String(t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const isMac = () => /Mac|iPhone|iPad/.test(navigator.platform || '');

/**
 * The open-a-file card shown before a file is open: icon, title, one sentence on what goes in and comes out, the
 * Open button (plus `more` buttons such as Try an example), the limits, and tips. A file can also be dropped on
 * `zone` (the tool's view) or pasted (Ctrl/⌘+V) while the tool is shown. A file of another type gets a message in the
 * card saying what this tool opens.
 * opts: { icon, title, text, accept: ['.pdf'], what: 'PDF files', multiple, button: 'Open a file', buttonId, more: [{ id,
 * label, run }], limit, help, zone, heading: 'h2', onFiles(files), onSkip(text) }. onSkip also gets the message about
 * files left out (for a tool whose card hides once files are in). Returns { el, say(text) }.
 */
/** Whether file f is one of accept (['.pdf', 'application/pdf', …]; empty: any file). By extension, or by type. */
export const fileOk = (f, accept = []) => !accept.length || accept.some((a) => (a.startsWith('.') ? f.name.toLowerCase().endsWith(a) : f.type === a));
/** The one message for a file a tool does not open; what: 'PDF files', 'Excel or CSV files'… */
export const notOurs = (f, what, multiple = false) => `${f.name} is not one of the ${what} this tool opens. Choose ${multiple ? 'files' : 'a file'} of that type, or open it in another tool from Start.`;

export function openCard(host, opts) {
  const { icon = '', title, text, accept = [], what = 'files', multiple = false, button = 'Open a file', buttonId = '', more = [], limit = '', help = '', zone = null, heading = 'h2', onFiles, onSkip = () => {} } = opts;
  const el = document.createElement('div'); el.className = 'ed-empty vt-open';
  const pasteKey = isMac() ? '⌘V' : 'Ctrl+V';
  // Limits on one line, drop and paste on their own line, so neither breaks in an odd place.
  el.innerHTML = `${icon}<${heading}>${escH(title)}</${heading}><p>${text}</p>
    <div class="vt-open-acts"><button type="button" class="action-btn"${buttonId ? ` id="${buttonId}"` : ''}>${escH(button)}</button>${more.map((m) => `<button type="button" class="gc-btn"${m.id ? ` id="${m.id}"` : ''}>${escH(m.label)}</button>`).join('')}</div>
    ${limit ? `<p class="ed-limit">${limit}</p>` : ''}<p class="ed-limit vt-open-drop">Or drop ${multiple ? 'them' : 'it'} here, or paste with ${pasteKey}</p>
    <p class="vt-open-msg" role="status" hidden></p>
    ${help ? `<p class="help-text ed-help">${help}</p>` : ''}`;
  host.replaceChildren(el);
  const msg = el.querySelector('.vt-open-msg');
  const say = (t) => { msg.textContent = t; msg.hidden = !t; if (t) onSkip(t); };
  const input = document.createElement('input'); input.type = 'file'; input.multiple = multiple; input.hidden = true; if (accept.length) input.accept = accept.join(',');
  el.append(input);
  const ok = (f) => fileOk(f, accept);
  const take = (list) => {
    const files = [...list]; if (!files.length) return;
    const good = files.filter(ok); const bad = files.filter((f) => !ok(f));
    if (!good.length) { say(notOurs(bad[0], what, multiple)); return; }
    say(bad.length ? `${bad.length} file${bad.length > 1 ? 's were' : ' was'} left out: this tool opens ${what}.` : '');
    onFiles(multiple ? good : [good[0]]);
  };
  el.querySelector('.vt-open-acts .action-btn').onclick = () => input.click();
  input.onchange = () => { const fs = [...input.files]; input.value = ''; take(fs); };
  more.forEach((m, i) => { el.querySelectorAll('.vt-open-acts .gc-btn')[i].onclick = m.run; });
  if (zone && !zone.dataset.vtDrop) {
    zone.dataset.vtDrop = '1'; // once per view: the card is drawn again when a file closes
    const files = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
    zone.addEventListener('dragover', (e) => { if (!files(e)) return; e.preventDefault(); zone.classList.add('ed-drop'); });
    zone.addEventListener('dragleave', (e) => { if (!zone.contains(e.relatedTarget)) zone.classList.remove('ed-drop'); });
    zone.addEventListener('drop', (e) => { zone.classList.remove('ed-drop'); if (!files(e) || !e.dataTransfer.files.length) return; e.preventDefault(); zone.vtTake?.(e.dataTransfer.files); });
    // Paste a file (copied in Finder or Explorer) while this tool is shown and nothing editable has the focus.
    document.addEventListener('paste', (e) => {
      if (e.defaultPrevented || !zone.offsetParent || !e.clipboardData?.files.length) return; // taken already (Sign in an editor)
      const t = e.target; if (t.closest?.('input, textarea, [contenteditable=""], [contenteditable="true"]')) return;
      e.preventDefault(); zone.vtTake?.(e.clipboardData.files);
    });
  }
  if (zone) zone.vtTake = take; // the latest card's rules (a tool may draw its card again)
  return { el, say };
}

/**
 * A progress bar with text and Cancel, for slow work (reading pages, OCR). Shown in `host` until done or failed.
 * Returns { signal, set(done, total, text), done(text?), fail(text?) }; Cancel aborts `signal` and calls onCancel().
 * total 0 shows a moving bar (amount unknown).
 */
export function progress(host, { label = 'Working', onCancel = () => {} } = {}) {
  const ctl = new AbortController();
  const el = document.createElement('div'); el.className = 'vt-prog';
  el.innerHTML = `<div class="vt-prog-top"><span class="vt-prog-t" role="status" aria-live="polite">${escH(label)}…</span><button type="button" class="vt-prog-x">Cancel</button></div>
    <div class="vt-prog-bar" role="progressbar" aria-label="${escH(label)}" aria-valuemin="0" aria-valuemax="100"><i></i></div>`;
  host.replaceChildren(el); host.hidden = false;
  const t = el.querySelector('.vt-prog-t'); const bar = el.querySelector('.vt-prog-bar'); const fill = bar.firstElementChild;
  const end = () => { el.remove(); if (!host.children.length) host.hidden = true; };
  el.querySelector('.vt-prog-x').onclick = () => { ctl.abort(); end(); onCancel(); };
  const set = (n, total, text) => {
    if (text) t.textContent = text;
    if (total > 0) { const pct = Math.max(0, Math.min(100, Math.round((n / total) * 100))); bar.classList.remove('vt-busy'); fill.style.width = `${pct}%`; bar.setAttribute('aria-valuenow', String(pct)); }
    else { bar.classList.add('vt-busy'); bar.removeAttribute('aria-valuenow'); }
  };
  set(0, 0);
  return { signal: ctl.signal, set, done: end, fail: end };
}

/**
 * A list of findings (number checks, search hits, changes) with a count, a filter by kind and by text, grouped by
 * place, and a click (or Enter) on a finding calls onPick(item). items: [{ kind: 'error'|'warn'|'info', group, text,
 * detail, ...anything onPick needs }]. noun: what the count counts ['finding', 'findings']. Returns { set(items, note?), clear() }.
 */
const KINDS = { error: 'Errors', warn: 'To check', info: 'Notes' };
// onClose: a Close button beside the title (closeLabel names it). actions: buttons placed under the note, so the
// title comes first, for the eye and for a screen reader.
export function findingsPanel(host, { title = 'Findings', empty = 'Nothing found.', onPick = () => {}, noun = ['finding', 'findings'], onClose = null, closeLabel = 'Close', actions = [] } = {}) {
  const el = document.createElement('section'); el.className = 'vt-find';
  const hid = `vt-fh-${Math.random().toString(36).slice(2, 8)}`;
  el.setAttribute('aria-labelledby', hid);
  el.innerHTML = `<div class="vt-find-top"><h3 id="${hid}">${escH(title)}</h3><span class="vt-find-n" aria-live="polite"></span>${onClose ? `<button type="button" class="vt-side-x vt-find-x" title="Close" aria-label="${escH(closeLabel)}">${BI.close}</button>` : ''}</div>
    <p class="vt-find-note" hidden></p>${actions.length ? '<div class="vt-find-acts"></div>' : ''}
    <div class="vt-find-tools"><div class="vt-find-kinds" role="group" aria-label="Show"></div><input type="search" class="vt-find-q" placeholder="Filter" aria-label="Filter the findings"></div>
    <div class="vt-find-list"></div>`;
  if (onClose) el.querySelector('.vt-find-x').onclick = onClose;
  if (actions.length) el.querySelector('.vt-find-acts').append(...actions);
  host.replaceChildren(el);
  const list = el.querySelector('.vt-find-list'); const kindsEl = el.querySelector('.vt-find-kinds'); const q = el.querySelector('.vt-find-q');
  let items = []; let kind = 'all';
  const draw = () => {
    const words = q.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const shown = items.filter((it) => (kind === 'all' || it.kind === kind) && words.every((w) => `${it.group} ${it.text} ${it.detail || ''}`.toLowerCase().includes(w)));
    el.querySelector('.vt-find-n').textContent = items.length ? `${shown.length === items.length ? items.length : `${shown.length} of ${items.length}`} ${items.length === 1 ? noun[0] : noun[1]}` : '';
    if (!items.length) { list.innerHTML = `<p class="vt-find-empty">${escH(empty)}</p>`; return; }
    if (!shown.length) { list.innerHTML = '<p class="vt-find-empty">No findings match. Clear the filter to see them all.</p>'; return; }
    const groups = new Map(); shown.forEach((it) => { if (!groups.has(it.group)) groups.set(it.group, []); groups.get(it.group).push(it); });
    list.innerHTML = [...groups].map(([g, its]) => `<div class="vt-find-g"><h4>${escH(g)}</h4><ul>${its.map((it) => `<li><button type="button" class="vt-find-i vt-k-${it.kind}" data-i="${items.indexOf(it)}"><span class="vt-find-dot" aria-hidden="true"></span><span><b>${escH(it.text)}</b>${it.detail ? `<small>${escH(it.detail)}</small>` : ''}</span><span class="vt-sr">${KINDS[it.kind] || ''}</span></button></li>`).join('')}</ul></div>`).join('');
  };
  const drawKinds = () => {
    const have = ['all', ...Object.keys(KINDS).filter((k) => items.some((it) => it.kind === k))];
    if (!have.includes(kind)) kind = 'all';
    kindsEl.innerHTML = have.length > 2 ? have.map((k) => `<button type="button" aria-pressed="${k === kind}" data-k="${k}">${k === 'all' ? 'All' : KINDS[k]} <span>${k === 'all' ? items.length : items.filter((it) => it.kind === k).length}</span></button>`).join('') : '';
  };
  kindsEl.onclick = (e) => { const b = e.target.closest('[data-k]'); if (!b) return; kind = b.dataset.k; drawKinds(); draw(); };
  q.oninput = draw;
  list.onclick = (e) => {
    const b = e.target.closest('[data-i]'); if (!b) return;
    b.focus(); // Safari does not focus a clicked button; the arrow keys then move on from here
    list.querySelectorAll('[aria-current]').forEach((x) => x.removeAttribute('aria-current')); b.setAttribute('aria-current', 'true'); onPick(items[+b.dataset.i]);
  };
  list.onkeydown = (e) => { // up and down move between findings
    if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
    const all = [...list.querySelectorAll('.vt-find-i')]; const i = all.indexOf(document.activeElement); if (i < 0) return;
    e.preventDefault(); all[Math.max(0, Math.min(all.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1)))].focus();
  };
  const set = (next, note = '') => { items = next || []; const n = el.querySelector('.vt-find-note'); n.textContent = note; n.hidden = !note; drawKinds(); draw(); };
  set([]);
  return { set, clear: () => set([]) };
}

// Alert window (from TUSUFinanceFeedback public/js/ui.js dialog): a title, a message, buttons; the page behind is
// dimmed. Resolves the value of the button pressed (Esc or a click outside gives `none`). html is already escaped.
// buttons: [{ v, label, primary }]; the last one gets the focus.
/** confirm() in the site's look: resolves true (ok) or false (cancel, Escape, a click outside). text is plain text. */
export const askBox = (title, text, { ok = 'OK', cancel = 'Cancel', tone = '' } = {}) =>
  noticeBox(title, `<p>${String(text).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]))}</p>`, [{ v: false, label: cancel }, { v: true, label: ok, primary: true }], { none: false, tone });

/** prompt() in the site's look: one text field; resolves its text (trimmed), or null on Cancel or Escape. Enter = ok. */
export function inputBox(title, label, value = '', { ok = 'OK', type = 'text', placeholder = '' } = {}) {
  const e = (t) => String(t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const id = `vt-in-${Date.now()}`; let text = value;
  const p = noticeBox(title, `<label class="vt-modal-field" for="${id}">${e(label)}<input id="${id}" type="${type}" value="${e(value)}" placeholder="${e(placeholder)}" autocomplete="off" spellcheck="false"></label>`,
    [{ v: false, label: 'Cancel' }, { v: true, label: ok, primary: true }], { none: false });
  const box = document.getElementById(id);
  if (box) {
    box.oninput = () => { text = box.value; };
    box.onkeydown = (k) => { if (k.key === 'Enter') { k.preventDefault(); box.closest('.vt-modal').querySelector('.vt-modal-btn.primary').click(); } };
    box.focus(); box.select();
  }
  return p.then((go) => (go ? text.trim() : null));
}

export function noticeBox(title, html, buttons = [{ v: true, label: 'OK', primary: true }], { none = null, tone = '' } = {}) {
  return new Promise((resolve) => {
    const back = document.createElement('div'); back.className = 'vt-modal-back';
    const esc = (t) => String(t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    const id = `vt-m-${Date.now()}`;
    back.innerHTML = `<div class="vt-modal ${tone}" role="alertdialog" aria-modal="true" aria-labelledby="${id}">
      ${tone === 'warn' ? `<svg class="vt-modal-ic" width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 9v4M12 17h.01"/><path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/></svg>` : ''}
      <h2 id="${id}">${esc(title)}</h2>${html}
      <div class="vt-modal-acts">${buttons.map((b, i) => `<button type="button" class="vt-modal-btn${b.primary ? ' primary' : ''}" data-i="${i}">${esc(b.label)}</button>`).join('')}</div></div>`;
    const before = document.activeElement;
    const done = (v) => { back.remove(); removeEventListener('keydown', key, true); before?.focus?.({ preventScroll: true }); resolve(v); };
    const key = (e) => {
      if (e.key === 'Escape') { e.stopPropagation(); e.preventDefault(); done(none); }
      if (e.key === 'Tab') { // keep the focus in the window (its buttons, and any control in its text)
        const bs = [...back.querySelectorAll('button, input, select, textarea')]; const i = bs.indexOf(document.activeElement);
        e.preventDefault(); bs[(i + (e.shiftKey ? -1 : 1) + bs.length) % bs.length].focus();
      }
    };
    back.addEventListener('click', (e) => { if (e.target === back) done(none); const b = e.target.closest('[data-i]'); if (b) done(buttons[Number(b.dataset.i)].v); });
    addEventListener('keydown', key, true);
    document.body.append(back);
    back.querySelector('.vt-modal-acts button:last-child').focus();
  });
}
