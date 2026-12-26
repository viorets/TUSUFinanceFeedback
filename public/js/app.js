import { firebaseConfig, SCRIPT_URL } from './config.js';
import { tr, getLang, setLang, setTexts } from './i18n.js';
import { setMaster } from './master.js';
import { $, esc, icon, toast, dialog, errorBox, skeleton, ROLE_LABEL } from './ui.js';

const root = $('#app');
if (window.tooOld) throw new Error('browser too old'); // index.html shows "Please update your browser"

// Night mode: follows the device until the moon / sun button picks one; the choice is kept on this device.
// index.html applies the kept choice before the first paint.
const dark = () => document.documentElement.dataset.theme === 'dark'
  || (!document.documentElement.dataset.theme && matchMedia('(prefers-color-scheme: dark)').matches);
const themeColor = () => document.querySelector('meta[name=theme-color]')?.setAttribute('content', dark() ? '#111416' : '#dfe9ec');
function toggleTheme() {
  const next = dark() ? 'light' : 'dark';
  document.documentElement.dataset.theme = next;
  try { localStorage.setItem('theme', next); } catch { /* private mode: this visit only */ }
  themeColor();
  $('#theme').innerHTML = icon(dark() ? 'sun' : 'moon', 18);
}
themeColor();
matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => { themeColor(); const b = $('#theme'); if (b) b.innerHTML = icon(dark() ? 'sun' : 'moon', 18); });
const TITLE = 'Pitch feedback#2';

if (!firebaseConfig.apiKey || !SCRIPT_URL) {
  root.innerHTML = `<div class="signin"><div class="card"><img src="icon.svg" alt=""><h2 style="margin-top:14px">Setup needed</h2>
    <p class="muted">Fill in <code>firebaseConfig</code> and <code>SCRIPT_URL</code> in <code>public/js/config.js</code>. See README.md.</p></div></div>`;
  throw new Error('config missing');
}

const { onUser, signIn, logOut } = await import('./firebase.js');
const api = await import('./api.js');

const VIEWS = {
  list: () => import('./views/list.js'),
  org: () => import('./views/org.js'),
  admin: () => import('./views/admin.js'),
  dashboard: () => import('./views/dashboard.js'),
  control: () => import('./views/control.js'),
  mine: () => import('./views/mine.js'),
  schedule: () => import('./views/schedule.js'),
  markup: () => import('./views/markup.js'),
  plan: () => import('./views/plan.js'),
};

const ctx = {
  user: null, me: null, boot: null,
  // Admin console: Admins and Chiefs (only Admins see the edit log; the server enforces both).
  get console() { return ctx.me?.role === 'Admin' || ctx.me?.role === 'Chief'; },
  // Data team staff open the admin console for the edit log only.
  get adminTab() { return ctx.console || !!ctx.me?.log; },
  // Close / open a case: Admins, Chiefs and Data team staff (the server sends it as me.case).
  get canCase() { return !!ctx.me?.case; },
  get canEdit() { return ['Admin', 'Chief', 'Staff', 'Data team staff'].includes(ctx.me?.role); },
  // Control tab (site text, required questions): the script owner and Data team staff. The server checks too.
  get control() { return !!ctx.me?.control; },
  // Display name set in the admin console, else the email.
  nameOf: (email) => ctx.boot?.names?.[email] || email,
  go: (h) => { location.hash = h; },
};
let current = null; // the mounted view module (may export isDirty)
let lastHash = location.hash;

function parse(hash) {
  const [path, query = ''] = hash.split('?');
  const [, a = '', b = '', c = ''] = path.replace(/^#/, '').split('/');
  if (a === 'markup') return { view: 'markup', q: new URLSearchParams(query) };
  if (a === 'org' && b) return { view: 'org', ref: decodeURIComponent(b), tab: c || 'prepitch' };
  if (a === 'admin') return { view: 'admin' };
  if (a === 'plan') return { view: 'plan' }; // budget plan, opened from the Admin console
  if (a === 'dashboard') return { view: 'dashboard' };
  if (a === 'control') return { view: 'control' };
  if (a === 'mine') return { view: 'mine' };
  if (a === 'schedule') return { view: 'schedule' };
  return { view: 'list' };
}

function shell(route) {
  const tab = (href, ic, label, on) => `<a href="${href}" class="${on ? 'on' : ''}">${icon(ic, 18)}<span>${label}</span></a>`;
  const roleLabel = ROLE_LABEL(ctx.me.role);
  return `<div class="chrome"><header class="topbar">
    <button id="regs" class="rg-burger" aria-label="ระเบียบและอัตรา" title="ระเบียบและอัตรา">${icon('menu', 22)}</button>
    <a class="brand" href="#/"><img class="brand-logo" src="icon.svg" alt=""><span class="grow"><b>${TITLE}</b><span>TUSU Budget Pitching</span></span></a>
    <nav class="topnav">
      <button id="refresh" title="${tr('Refresh: load this page again from the server (use when it hangs)', 'รีเฟรช: โหลดหน้านี้จากเซิร์ฟเวอร์อีกครั้ง (ใช้เมื่อหน้าค้าง)')}" aria-label="${tr('Refresh', 'รีเฟรช')}">${icon('refresh', 18)}<span class="lbl">${tr('Refresh', 'รีเฟรช')}</span></button>
      <button id="theme" title="${tr('Night mode', 'โหมดกลางคืน')}" aria-label="${tr('Night mode', 'โหมดกลางคืน')}">${icon(dark() ? 'sun' : 'moon', 18)}</button>
      <button id="lang" title="${tr('Language', 'ภาษา')}">${icon('globe', 18)}<span class="lbl">${getLang() === 'th' ? 'EN' : 'ไทย'}</span></button>
      <div class="acct"><button id="acct" aria-haspopup="menu" aria-expanded="false" title="${esc(ctx.me.email)}">${icon('user', 18)}<span class="lbl acct-mail">${esc(ctx.nameOf(ctx.me.email))}</span>${icon('down', 14)}</button></div>
    </nav></header>
    <nav class="tabs" aria-label="${tr('Sections', 'เมนู')}"><div class="tabs-in">
      ${tab('#/dashboard', 'chart', tr('Dashboard', 'แดชบอร์ด'), route.view === 'dashboard')}
      ${tab('#/', 'grid', tr('Organizations', 'องค์กร'), route.view === 'list' || route.view === 'org')}
      ${tab('#/mine', 'user', tr('My projects', 'โครงการของฉัน'), route.view === 'mine')}
      ${tab('#/schedule', 'clock', tr('Pitch schedule', 'ตารางนำเสนอ'), route.view === 'schedule')}
      ${ctx.adminTab ? tab('#/admin', 'shield', tr('Admin console', 'คอนโซลผู้ดูแล'), route.view === 'admin' || route.view === 'plan') : ''}
      ${ctx.control ? tab('#/control', 'sliders', tr('Control', 'ควบคุม'), route.view === 'control') : ''}
      ${ctx.boot?.link ? `<a href="${esc(ctx.boot.link.url)}" target="_blank" rel="noopener">${icon('ext', 18)}<span>${esc(ctx.boot.link.label || tr('Schedule', 'ตารางเวลา'))}</span></a>` : ''}
      <span class="pill blue role">${esc(roleLabel)}</span>
    </div></nav></div>
    <main class="page wide" id="page">${skeleton()}</main>`;
}

function accountMenu(btn) {
  const box = btn.parentElement;
  if (box.querySelector('.menu')) { box.querySelector('.menu').remove(); btn.setAttribute('aria-expanded', 'false'); return; }
  const m = document.createElement('div');
  m.className = 'menu'; m.setAttribute('role', 'menu');
  m.innerHTML = `<div class="menu-who"><b>${esc(ctx.boot?.names?.[ctx.me.email] || ctx.user.displayName || '')}</b><span>${esc(ctx.me.email)}</span></div>
    <button role="menuitem" data-a="switch">${icon('user', 18)}${tr('Switch account', 'เปลี่ยนบัญชี')}</button>
    <button role="menuitem" data-a="out" class="danger">${icon('out', 18)}${tr('Sign out', 'ออกจากระบบ')}</button>`;
  box.append(m);
  btn.setAttribute('aria-expanded', 'true');
  m.onclick = async (e) => {
    const a = e.target.closest('[data-a]')?.dataset.a;
    if (!a) return;
    m.remove();
    if (!(await confirmLeave())) return;
    api.clearKept();
    await logOut();
    if (a === 'switch') signIn().catch(signInError);
  };
}
document.addEventListener('click', (e) => { if (!e.target.closest('.acct')) document.querySelector('.acct .menu')?.remove(); });

// Saves kept on this device (v2.9, api.save): say when one is sent or refused, and show the fresh data.
addEventListener('outbox', async (e) => {
  ['org', 'boot', 'dashboard', 'myProjects'].forEach((k) => api.forget(k));
  if (e.detail.ok) {
    toast(tr('A pending save was sent', 'ส่งการบันทึกที่รอไว้แล้ว'));
    if (!current?.isDirty?.()) render();
  } else await errorBox(e.detail.message, tr('A pending save couldn’t be sent', 'ส่งการบันทึกที่รอไว้ไม่สำเร็จ'));
});

const chromeSize = new ResizeObserver(([e]) => document.documentElement.style.setProperty('--chrome-h', `${Math.round(e.target.offsetHeight)}px`));

async function render() {
  const route = parse(location.hash);
  if ((route.view === 'admin' && !ctx.adminTab) || (route.view === 'control' && !ctx.control) || (route.view === 'plan' && !ctx.canCase)) { ctx.go('#/'); return; }
  root.innerHTML = shell(route);
  // Sticky parts of a page (the list's phase tabs) sit under the top bar: its height as --chrome-h (v2.11).
  chromeSize.disconnect();
  chromeSize.observe(document.querySelector('.chrome'));
  $('#lang').onclick = async () => { if (!(await confirmLeave())) return; setLang(getLang() === 'th' ? 'en' : 'th'); current = null; render(); };
  $('#acct').onclick = (e) => accountMenu(e.currentTarget);
  $('#theme').onclick = toggleTheme;
  $('#refresh').onclick = refresh;
  $('#regs').onclick = () => import('./regs.js').then((m) => m.toggle()); // Regulations sidebar (v2.17)
  // Start loading the admin console when the pointer reaches its tab.
  document.querySelector('a[href="#/admin"]')?.addEventListener('pointerenter', () => api.cached('admin').catch(() => {}), { once: true });
  const page = $('#page');
  try {
    current = await VIEWS[route.view]();
    await current.render(page, ctx, route);
  } catch (e) {
    console.error(e);
    // v2.27: a page open across a release mixes old and new code files ("does not provide an export named …"). One
    // reload a minute loads them all fresh; a second failure shows the error below.
    // Not while offline (v2.28): the reload would only show the browser's no-connection page.
    if (navigator.onLine && /export named|dynamically imported module|importing a module script failed/i.test(e?.message || '')
      && Date.now() - Number(sessionStorage.getItem('modReload') || 0) > 60e3) {
      sessionStorage.setItem('modReload', String(Date.now()));
      location.reload();
      return;
    }
    page.innerHTML = `<div class="empty">${icon('alert', 28)}<p>${esc(e.message || e)}</p><div class="table-actions"><button class="btn primary" data-refresh>${icon('refresh', 16)}${tr('Refresh', 'รีเฟรช')}</button><a class="btn" href="#/">${tr('Back to organizations', 'กลับไปที่รายชื่อองค์กร')}</a></div></div>`;
    $('[data-refresh]', page).onclick = refresh;
  }
}

// Refresh (v2.13, as in th-acc-standards): when the server hangs, drop every read this page holds, send any saves
// kept on this device, and load the page again. Unsaved edits are asked about first.
async function refresh() {
  if (!(await confirmLeave())) return;
  const b = $('#refresh');
  b?.classList.add('busy');
  api.forgetAll();
  api.flushOutbox();
  try { ctx.boot = await api.cached('boot'); ctx.me = ctx.boot.me; setTexts(ctx.boot.texts); setMaster(ctx.boot.master); } catch { /* the page shows the error */ }
  current = null;
  await render();
  toast(tr('Refreshed', 'รีเฟรชแล้ว'));
}

// Leaving a page (or tab, language, account) with unsaved edits: a window naming each unsaved project and its
// unsaved files, with Save and leave / Leave without saving / Stay. Every page with a Save (organization tabs, admin
// console, Control) offers Save and leave. Closing the tab, refreshing or typing a new URL (v2.13): the browser's
// own "Leave site?" prompt (its wording is fixed by the browser). Safari on iPad doesn't show it, so the pages also
// keep unsaved work on the device and offer to restore it.
addEventListener('beforeunload', (e) => { if (current?.isDirty?.()) { e.preventDefault(); e.returnValue = ''; } });
async function confirmLeave() {
  if (!current?.isDirty?.()) return true;
  const list = current.unsaved?.() || [];
  const canSave = !!current.canSaveAll?.();
  // Each line: code · name, then the files not saved yet ("RS-ART-12-P01 · Project — Budget form (Feedback).xlsx").
  const html = list.length
    ? `<p>${tr('These have unsaved changes:', 'รายการเหล่านี้มีการแก้ไขที่ยังไม่ได้บันทึก:')}</p>
      <ul class="unsaved">${list.map((p) => `<li><span class="code">${esc(p.code || p.ref)}</span><span>${esc(p.name || '—')}${p.files?.length
        ? `<small class="unsaved-files">${p.files.map((f) => esc(f)).join('<br>')}</small>` : ''}</span></li>`).join('')}</ul>`
    : `<p>${tr('Your unsaved changes will be lost.', 'การแก้ไขที่ยังไม่บันทึกจะหายไป')}</p>`;
  const buttons = [
    { v: 'leave', label: tr('Leave without saving', 'ออกโดยไม่บันทึก'), cls: 'danger' },
    { v: 'stay', label: tr('Stay', 'อยู่ต่อ'), cls: canSave ? '' : 'primary' },
  ];
  if (canSave) buttons.push({ v: 'save', label: tr('Save and leave', 'บันทึกแล้วออก'), cls: 'primary' });
  const v = await dialog(tr('Unsaved changes', 'มีการแก้ไขที่ยังไม่บันทึก'), html, buttons, { none: 'stay' });
  if (v === 'leave') { current.discard?.(); return true; }
  if (v !== 'save') return false;
  try { await current.saveAll(); return true; } catch (e) { await errorBox(e.message); return false; }
}

window.addEventListener('hashchange', async () => {
  if (location.hash === lastHash) return;
  // Switching tabs inside one organization keeps the view; it asks its own tab about unsaved changes.
  const a = parse(lastHash); const b = parse(location.hash);
  if (a.view === 'org' && b.view === 'org' && a.ref === b.ref && current?.switchTab) {
    if (!(await confirmLeave())) { history.replaceState(null, '', lastHash || '#/'); return; }
    lastHash = location.hash;
    current.switchTab(b.tab);
    return;
  }
  if (!(await confirmLeave())) { history.replaceState(null, '', lastHash || '#/'); return; }
  current?.leave?.(); // the view lets go of what it holds (the editor: who is editing)
  current = null;
  lastHash = location.hash;
  render();
});

const signInError = (e) => { if (e.code !== 'auth/popup-closed-by-user') toast(e.message, 'bad'); };

function card(inner) { root.innerHTML = `<div class="signin"><div class="card"><img src="icon.svg" alt="">${inner}</div></div>`; }

function signInScreen() {
  card(`<h1 class="grad" style="margin-top:18px">${TITLE}</h1>
    <p class="muted">${tr('Thammasat University Student Union. Sign in with your Google account to review budget pitches.', 'องค์การนักศึกษามหาวิทยาลัยธรรมศาสตร์ ลงชื่อเข้าใช้ด้วยบัญชี Google เพื่อตรวจการเสนองบประมาณ')}</p>
    <button class="btn primary lg" id="go" style="width:100%;margin-top:14px">${tr('Sign in with Google', 'ลงชื่อเข้าใช้ด้วย Google')}</button>
    <button class="btn plain" id="lang2" style="margin-top:12px">${getLang() === 'th' ? 'English' : 'ภาษาไทย'}</button>`);
  $('#go').onclick = () => signIn().catch(signInError);
  $('#lang2').onclick = () => { setLang(getLang() === 'th' ? 'en' : 'th'); signInScreen(); };
}

onUser(async (user) => {
  ctx.user = user;
  current = null;
  if (!user) { signInScreen(); return; }
  api.setWho(user.email);
  // Show this device's last copy at once; the fresh answer follows (views repaint from it).
  const kept = api.peek('boot');
  if (kept) { ctx.boot = kept; ctx.me = kept.me; setTexts(kept.texts); setMaster(kept.master); lastHash = location.hash; render(); }
  else root.innerHTML = `<div class="page">${skeleton()}</div>`;
  try {
    ctx.boot = await api.cached('boot');
    api.flushOutbox(); // saves kept on this device from an earlier visit
    const textsChanged = JSON.stringify(ctx.boot.texts || {}) !== JSON.stringify(kept?.texts || {});
    setTexts(ctx.boot.texts);
    const masterChanged = setMaster(ctx.boot.master); // the Sheet's master data (F4), or the built-in list
    const roleChanged = ctx.boot.me.role !== kept?.me.role || !!ctx.boot.me.control !== !!kept?.me.control || !!ctx.boot.me.log !== !!kept?.me.log || !!ctx.boot.me.case !== !!kept?.me.case;
    ctx.me = ctx.boot.me;
    // Same role: repaint only for new site text or master data, and never over unsaved edits.
    if (!roleChanged && (!(textsChanged || masterChanged) || current?.isDirty?.())) return;
  } catch (e) {
    api.clearKept();
    const none = e.code === 'NO_ACCESS';
    card(`<h2 style="margin-top:14px">${none ? tr('No access yet', 'ยังไม่มีสิทธิ์เข้าใช้') : tr('Couldn’t connect', 'เชื่อมต่อไม่ได้')}</h2>
      <p class="muted">${none ? tr('{email} is not on the user list. Ask an Admin to add you.', '{email} ยังไม่อยู่ในรายชื่อผู้ใช้ กรุณาขอให้ผู้ดูแลเพิ่มสิทธิ์', { email: esc(user.email) }) : esc(e.message)}</p>
      <div style="display:flex;gap:10px;justify-content:center;margin-top:14px"><button class="btn" id="retry">${tr('Try again', 'ลองใหม่')}</button><button class="btn danger" id="out">${tr('Sign out', 'ออกจากระบบ')}</button></div>`);
    $('#retry').onclick = () => location.reload();
    $('#out').onclick = () => logOut();
    return;
  }
  lastHash = location.hash;
  current = null;
  render();
});
