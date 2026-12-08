// Rename (v2.21): the "T" button on a file chip (Pre-pitch and Pitching, staff who can edit). The name is typed without
// its extension, which stays. The server (renameFile) renames the file in Drive and in every saved card of the
// organization that lists it; a file not saved in a card yet keeps the new name until its card's Save.
// The page that shows the chips gives renameHook() its data (saved copy and working copies) and its persist step.
import { tr } from './i18n.js';
import { esc, dialog, errorBox, toast, busy } from './ui.js';
import { call, forget } from './api.js';

let hook = { roots: () => [], after: () => {} };
export const renameHook = (roots, after = () => {}) => { hook = { roots, after }; };

// A "T" (text) face: the pencil is the Edit button's.
const FACE = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 7V5h14v2M12 5v14M9 19h6"/></svg>';
export const renameBtn = (f) => (f?.id ? `<button type="button" class="icon-btn" data-rename="${esc(f.id)}" data-name="${esc(f.name || '')}" title="${esc(tr('Rename', 'เปลี่ยนชื่อ'))}" aria-label="${esc(tr('Rename {file}', 'เปลี่ยนชื่อ {file}', { file: f.name || '' }))}">${FACE}</button>` : '');

const orgOf = () => decodeURIComponent((location.hash.match(/^#\/org\/([^/?#]+)/) || [])[1] || '');
// Every { id, name } object with this id, anywhere in the page's data, takes the new name.
function setName(o, id, name, seen = new Set()) {
  if (!o || typeof o !== 'object' || seen.has(o)) return;
  seen.add(o);
  if (o.id === id && 'name' in o) o.name = name;
  Object.values(o).forEach((v) => setName(v, id, name, seen));
}

document.addEventListener('click', async (e) => {
  const b = e.target.closest('[data-rename]'); if (!b) return;
  e.preventDefault(); e.stopPropagation();
  const id = b.dataset.rename; const old = b.dataset.name || '';
  const ext = (old.match(/\.[a-z0-9]+$/i) || [''])[0];
  let value = ext ? old.slice(0, -ext.length) : old;
  const html = `<label class="field rename-field">${tr('File name', 'ชื่อไฟล์')}
    <span class="rename-row"><input type="text" id="rn-name" maxlength="170" value="${esc(value)}" autocomplete="off"><span class="muted">${esc(ext)}</span></span></label>`;
  const asked = dialog(tr('Rename file', 'เปลี่ยนชื่อไฟล์'), html, [{ label: tr('Cancel', 'ยกเลิก'), v: null, cls: 'plain' }, { label: tr('Rename', 'เปลี่ยนชื่อ'), v: 'ok', cls: 'primary' }]);
  const input = document.getElementById('rn-name');
  if (input) {
    input.focus(); input.select();
    input.oninput = () => { value = input.value; };
    input.onkeydown = (k) => { if (k.key === 'Enter') { k.preventDefault(); input.closest('.modal')?.querySelector('.actions .btn:last-child')?.click(); } };
  }
  if ((await asked) !== 'ok') return;
  if (!value.trim()) return errorBox(tr('Type a file name.', 'กรุณาพิมพ์ชื่อไฟล์'));
  if (`${value.trim()}${ext}` === old) return;
  try {
    const out = await busy(tr('Renaming…', 'กำลังเปลี่ยนชื่อ…'), () => call('renameFile', { org: orgOf(), id, name: value.trim() }));
    hook.roots().forEach((r) => setName(r, id, out.name));
    document.querySelectorAll(`[data-rename="${CSS.escape(id)}"]`).forEach((btn) => {
      btn.dataset.name = out.name;
      const a = btn.closest('.fchip')?.querySelector('a[data-title]');
      if (a) { a.textContent = out.name; a.dataset.title = out.name; }
    });
    forget('org'); forget('dashboard');
    hook.after();
    toast(tr('Renamed', 'เปลี่ยนชื่อแล้ว'));
  } catch (err) {
    await errorBox(err.message, tr('Couldn’t rename', 'เปลี่ยนชื่อไม่สำเร็จ'));
  }
});
