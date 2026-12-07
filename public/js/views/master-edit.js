// Control → Master data (F4, v2.20): campuses, categories and organizations, kept in the Feedback Sheet's MasterData
// tab. While the tab is empty the site uses its built-in list (masterdata.js, copied from the pitching site); the
// first Save copies that list into the Sheet. Codes cannot change once saved (projects and feedback are filed under
// them): to stop using one, untick Active. New rows can be removed before they are saved. Code.gs checks every save
// again (codes, repeats, names, type, campus and category on the lists), refuses it when someone else saved after
// this page loaded (base) or when a saved code is missing, and reads the rows back after writing.
import { tr } from '../i18n.js';
import { $, esc, icon, toast, errorBox, saving } from '../ui.js';
import { call, forget, remember } from '../api.js';
import { MASTER_VERSION } from '../masterdata.js';
import { BUILT_IN, setMaster } from '../master.js';

const KINDS = [
  ['orgs', () => tr('Organizations', 'องค์กร')],
  ['campuses', () => tr('Campuses', 'วิทยาเขต')],
  ['categories', () => tr('Categories', 'ประเภท')],
];
const TYPES = ['CLUB', 'IND', 'OTH'];
const CODE = { campuses: /^[A-Z]{2}$/, categories: /^[A-Z]{3}$/, orgs: /^[A-Z]{2}-[A-Z]{3}-\d{2,}$/ };
const CODE_HINT = { campuses: 'RS', categories: 'ART', orgs: 'RS-ART-12' };

// One row as it is saved: campuses and categories have no type, campus or category.
const row = (k, o) => {
  const r = { code: String(o.code || '').trim().toUpperCase(), en: String(o.en || '').trim(), th: String(o.th || '').trim(), active: o.active !== false };
  if (k === 'orgs') Object.assign(r, { type: String(o.type || '').toUpperCase(), campus: String(o.campus || '').toUpperCase(), category: String(o.category || '').toUpperCase() });
  return r;
};
const lists = (m) => Object.fromEntries(KINDS.map(([k]) => [k, (m?.[k] || []).map((o) => row(k, o))]));

let st = null; // { m: lists being edited, saved: JSON, savedRows: Map kind:code → JSON, fresh: WeakSet of unsaved rows, kind, q, inSheet }
export const masterDirty = () => !!st && JSON.stringify(st.m) !== st.saved;
export const saveMaster = () => st.save();

/** Lines that would stop a save (the same checks as Code.gs). */
function problems(m) {
  const out = [];
  for (const [k, name] of KINDS) {
    if (!m[k].length) out.push(tr('{list}: the list is empty', '{list}: รายการว่าง', { list: name() }));
    const seen = new Set();
    for (const o of m[k]) {
      if (!CODE[k].test(o.code)) out.push(tr('Code {c} should look like {e}', 'รหัส {c} ควรมีรูปแบบเช่น {e}', { c: o.code || '(—)', e: CODE_HINT[k] }));
      else if (seen.has(o.code)) out.push(tr('Code {c} is used twice', 'รหัส {c} ซ้ำกัน', { c: o.code }));
      seen.add(o.code);
      if (!o.en && !o.th) out.push(tr('{c}: name missing', '{c}: ไม่มีชื่อ', { c: o.code || '(—)' }));
      if (/[<>]/.test(o.en + o.th)) out.push(tr('{c}: names cannot contain < or >', '{c}: ชื่อมี < หรือ > ไม่ได้', { c: o.code }));
      if (k === 'orgs') {
        if (!TYPES.includes(o.type)) out.push(tr('{c}: choose a type', '{c}: เลือกชนิด', { c: o.code }));
        if (!m.campuses.some((x) => x.code === o.campus)) out.push(tr('{c}: campus {v} is not on the campus list', '{c}: วิทยาเขต {v} ไม่อยู่ในรายการวิทยาเขต', { c: o.code, v: o.campus || '(—)' }));
        if (!m.categories.some((x) => x.code === o.category)) out.push(tr('{c}: category {v} is not on the category list', '{c}: ประเภท {v} ไม่อยู่ในรายการประเภท', { c: o.code, v: o.category || '(—)' }));
      }
    }
  }
  return out;
}

export function mountMaster(box, ctx) {
  const start = (m, inSheet) => {
    const kind = st?.kind || 'orgs'; const q = st?.q || '';
    st = { m: lists(m), fresh: new WeakSet(), kind, q, inSheet, base: inSheet ? m.at || '' : '', save: st?.save }; // base: the save the edits start from
    st.saved = JSON.stringify(st.m);
    st.savedRows = new Map(KINDS.flatMap(([k]) => st.m[k].map((o) => [`${k}:${o.code}`, JSON.stringify(o)])));
  };
  start(ctx.boot?.master || BUILT_IN, !!ctx.boot?.master);

  box.innerHTML = `<p class="muted small" id="mdNote"></p>
    <nav class="seg-tabs text-tabs" id="mdTabs" aria-label="${esc(tr('Master data list', 'รายการข้อมูลหลัก'))}"></nav>
    <div class="toolbar"><input type="search" id="mdQ" placeholder="${esc(tr('Search code or name', 'ค้นหารหัสหรือชื่อ'))}">
      <button class="btn" id="mdAdd">${icon('plus', 16)}${tr('Add a row', 'เพิ่มแถว')}</button></div>
    <div id="mdMissing"></div>
    <div class="group scroll-x"><table class="grid-table master"><thead id="mdHead"></thead><tbody id="mdBody"></tbody></table>
      <div class="table-actions"><span class="grow muted small">${tr('Codes can’t change once saved, because projects and feedback are filed under them. To stop using one, untick Active.', 'รหัสที่บันทึกแล้วแก้ไม่ได้ เพราะโครงการและความเห็นถูกเก็บไว้ตามรหัส หากเลิกใช้ ให้เอาเครื่องหมายที่ ใช้งาน ออก')}</span>
      <button class="btn primary" id="mdSave">${tr('Save master data', 'บันทึกข้อมูลหลัก')}</button></div></div>`;

  const isChanged = (k, o) => st.fresh.has(o) || st.savedRows.get(`${k}:${o.code}`) !== JSON.stringify(o);
  const opts = (vals, cur) => [...new Set([...vals, cur].filter(Boolean))].map((v) => `<option ${v === cur ? 'selected' : ''}>${esc(v)}</option>`).join('');

  const paint = () => {
    const k = st.kind; const m = st.m;
    $('#mdNote', box).textContent = st.inSheet
      ? tr('In use: the Sheet’s list ({n} organizations), last saved {at} by {by}.', 'ที่ใช้อยู่: รายการใน Sheet ({n} องค์กร) บันทึกล่าสุด {at} โดย {by}', { n: m.orgs.length, at: (ctx.boot?.master?.at || '').replace('T', ' ').slice(0, 16) || '—', by: ctx.boot?.master?.by || '—' })
      : tr('The Sheet has no master data yet, so the site uses its built-in list (version {v}). Save once to copy it into the Sheet, then edit it here.', 'ใน Sheet ยังไม่มีข้อมูลหลัก เว็บไซต์จึงใช้รายการในตัว (รุ่น {v}) กดบันทึกหนึ่งครั้งเพื่อคัดลอกลง Sheet แล้วแก้ไขที่นี่', { v: MASTER_VERSION });
    $('#mdTabs', box).innerHTML = KINDS.map(([kk, name]) => `<a href="#" data-kind="${kk}" class="${kk === k ? 'on' : ''}">${esc(name())} <span class="small">${m[kk].length}</span></a>`).join('');
    // Codes in the built-in list (a newer copy from the pitching site) that the Sheet's list lacks.
    const missing = st.inSheet ? KINDS.flatMap(([kk]) => BUILT_IN[kk].filter((b) => !m[kk].some((o) => o.code === b.code)).map((b) => [kk, b])) : [];
    $('#mdMissing', box).innerHTML = missing.length ? `<div class="md-missing"><span class="grow">${tr('{n} codes in the built-in list are not in the Sheet: {codes}', 'มี {n} รหัสในรายการในตัวที่ไม่อยู่ใน Sheet: {codes}', { n: missing.length, codes: esc(missing.slice(0, 12).map(([, b]) => b.code).join(', ')) + (missing.length > 12 ? ' …' : '') })}</span>
      <button class="btn" id="mdAddMissing">${tr('Add them', 'เพิ่มรหัสเหล่านี้')}</button></div>` : '';
    const btn = $('#mdAddMissing', box);
    if (btn) btn.onclick = () => { missing.forEach(([kk, b]) => { const o = row(kk, b); st.fresh.add(o); st.m[kk].push(o); }); paint(); };

    const org = k === 'orgs';
    $('#mdHead', box).innerHTML = `<tr><th>${tr('Code', 'รหัส')}</th><th>English</th><th>ไทย</th>${org ? `<th>${tr('Type', 'ชนิด')}</th><th>${tr('Campus', 'วิทยาเขต')}</th><th>${tr('Category', 'ประเภท')}</th>` : ''}<th>${tr('Active', 'ใช้งาน')}</th><th></th></tr>`;
    const q = st.q.toLowerCase();
    const shown = m[k].map((o, i) => [o, i]).filter(([o]) => !q || `${o.code} ${o.en} ${o.th}`.toLowerCase().includes(q));
    const camps = m.campuses.map((x) => x.code); const cats = m.categories.map((x) => x.code);
    $('#mdBody', box).innerHTML = shown.map(([o, i]) => {
      const fresh = st.fresh.has(o);
      return `<tr data-i="${i}" class="${isChanged(k, o) ? 'changed' : ''} ${o.active ? '' : 'off'}">
      <td>${fresh ? `<input type="text" data-f="code" class="mono" value="${esc(o.code)}" maxlength="14" placeholder="${CODE_HINT[k]}" aria-label="${esc(tr('Code', 'รหัส'))}">` : `<span class="mono">${esc(o.code)}</span>`}</td>
      <td><input type="text" data-f="en" value="${esc(o.en)}" maxlength="300" aria-label="English"></td>
      <td><input type="text" data-f="th" value="${esc(o.th)}" maxlength="300" aria-label="ไทย"></td>
      ${org ? `<td><select data-f="type" aria-label="${esc(tr('Type', 'ชนิด'))}">${opts(TYPES, o.type)}</select></td>
      <td><select data-f="campus" aria-label="${esc(tr('Campus', 'วิทยาเขต'))}">${opts(camps, o.campus)}</select></td>
      <td><select data-f="category" aria-label="${esc(tr('Category', 'ประเภท'))}">${opts(cats, o.category)}</select></td>` : ''}
      <td><label class="check"><input type="checkbox" data-f="active" ${o.active ? 'checked' : ''}>${tr('Active', 'ใช้งาน')}</label></td>
      <td>${fresh ? `<button class="icon-btn" data-remove title="${esc(tr('Remove this new row', 'ลบแถวใหม่นี้'))}">${icon('x', 16)}</button>` : ''}</td></tr>`;
    }).join('') || `<tr><td colspan="8" class="muted">${tr('No rows match', 'ไม่มีแถวที่ตรงกัน')}</td></tr>`;
  };

  $('#mdTabs', box).onclick = (e) => { const a = e.target.closest('[data-kind]'); if (!a) return; e.preventDefault(); st.kind = a.dataset.kind; paint(); };
  $('#mdQ', box).oninput = (e) => { st.q = e.target.value.trim(); paint(); };
  $('#mdAdd', box).onclick = () => {
    const k = st.kind;
    const o = row(k, k === 'orgs' ? { type: 'CLUB', campus: st.m.campuses[0]?.code, category: st.m.categories[0]?.code } : {});
    st.fresh.add(o); st.m[k].unshift(o);
    st.q = ''; $('#mdQ', box).value = '';
    paint();
    $('#mdBody [data-f="code"]', box)?.focus();
  };
  const body = $('#mdBody', box);
  const edit = (e) => {
    const f = e.target.dataset.f; const tr_ = e.target.closest('[data-i]'); if (!f || !tr_) return;
    const o = st.m[st.kind][+tr_.dataset.i];
    if (f === 'active') o.active = e.target.checked;
    else if (f === 'code') { o.code = e.target.value.trim().toUpperCase(); }
    else o[f] = e.target.value.trim();
    tr_.classList.toggle('changed', isChanged(st.kind, o));
    tr_.classList.toggle('off', !o.active);
  };
  body.oninput = edit; body.onchange = edit;
  body.onclick = (e) => {
    const b = e.target.closest('[data-remove]'); if (!b) return;
    const list = st.m[st.kind]; list.splice(+b.closest('[data-i]').dataset.i, 1);
    paint();
  };

  st.save = async () => {
    const bad = problems(st.m);
    if (bad.length) throw new Error(bad.slice(0, 10).join(' · ') + (bad.length > 10 ? ' …' : ''));
    const out = await saving(() => call('saveMasterData', { master: st.m, base: st.base }));
    setMaster(out.master);
    if (ctx.boot) { ctx.boot.master = out.master; remember('boot', {}, ctx.boot); }
    forget('boot');
    start(out.master || BUILT_IN, !!out.master);
    paint();
  };
  $('#mdSave', box).onclick = async (e) => {
    const bad = problems(st.m);
    if (bad.length) { await errorBox(bad.slice(0, 20).join(' · ') + (bad.length > 20 ? ' …' : ''), tr('Can’t save yet', 'ยังบันทึกไม่ได้')); return; }
    e.target.disabled = true;
    try {
      await st.save();
      toast(tr('Master data saved — it shows for everyone on their next page load', 'บันทึกข้อมูลหลักแล้ว — ทุกคนจะเห็นเมื่อโหลดหน้าใหม่'));
    } catch (err) {
      await errorBox(err.message);
    }
    e.target.disabled = false;
  };
  paint();
}
