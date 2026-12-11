// Carry on to Pitching (v2.21): a saved Pre-pitch file is copied into the Pitching slot of the same type
// (carryToPitching in Code.gs), to mark up further there. The Pre-pitch file stays as it is.
// - A project card: its .docx / PDF feedback file and the files of that type in its Documents. With more than one,
//   the person picks one. Into the card's Noted Word file / PDF.
// - The budget-form box: its saved feedback file when it is .xlsx / .xls. Into the organization's Correct Excel file.
// - v2.22, a project card's note (kind 'notes'): sections 1 / 2 into the Pitching Summary's sections 1 / 2, appended
//   or replacing (asked when Pitching already has text); carryNotesToPitching in Code.gs. The budget-form box's note
//   (one section) goes into the Correct Excel box's note the same way.
// Shown on Pre-pitch (each card and the box) and on Pitching (each card, next to Project PDF / .docx).
import { tr } from './i18n.js';
import { esc, dialog, busy } from './ui.js';
import { call, forget } from './api.js';

const KIND = { docx: /\.docx?$/i, pdf: /\.pdf$/i, xlsx: /\.xlsx?$/i };
const LABEL = { docx: '.docx', pdf: 'PDF', xlsx: '.xlsx' };
// An arrow into a tray: "into the next phase".
const FACE = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 14v5a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-5M3 7h11M10 3l4 4-4 4"/></svg>';

// The saved files a button can carry: ref = a project card, null = the budget-form box (the server checks the same).
export function carryFiles(d, ref, kind) {
  if (!ref) { const f = d.orgPre?.file; return kind === 'xlsx' && f?.id && KIND.xlsx.test(f.name) && !d.orgPre?.pending ? [f] : []; }
  const s = d.pre?.[ref]; if (!s || s.pending) return [];
  const own = kind === 'pdf' ? s.pdfFile : s.docxFile;
  const list = [own, ...(s.docs || [])].filter((f) => f?.id && KIND[kind].test(f.name || ''));
  return list.filter((f, i) => list.findIndex((x) => x.id === f.id) === i);
}
// The file the Pitching slot holds now (it would be replaced).
const pitchFile = (d, ref, kind) => (ref ? (d.pitch?.[ref]?.noted || []).filter((f) => KIND[kind].test(f.name)).pop() || null : d.orgPitch?.file || null);

// The buttons (data-carry-kind); none when the person can't edit or Pitching is switched off. here = 'pitching': the
// label reads "From Pre-pitch: .docx" (on the Pitching card itself).
const text = (v) => String(v || '').trim();
const hasNotes = (d, ref) => (ref ? !d.pre?.[ref]?.pending && !!(text(d.pre?.[ref]?.note) || text(d.pre?.[ref]?.disc))
  : !d.orgPre?.pending && !!text(d.orgPre?.note));
export function carryBtns(d, ref, { can, on, here = 'prepitch' }) {
  if (!can || !on) return '';
  const notes = hasNotes(d, ref) ? `<button type="button" class="btn carry" data-carry-kind="notes"
    title="${esc(ref ? tr('Copy the saved Pre-pitch note (1. and 2.) into the Pitching Summary. The Pre-pitch note stays as it is.', 'คัดลอกบันทึกที่บันทึกไว้ในขั้นก่อนการนำเสนอ (ข้อ 1. และ 2.) ไปยังสรุปในขั้นนำเสนอ บันทึกเดิมยังอยู่เหมือนเดิม')
    : tr('Copy the saved budget-form note into the Correct Excel note. The Pre-pitch note stays as it is.', 'คัดลอกบันทึกแบบฟอร์มงบประมาณที่บันทึกไว้ไปยังบันทึกไฟล์ Excel ฉบับแก้ไข บันทึกเดิมยังอยู่เหมือนเดิม'))}">${FACE}${here === 'pitching'
    ? tr('From Pre-pitch: notes', 'จากขั้นก่อนการนำเสนอ: บันทึก') : tr('Carry notes to Pitching', 'ส่งบันทึกต่อไปขั้นนำเสนอ')}</button>` : '';
  return notes + (ref ? ['docx', 'pdf'] : ['xlsx']).filter((k) => carryFiles(d, ref, k).length).map((k) => `<button type="button" class="btn carry" data-carry-kind="${k}"
    title="${esc(tr('Copy the Pre-pitch {kind} into Pitching, where it can be marked up further. The Pre-pitch file stays as it is.', 'คัดลอก {kind} จากขั้นก่อนการนำเสนอไปยังขั้นนำเสนอ เพื่อแก้ไขต่อที่นั่น ไฟล์เดิมยังอยู่เหมือนเดิม', { kind: LABEL[k] }))}">${FACE}${here === 'pitching'
    ? tr('From Pre-pitch: {kind}', 'จากขั้นก่อนการนำเสนอ: {kind}', { kind: LABEL[k] }) : tr('Carry {kind} to Pitching', 'ส่ง {kind} ต่อไปขั้นนำเสนอ', { kind: LABEL[k] })}</button>`).join('');
}

// Picks the file (a window with one choice each when there are several), asks before replacing the Pitching file,
// then copies it. d is changed in place (pitch / orgPitch); returns the server's answer, or null when cancelled.
export async function carry(d, { ref, org, kind }) {
  if (kind === 'notes') return carryNotes(d, ref, org);
  const files = carryFiles(d, ref, kind); if (!files.length) return null;
  let src = files[0];
  if (files.length > 1) {
    let pick = files.length - 1; // the newest by default, as before
    const asked = dialog(tr('Which file to carry to Pitching?', 'เลือกไฟล์ที่จะส่งต่อไปขั้นนำเสนอ'),
      `<p class="muted">${esc(tr('This project has {n} {kind} files on Pre-pitch. Pick one.', 'โครงการนี้มีไฟล์ {kind} ในขั้นก่อนการนำเสนอ {n} ไฟล์ เลือกหนึ่งไฟล์', { n: files.length, kind: LABEL[kind] }))}</p>
      <div class="carry-pick" role="radiogroup">${files.map((f, i) => `<label class="check"><input type="radio" name="carry-pick" value="${i}" ${i === pick ? 'checked' : ''}>${esc(f.name)}</label>`).join('')}</div>`,
      [{ label: tr('Cancel', 'ยกเลิก'), v: false, cls: 'plain' }, { label: tr('Carry', 'ส่งต่อ'), cls: 'primary', v: true }], { none: false });
    document.querySelectorAll('input[name="carry-pick"]').forEach((r) => { r.onchange = () => { pick = Number(r.value); }; });
    if (!(await asked)) return null;
    src = files[pick];
  }
  const cur = pitchFile(d, ref, kind);
  if (cur) {
    const ok = await dialog(tr('Replace the Pitching file?', 'แทนที่ไฟล์ในขั้นนำเสนอ?'),
      `<p>${esc(tr('Pitching already has {old}. Replace it with {file}? The old file stays in Drive.', 'ขั้นนำเสนอมีไฟล์ {old} อยู่แล้ว แทนที่ด้วย {file} หรือไม่ ไฟล์เดิมยังอยู่ใน Drive', { old: cur.name, file: src.name }))}</p>`,
      [{ label: tr('Cancel', 'ยกเลิก'), v: false, cls: 'plain' }, { label: tr('Replace', 'แทนที่'), cls: 'primary', v: true }], { none: false });
    if (!ok) return null;
  }
  const out = await busy(tr('Carrying {file} to Pitching…', 'กำลังส่ง {file} ไปขั้นนำเสนอ…', { file: src.name }),
    () => call('carryToPitching', ref ? { kind, ref, src: src.id } : { kind, org, src: src.id }));
  if (out.pitch && ref) { d.pitch = d.pitch || {}; d.pitch[ref] = out.pitch; }
  if (out.orgPitch) d.orgPitch = out.orgPitch;
  forget('dashboard');
  return out;
}

// Carry notes (v2.22): straight away when the Pitching Summary is empty, else Append / Replace / Cancel.
async function carryNotes(d, ref, org) {
  if (!hasNotes(d, ref)) return null;
  if (!ref) return carryBoxNote(d, org);
  const cur = d.pitch?.[ref];
  let mode = 'replace';
  if (text(cur?.summary) || text(cur?.disc)) {
    mode = await dialog(tr('Pitching already has a Summary', 'ขั้นนำเสนอมีสรุปอยู่แล้ว'),
      `<p>${esc(tr('Add the Pre-pitch note after it, or replace it? Each section goes into the same section (1. into 1., 2. into 2.); an empty Pre-pitch section changes nothing.', 'เพิ่มบันทึกจากขั้นก่อนการนำเสนอต่อท้าย หรือแทนที่? แต่ละข้อจะไปอยู่ในข้อเดียวกัน (1. ไป 1. และ 2. ไป 2.) ข้อที่ว่างในขั้นก่อนการนำเสนอจะไม่เปลี่ยนอะไร'))}</p>`,
      [{ label: tr('Cancel', 'ยกเลิก'), v: '', cls: 'plain' }, { label: tr('Replace', 'แทนที่'), v: 'replace' }, { label: tr('Append', 'เพิ่มต่อท้าย'), cls: 'primary', v: 'append' }], { none: false });
    if (!mode) return null;
  }
  const out = await busy(tr('Carrying notes to Pitching…', 'กำลังส่งบันทึกไปขั้นนำเสนอ…'), () => call('carryNotesToPitching', { ref, org, mode }));
  d.pitch = d.pitch || {}; d.pitch[ref] = out.pitch;
  forget('dashboard'); forget('boot');
  return { ...out, slot: `notes:${ref}`, prev: cur || null }; // prev: the Summary before, for the open card's "unsaved edits" check
}

// The budget-form note into the Correct Excel note (v2.22): one section, same Append / Replace question.
async function carryBoxNote(d, org) {
  const cur = d.orgPitch;
  let mode = 'replace';
  if (text(cur?.note)) {
    mode = await dialog(tr('The Correct Excel file already has a note', 'ไฟล์ Excel ฉบับแก้ไขมีบันทึกอยู่แล้ว'),
      `<p>${esc(tr('Add the budget-form note after it, or replace it?', 'เพิ่มบันทึกแบบฟอร์มงบประมาณต่อท้าย หรือแทนที่?'))}</p>`,
      [{ label: tr('Cancel', 'ยกเลิก'), v: '', cls: 'plain' }, { label: tr('Replace', 'แทนที่'), v: 'replace' }, { label: tr('Append', 'เพิ่มต่อท้าย'), cls: 'primary', v: 'append' }], { none: false });
    if (!mode) return null;
  }
  const out = await busy(tr('Carrying notes to Pitching…', 'กำลังส่งบันทึกไปขั้นนำเสนอ…'), () => call('carryNotesToPitching', { org, mode }));
  d.orgPitch = out.orgPitch;
  forget('dashboard'); forget('boot');
  return { ...out, slot: 'xlnotes', prev: cur || null };
}
