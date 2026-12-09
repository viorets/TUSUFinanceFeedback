// Carry on to Pitching (v2.21): a saved Pre-pitch file is copied into the Pitching slot of the same type
// (carryToPitching in Code.gs), to mark up further there. The Pre-pitch file stays as it is.
// - A project card: its .docx / PDF feedback file and the files of that type in its Documents. With more than one,
//   the person picks one. Into the card's Noted Word file / PDF.
// - The budget-form box: its saved feedback file when it is .xlsx / .xls. Into the organization's Correct Excel file.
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
export function carryBtns(d, ref, { can, on, here = 'prepitch' }) {
  if (!can || !on) return '';
  return (ref ? ['docx', 'pdf'] : ['xlsx']).filter((k) => carryFiles(d, ref, k).length).map((k) => `<button type="button" class="btn carry" data-carry-kind="${k}"
    title="${esc(tr('Copy the Pre-pitch {kind} into Pitching, where it can be marked up further. The Pre-pitch file stays as it is.', 'คัดลอก {kind} จากขั้นก่อนการนำเสนอไปยังขั้นนำเสนอ เพื่อแก้ไขต่อที่นั่น ไฟล์เดิมยังอยู่เหมือนเดิม', { kind: LABEL[k] }))}">${FACE}${here === 'pitching'
    ? tr('From Pre-pitch: {kind}', 'จากขั้นก่อนการนำเสนอ: {kind}', { kind: LABEL[k] }) : tr('Carry {kind} to Pitching', 'ส่ง {kind} ต่อไปขั้นนำเสนอ', { kind: LABEL[k] })}</button>`).join('');
}

// Picks the file (a window with one choice each when there are several), asks before replacing the Pitching file,
// then copies it. d is changed in place (pitch / orgPitch); returns the server's answer, or null when cancelled.
export async function carry(d, { ref, org, kind }) {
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
