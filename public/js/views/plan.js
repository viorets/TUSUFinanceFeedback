// Budget plan (ร่างแผนงบประมาณ): fills the tagged Word template with the approved budgets. Steps: template and ceiling,
// checks (three sources per organization), review copy, sign-off by two people, clean copy, then checking or updating a
// file edited in Word. Admins, Chiefs and Data team staff (the server checks too). Sums and rules: plan-data.js; the
// Word file: plan-docx.js. Nothing from here is kept on the device.
import { tr } from '../i18n.js';
import { $, $$, esc, icon, toast, dateTimeFmt, parseMoney, liveMoney, moneyBox, errorBox, confirmBox, busy, saving, dialog, download } from '../ui.js';
import { ORGS } from '../masterdata.js';
import { call, toBase64 } from '../api.js';
import { COUNCIL } from '../council.js';
import { jszip, xlsx } from '../markup/libs.js';
import { buildPlan, requiredTags, compare, excelTotal, checkLabels, fmt, CAMPUS } from '../plan-data.js';
import { fillPlan, readPlan, updatePlan } from '../plan-docx.js';

const ROUND1 = Math.round(Object.values(COUNCIL).reduce((t, n) => t + n, 0) * 100);
const MAX = 12 * 1048576; // MAX_BYTES in Code.gs
const CAMPUS_NAME = { CT: () => tr('Center', 'ส่วนกลาง'), TP: () => tr('Thaprachan', 'ท่าพระจันทร์'), RS: () => tr('Rangsit', 'รังสิต'), LP: () => tr('Lampang', 'ลำปาง'), PY: () => tr('Pattaya', 'พัทยา') };
const CHECKS = {
  open: () => tr('The case is still open', 'เคสยังไม่ปิด'),
  group: (c) => tr('{name}: no group of the plan fits. Set its campus and category in Control → Master data.', '{name}: ไม่เข้ากลุ่มใดในแผน กรุณาตั้งศูนย์และหมวดหมู่ใน ควบคุม → ข้อมูลหลัก', { name: c.name }),
  budget: (c) => tr('{name}: no final approved budget', '{name}: ยังไม่มีงบประมาณอนุมัติขั้นสุดท้าย', { name: c.name }),
  ceiling: () => tr('The year ceiling is empty (step 1)', 'ยังไม่ได้ระบุวงเงินทั้งปี (ขั้นที่ 1)'),
  over: (c) => tr('Round 1 (approved by the Council) and this round together are over the year ceiling by {by} baht', 'งบรอบที่ 1 (สภาอนุมัติ) รวมกับรอบนี้ เกินวงเงินทั้งปี {by} บาท', { by: c.by }),
  kind: (c) => tr('{name}: the name and the group (club or independent) do not match', '{name}: ชื่อกับกลุ่ม (ชุมนุมหรือกลุ่มอิสระ) ไม่ตรงกัน', { name: c.name }),
  moved: (c) => tr('{name}: listed under {group}, not under the category in its RefCode', '{name}: อยู่ในกลุ่ม {group} ไม่ตรงกับหมวดในรหัส', { name: c.name, group: c.group }),
  empty: () => tr('No project, so it is not in the plan', 'ไม่มีโครงการ จึงไม่อยู่ในแผน'),
  excelDecision: () => tr('The Excel decision on Re-submission is not Approved', 'ผลพิจารณาไฟล์ Excel ในการส่งแก้ไขยังไม่เป็น "อนุมัติ"'),
  zero: (c) => tr('{name}: 0 baht, listed as "ไม่ตั้งงบประมาณ"', '{name}: 0 บาท แสดงเป็น "ไม่ตั้งงบประมาณ"', { name: c.name }),
  notAgain: () => tr('Not in the re-submission', 'ไม่มีในการส่งแก้ไข'),
  noList: () => tr('No project: the chapter says so in one line', 'ไม่มีโครงการ: หมวดนี้จะแสดงเป็นข้อความหนึ่งบรรทัด'),
};
const PROBLEMS = {
  unknown: () => tr('Tag not known', 'ไม่รู้จักป้ายกำกับ'), missing: () => tr('Tag missing from the template', 'ไม่มีป้ายกำกับนี้ในแม่แบบ'),
  broken: () => tr('Damaged tag near', 'ป้ายกำกับเสียหายบริเวณ'), rows: () => tr('This list needs one table with 3 sample rows, each with {{name}} and {{amount}}', 'รายการนี้ต้องเป็นตารางเดียวที่มีแถวตัวอย่าง 3 แถว แต่ละแถวมี {{name}} และ {{amount}}'),
  outside: () => tr('Tags work only in the body, not in', 'ป้ายกำกับใช้ได้เฉพาะในเนื้อหา ไม่ใช่ใน'), mismatch: () => tr('Written amount does not match', 'จำนวนเงินที่เขียนไม่ตรงกัน'),
};
const WHY = { again: () => tr('re-submitted budget differs', 'งบที่ส่งแก้ไขต่างกัน'), excel: () => tr('Correct Excel differs', 'ไฟล์ Excel ฉบับแก้ไขต่างกัน'), noExcel: () => tr('Correct Excel missing or not on our form: check by hand', 'ไม่มีไฟล์ Excel ฉบับแก้ไขหรือไม่ใช่แบบฟอร์มของเรา: ตรวจด้วยตนเอง') };

let S = null; // { d: planData, plan, excel: ref → total | null (unset before the comparison), notes: ref → reason, checked }

const bytesOf = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
const stamp = () => { const d = new Date(Date.now() + 7 * 36e5).toISOString(); return `${d.slice(0, 10)}_${d.slice(11, 16).replace(':', '')}`; }; // Thai time
const problemBox = (list) => dialog(tr('The template cannot be used', 'ใช้แม่แบบนี้ไม่ได้'), `<ul class="unsaved">${list.slice(0, 20).map((p) => `<li><span>${esc((PROBLEMS[p.code] || (() => p.code))())}: <b class="mono">${esc(p.tag)}</b></span></li>`).join('')}</ul>${list.length > 20 ? `<p class="muted">+${list.length - 20}</p>` : ''}`, [{ v: true, label: tr('OK', 'ตกลง'), cls: 'primary' }]);

function use(d) { // a fresh planData answer; what was typed and read stays while the figures are the same
  const same = S?.d.fingerprint === d.fingerprint;
  // An empty MasterData tab: the site's built-in list, as everywhere else on the site.
  d.orgs = d.orgs.map((o) => { const m = o.category ? null : ORGS.find((x) => x.code === o.ref); return m ? { ...o, name: m.th, category: m.category } : o; });
  S = { d, plan: buildPlan(d, ROUND1), excel: same ? S.excel : null, notes: { ...(d.sign.prepared?.details.notes || {}), ...(S?.notes || {}) }, checked: null };
}

export async function render(page, ctx) {
  S = null;
  use(await call('planData', {}, { wait: 30e3 }));
  draw(page, ctx);
}

function draw(page, ctx) {
  const { d, plan, excel } = S;
  const who = (x) => `${esc(ctx.nameOf(x.by))}, ${dateTimeFmt(x.at)}`;
  const level = (l) => plan.checks.filter((c) => c.level === l);
  const blocks = level('block'); const diffs = excel ? compare(plan, excel) : [];
  const { prepared, signed, cancelled } = d.sign;
  const mine = prepared && prepared.by === ctx.me.email;
  const step = (n, t, extra = '') => `<h2 class="section-title">${n}. ${t}${extra}</h2>`;
  const ok = (on, yes, no) => `<span class="pill ${on ? 'green' : 'orange'}">${on ? yes : no}</span>`;
  const money = (s) => (s === undefined ? '…' : s === null ? '—' : fmt(s));
  // The same remark about several organizations is one row with all their codes.
  const merged = (list) => Object.entries(list.reduce((m, c) => { const t = CHECKS[c.code](c); (m[t] = m[t] || []).push(c.ref); return m; }, {}));
  const checkList = (list, tone, name) => (!list.length ? '' : `<details class="group" ${tone === 'info' ? '' : 'open'} style="margin-bottom:12px"><summary class="row"><span class="pill ${tone === 'block' ? 'red' : tone === 'warn' ? 'orange' : 'blue'}">${list.length}</span><b class="grow">${name}</b></summary>
    ${merged(list).map(([text, refs]) => `<div class="row small"><span class="grow">${esc(text)}${refs[0] ? `<small class="muted block mono">${esc(refs.join(', '))}</small>` : ''}</span></div>`).join('')}</details>`);
  const closed = d.orgs.filter((o) => o.closed).length;

  page.innerHTML = `<h1 class="grad">${tr('Budget plan', 'ร่างแผนงบประมาณ')}</h1>
    <p class="muted">${tr('Fills the Word template with the projects and approved budgets on this site (this round only). Make the PDF from Word on a computer.', 'เติมโครงการและงบประมาณที่อนุมัติบนเว็บไซต์นี้ (เฉพาะรอบนี้) ลงในแม่แบบ Word กรุณาทำ PDF จาก Word บนคอมพิวเตอร์')}</p>
    ${cancelled ? `<div class="notice orange" role="alert">${icon('alert', 18)}<span>${tr('The figures, a case, the ceiling or the template changed after the last sign-off. That sign-off is cancelled: check, prepare and sign again. Files already sent are out of date.', 'ตัวเลข เคส วงเงิน หรือแม่แบบเปลี่ยนไปหลังการลงนามครั้งล่าสุด การลงนามนั้นจึงถูกยกเลิก กรุณาตรวจ จัดทำ และลงนามใหม่ ไฟล์ที่ส่งไปแล้วไม่เป็นปัจจุบัน')}</span></div>` : ''}

    ${step(1, tr('Template and year ceiling', 'แม่แบบและวงเงินทั้งปี'))}
    <div class="group">
      <div class="row"><span class="grow">${d.template ? `<b>${esc(d.template.name)}</b><small class="muted block">${who(d.template)}</small>` : tr('No template yet. Upload the tagged Word file.', 'ยังไม่มีแม่แบบ กรุณาอัปโหลดไฟล์ Word ที่ใส่ป้ายกำกับแล้ว')}</span></div>
      <div class="table-actions" style="flex-wrap:wrap"><button class="btn" id="up">${icon('upload', 16)}${tr('Upload a template (.docx)', 'อัปโหลดแม่แบบ (.docx)')}</button><input type="file" id="upFile" accept=".docx" hidden>
        ${d.template ? `<button class="btn" id="down">${icon('download', 16)}${tr('Download the template', 'ดาวน์โหลดแม่แบบ')}</button>` : ''}
        ${d.template?.prev ? `<button class="btn" id="prev" title="${esc(d.template.prev)}">${icon('back', 16)}${tr('Use the previous one', 'ใช้แม่แบบก่อนหน้า')}</button>` : ''}</div>
      <div class="row" style="flex-wrap:wrap"><label class="grow" for="ceiling" style="min-width:220px">${tr('Year ceiling (baht)', 'วงเงินทั้งปี (บาท)')}<small class="muted block">${tr('Printed in the plan. Starts from the allocated budget in the Admin console; saving here does not change that one.', 'แสดงในแผน ค่าตั้งต้นมาจากกรอบงบประมาณในคอนโซลผู้ดูแล การบันทึกที่นี่ไม่เปลี่ยนค่านั้น')}</small></label>
        <input type="text" id="ceiling" inputmode="decimal" style="width:11rem;text-align:right" value="${esc(moneyBox(d.ceiling))}"><button class="btn" id="saveCeiling">${tr('Save', 'บันทึก')}</button></div>
    </div>
    <p class="foot">${tr('A new template is filled once as a test before it is accepted; a damaged or missing tag is named. Files are in a private Drive folder that only the site’s owner can open.', 'แม่แบบใหม่จะถูกทดลองเติมก่อนรับ หากป้ายกำกับเสียหายหรือขาดหายจะแจ้งชื่อ ไฟล์อยู่ในโฟลเดอร์ Drive ส่วนตัวที่เปิดได้เฉพาะเจ้าของเว็บไซต์')}</p>

    ${step(2, tr('Check', 'ตรวจ'), ` ${ok(closed === d.orgs.length && closed > 0, tr('All cases closed', 'ปิดครบทุกเคส'), tr('{a} of {b} cases closed', 'ปิดแล้ว {a} จาก {b} เคส', { a: closed, b: d.orgs.length }))}`)}
    <div class="group scroll-x" style="margin-bottom:12px"><table class="grid-table"><thead><tr><th>${tr('Campus', 'ศูนย์')}</th><th class="r">${tr('Projects', 'โครงการ')}</th><th class="r">${tr('Approved', 'อนุมัติ')}</th><th class="r">%</th></tr></thead><tbody>
      ${Object.keys(CAMPUS).map((c) => `<tr><td>${esc(CAMPUS_NAME[c]())}</td><td class="r">${plan.orgs.filter((o) => o.group && o.campus === c).reduce((t, o) => t + o.projects.length, 0)}</td><td class="r">${fmt(plan.campus[c])}</td><td class="r">${plan.values[`pct:${c}`].text}</td></tr>`).join('')}
      <tr><td><b>${tr('Total', 'รวม')}</b></td><td class="r"><b>${plan.values.projects.text}</b></td><td class="r"><b>${fmt(plan.total)}</b></td><td class="r"></td></tr></tbody></table></div>
    ${checkList(blocks, 'block', tr('Must be solved before the sign-off', 'ต้องแก้ก่อนลงนาม'))}
    ${checkList(level('warn'), 'warn', tr('Please check', 'กรุณาตรวจ'))}
    ${checkList(level('info'), 'info', tr('For information', 'เพื่อทราบ'))}
    <details class="group" style="margin-bottom:12px"><summary class="row"><b class="grow">${tr('Every organization under its group', 'ทุกองค์กรตามกลุ่ม')}</b></summary>
      ${Object.keys(CAMPUS).flatMap((c) => plan.lists[c].filter((r) => r.level === 0).map((g) => `<div class="row small"><span class="grow"><b>${esc(CAMPUS_NAME[c]())} · ${esc(g.name)}</b><br>${plan.orgs.filter((o) => o.projects.length && `g:${o.campus}:${o.group}` === g.key).map((o) => `<span class="mono">${esc(o.ref)}</span> ${esc(o.name)}`).join('<br>')}</span><span>${esc(plan.values[g.key].text)}</span></div>`)).join('')}</details>
    <div class="group"><div class="row"><span class="grow"><b>${tr('Compare three sources', 'เทียบสามแหล่งข้อมูล')}</b><small class="muted block">${tr('Approved budget on the site, re-submitted budget, and the รวมอนุมัติ total of the Correct Excel file.', 'งบที่อนุมัติบนเว็บไซต์ งบที่ส่งแก้ไข และยอดรวมอนุมัติในไฟล์ Excel ฉบับแก้ไข')}</small></span>
        <button class="btn primary" id="compare">${excel ? tr('Compare again', 'เทียบอีกครั้ง') : tr('Compare', 'เทียบ')}</button></div>
      ${excel ? (diffs.length ? `<div class="scroll-x"><table class="grid-table"><thead><tr><th>${tr('Organization', 'องค์กร')}</th><th class="r">${tr('Site', 'เว็บไซต์')}</th><th class="r">${tr('Re-submitted', 'ส่งแก้ไข')}</th><th class="r">${tr('Correct Excel', 'Excel ฉบับแก้ไข')}</th><th>${tr('Reason (required)', 'เหตุผล (จำเป็น)')}</th></tr></thead><tbody>
        ${diffs.map((r) => `<tr><td><span class="mono">${esc(r.ref)}</span><br><span class="small">${esc(r.name)}</span></td><td class="r">${money(r.site)}</td><td class="r">${money(r.again)}</td><td class="r">${money(r.excel)}</td>
          <td style="min-width:240px"><span class="small muted">${esc(r.why.map((w) => WHY[w]()).join(' · '))}</span><input type="text" data-note="${esc(r.ref)}" maxlength="500" value="${esc(S.notes[r.ref] || '')}" aria-label="${esc(tr('Reason for {ref}', 'เหตุผลของ {ref}', { ref: r.ref }))}"></td></tr>`).join('')}</tbody></table></div>`
    : `<div class="row">${icon('check', 18)}${tr('All three agree for every organization.', 'ทั้งสามแหล่งตรงกันทุกองค์กร')}</div>`) : ''}</div>

    ${step(3, tr('Review copy', 'สำเนาสำหรับตรวจ'))}
    <div class="group"><div class="row"><span class="grow">${tr('Blue: from the site. Yellow: calculated. Pink: every date and year. Gray: the part before บันทึกวิเคราะห์สรุปสาระสำคัญ, to check the reasons. No colour: typed in the template. The last pages list every value with its source.', 'ฟ้า: จากเว็บไซต์ เหลือง: คำนวณ ชมพู: วันที่และปีทุกจุด เทา: ส่วนก่อนบันทึกวิเคราะห์สรุปสาระสำคัญ เพื่อตรวจเหตุผล ไม่มีสี: พิมพ์ในแม่แบบ หน้าสุดท้ายแสดงที่มาของทุกค่า')}<small class="muted block">${tr('Available before the cases are closed, for checking only.', 'ดาวน์โหลดได้ก่อนปิดเคส เพื่อใช้ตรวจเท่านั้น')}</small></span>
      <button class="btn primary" id="review" ${d.template ? '' : 'disabled'}>${icon('download', 16)}${tr('Download the review copy', 'ดาวน์โหลดสำเนาสำหรับตรวจ')}</button></div></div>

    ${step(4, tr('Sign-off by two people', 'ลงนามโดยสองคน'), ` ${ok(!!signed, tr('Signed', 'ลงนามแล้ว'), prepared ? tr('Waiting for the reviewer', 'รอผู้ตรวจ') : tr('Not prepared', 'ยังไม่จัดทำ'))}`)}
    <div class="group">
      ${prepared ? `<div class="row">${icon('check', 18)}<span class="grow">${tr('Prepared by', 'จัดทำโดย')} ${who(prepared)}</span></div>` : `<label class="row"><input type="checkbox" id="wording"><span class="grow">${tr('I read the wording typed in the template (dates, project counts, last year’s amounts, pictures), and it is right for this plan.', 'ข้าพเจ้าอ่านข้อความที่พิมพ์ในแม่แบบแล้ว (วันที่ จำนวนโครงการ วงเงินปีก่อน รูปภาพ) และถูกต้องสำหรับแผนนี้')}</span></label>
        <div class="table-actions"><span class="grow muted small">${blocks.length ? tr('Solve the red list in step 2 first.', 'แก้รายการสีแดงในขั้นที่ 2 ก่อน') : !excel ? tr('Compare the three sources first (step 2).', 'เทียบสามแหล่งข้อมูลก่อน (ขั้นที่ 2)') : ''}</span><button class="btn primary" id="prepare" ${blocks.length || !excel || !d.template ? 'disabled' : ''}>${tr('I prepared this plan', 'ข้าพเจ้าจัดทำแผนนี้')}</button></div>`}
      ${signed ? `<div class="row">${icon('check', 18)}<span class="grow">${tr('Signed by', 'ลงนามโดย')} ${who(signed)}</span></div>` : ''}
      ${prepared && !signed ? (mine ? `<div class="row muted">${tr('Another Admin, Chief or Data team member must sign.', 'ผู้ดูแล หัวหน้า หรือทีมข้อมูลคนอื่นต้องเป็นผู้ลงนาม')}</div>`
    : `<div class="row"><span class="grow">${tr('Reviewer: type each campus total from the committee’s own record, not from this page.', 'ผู้ตรวจ: พิมพ์ยอดรวมแต่ละศูนย์จากบันทึกของคณะกรรมการ ไม่ใช่จากหน้านี้')}</span></div>
        ${Object.keys(CAMPUS).map((c) => `<div class="row"><label class="grow" for="t${c}">${esc(CAMPUS_NAME[c]())}</label><input type="text" inputmode="decimal" id="t${c}" data-total="${c}" autocomplete="off" placeholder="0.00" style="width:11rem;text-align:right"></div>`).join('')}
        <div class="table-actions"><span class="grow"></span><button class="btn primary" id="sign">${tr('Compare and sign', 'เทียบและลงนาม')}</button></div>`) : ''}
    </div>

    ${step(5, tr('Clean copy', 'ฉบับส่ง'))}
    <div class="group"><div class="row"><span class="grow">${tr('Same figures, no colours and no source list. A copy is saved in the private Drive folder.', 'ตัวเลขเดียวกัน ไม่มีสีและไม่มีรายการที่มา ระบบเก็บสำเนาไว้ในโฟลเดอร์ Drive ส่วนตัว')}</span>
      <button class="btn primary" id="cleanCopy" ${signed ? '' : 'disabled'}>${icon('download', 16)}${tr('Download the clean copy', 'ดาวน์โหลดฉบับส่ง')}</button></div></div>

    ${step(6, tr('A file edited in Word', 'ไฟล์ที่แก้ไขใน Word'))}
    <div class="group"><div class="row"><span class="grow">${tr('Check: lists amounts that differ from the site and amounts typed by hand. Update: refreshes the filled amounts and keeps your wording and names.', 'ตรวจ: แสดงจำนวนเงินที่ต่างจากเว็บไซต์และที่พิมพ์เอง อัปเดต: ปรับจำนวนเงินที่เติมให้เป็นปัจจุบัน โดยคงข้อความและชื่อที่แก้ไว้')}</span>
      <button class="btn" id="pick">${icon('file', 16)}${tr('Choose a file', 'เลือกไฟล์')}</button><input type="file" id="pickFile" accept=".docx" hidden></div><div id="checked">${S.checked ? checkedPart() : ''}</div></div>`;
  wire(page, ctx);
}

function checkedPart() {
  const { name, read, res } = S.checked;
  const list = (t, rows) => (rows.length ? `<div class="row small"><span class="grow"><b>${t} (${rows.length})</b><br>${rows.map(esc).join('<br>')}</span></div>` : '');
  const refs = (keys) => keys.map((k) => k.slice(2)).sort();
  const moved = res.gone.length + res.added.length;
  const clean = !read.review;
  return `<div class="row"><b class="grow">${esc(name)}</b><span class="pill ${res.edited.length || res.stale.length || moved ? 'orange' : 'green'}">${res.edited.length || res.stale.length || moved ? tr('Differs from the site', 'ต่างจากเว็บไซต์') : tr('Matches the site', 'ตรงกับเว็บไซต์')}</span></div>
    ${list(tr('Filled amounts changed by hand', 'จำนวนเงินที่เติมแล้วถูกแก้ด้วยมือ'), res.edited.map((l) => `${l.key.replace(/^\w:/, '')}: ${l.was} → ${l.text}`))}
    ${list(tr('Changed on the site since', 'เปลี่ยนบนเว็บไซต์ภายหลัง'), res.stale.map((l) => `${l.key.replace(/^\w:/, '')}: ${l.was} → ${l.now}`))}
    ${list(tr('No longer on the site', 'ไม่มีบนเว็บไซต์แล้ว'), refs(res.gone))}${list(tr('New on the site, not in this file', 'มีใหม่บนเว็บไซต์ แต่ไม่มีในไฟล์นี้'), refs(res.added))}
    ${list(tr('Amounts typed by hand, not from the site', 'จำนวนเงินที่พิมพ์เอง ไม่ได้มาจากเว็บไซต์'), read.typed.map((t) => `${t.amount} — ${t.line}`))}
    <div class="table-actions"><span class="grow muted small">${moved ? tr('Projects were added or removed, so this file cannot be updated. Download a new copy and move your wording over.', 'มีโครงการเพิ่มหรือถูกลบ จึงอัปเดตไฟล์นี้ไม่ได้ กรุณาดาวน์โหลดฉบับใหม่แล้วย้ายข้อความมาใส่')
    : clean && !S.d.sign.signed ? tr('This is a clean copy: the current figures must be signed off first.', 'ไฟล์นี้เป็นฉบับส่ง ต้องลงนามตัวเลขปัจจุบันก่อน') : ''}</span>
      <button class="btn primary" id="update" ${moved || (clean && !S.d.sign.signed) ? 'disabled' : ''}>${icon('refresh', 16)}${tr('Update and download', 'อัปเดตและดาวน์โหลด')}</button></div>`;
}

function wire(page, ctx) {
  const on = (id, fn) => { const b = $(`#${id}`, page); if (b) b.onclick = () => fn().catch((e) => errorBox(e.message, tr('Couldn’t finish', 'ทำไม่สำเร็จ'))); };
  const again = (d) => { use(d); draw(page, ctx); };
  const making = (run) => busy(tr('Preparing the Word file…', 'กำลังเตรียมไฟล์ Word…'), run);
  const template = async (what) => bytesOf((await call('planTemplate', { what })).data);
  const review = () => ({ notes: S.notes, nameOf: (e) => ctx.boot?.names?.[e] || String(e || '').split('@')[0],
    note: `จัดทำเมื่อ ${new Date().toLocaleString('th-TH', { dateStyle: 'long', timeStyle: 'short' })} · ${S.d.sign.signed ? 'ลงนามตรวจแล้ว' : 'ยังไม่ลงนามตรวจ ห้ามใช้เป็นฉบับส่ง'}` });
  const fill = async (bytes, rev) => fillPlan(await jszip(), bytes, S.plan, requiredTags(S.plan), rev);
  // The figures as they are now, not as this page loaded them.
  const fresh = async () => {
    const d = await call('planData', {}, { wait: 30e3 });
    if (d.fingerprint === S.d.fingerprint) return;
    again(d); throw new Error(tr('The data changed after this page loaded. The page now shows the new figures: please check them, then try again.', 'ข้อมูลเปลี่ยนหลังจากเปิดหน้านี้ หน้านี้แสดงตัวเลขใหม่แล้ว กรุณาตรวจแล้วลองอีกครั้ง'));
  };
  const keep = async (blob, name) => call('savePlanFile', { kind: 'signed', name, data: await toBase64(blob), fingerprint: S.d.fingerprint });

  $('#up', page).onclick = () => $('#upFile', page).click();
  $('#upFile', page).onchange = async (e) => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    try {
      if (!/\.docx$/i.test(f.name)) throw new Error(tr('Only a Word file (.docx) can go here', 'ช่องนี้รับเฉพาะไฟล์ Word (.docx)'));
      if (f.size > MAX) throw new Error(tr('File is larger than {mb} MB', 'ไฟล์ใหญ่เกิน {mb} MB', { mb: 12 }));
      const { problems } = await making(async () => fill(await f.arrayBuffer(), null));
      // no ceiling set yet: its tags cannot be filled, and that is not the template's fault
      const bad = problems.filter((p) => !(S.d.ceiling == null && /^ceiling/.test(p.tag)));
      if (bad.length) { await problemBox(bad); return; }
      again(await saving(async () => call('savePlanFile', { kind: 'template', name: f.name, data: await toBase64(f) })));
      toast(tr('Template saved', 'บันทึกแม่แบบแล้ว'));
    } catch (err) { errorBox(err.message); }
  };
  on('down', async () => making(async () => download(new Blob([await template('template')]), S.d.template.name)));
  on('prev', async () => {
    if (!(await confirmBox(tr('Use the previous template?', 'ใช้แม่แบบก่อนหน้าหรือไม่'), S.d.template.prev))) return;
    again(await saving(() => call('savePlanFile', { kind: 'previous' })));
  });
  $('#ceiling', page).oninput = (e) => liveMoney(e.target);
  on('saveCeiling', async () => { const v = parseMoney($('#ceiling', page).value); again(await saving(() => call('savePlanCeiling', { ceiling: v }))); toast(tr('Saved', 'บันทึกแล้ว')); });
  $$('[data-note]', page).forEach((i) => { i.oninput = () => { S.notes[i.dataset.note] = i.value.trim(); }; });

  on('compare', async () => {
    const X = await xlsx(); const list = S.plan.orgs.filter((o) => o.excel && o.projects.length); const got = {}; const failed = [];
    await busy(tr('Reading the Correct Excel files…', 'กำลังอ่านไฟล์ Excel ฉบับแก้ไข…'), async (set) => {
      let next = 0; let done = 0;
      const worker = async () => {
        while (next < list.length) {
          const o = list[next++];
          let data = null;
          try { data = (await call('markupOpen', { org: o.ref, id: o.excel, bytes: true })).data; } catch (e) { if (!/Only PDF|over 12 MB/.test(e.message)) failed.push(`${o.ref}: ${e.message}`); } // an old .xls or a big file: checked by hand
          got[o.ref] = null;
          try { const b = data && X.read(bytesOf(data), { type: 'array' }); if (b?.Sheets.Summary) got[o.ref] = excelTotal(X.utils.sheet_to_json(b.Sheets.Summary, { header: 1 })); } catch { /* not readable: checked by hand */ }
          set(++done / list.length);
        }
      };
      await Promise.all([worker(), worker(), worker()]); // three at a time: Apps Script refuses too many at once
    });
    if (failed.length) throw new Error(`${tr('These files could not be read. Try again.', 'อ่านไฟล์เหล่านี้ไม่ได้ กรุณาลองใหม่')} ${failed.join('; ')}`);
    S.excel = got; draw(page, ctx);
  });

  on('review', async () => {
    const out = await making(async () => { await fresh(); return fill(await template('review'), review()); });
    if (out.problems.length) { await problemBox(out.problems); return; }
    download(out.blob, `budget-plan_REVIEW_${stamp()}.docx`);
  });
  on('prepare', async () => {
    if (!$('#wording', page).checked) throw new Error(tr('Tick the box about the template’s wording first.', 'กรุณาทำเครื่องหมายยืนยันข้อความในแม่แบบก่อน'));
    const notes = Object.fromEntries(compare(S.plan, S.excel).map((r) => [r.ref, S.notes[r.ref] || '']));
    const empty = Object.keys(notes).filter((k) => !notes[k]);
    if (empty.length) throw new Error(tr('Write a reason for each difference: {list}', 'กรุณาเขียนเหตุผลของทุกรายการที่ต่างกัน: {list}', { list: empty.join(', ') }));
    again(await saving(() => call('signPlan', { step: 'prepare', fingerprint: S.d.fingerprint, notes })));
  });
  $$('[data-total]', page).forEach((i) => { i.oninput = () => liveMoney(i); });
  on('sign', async () => {
    const totals = Object.fromEntries($$('[data-total]', page).map((i) => [i.dataset.total, parseMoney(i.value)]));
    again(await saving(() => call('signPlan', { step: 'sign', fingerprint: S.d.fingerprint, totals })));
    toast(tr('Signed', 'ลงนามแล้ว'));
  });
  on('cleanCopy', async () => {
    const name = `budget-plan_${stamp()}.docx`;
    const out = await making(async () => {
      const o = await fill(await template('template'), null);
      if (!o.problems.length) await keep(o.blob, name); // refused here when the sign-off no longer holds
      return o;
    });
    if (out.problems.length) { await problemBox(out.problems); return; }
    download(out.blob, name);
  });

  on('pick', async () => $('#pickFile', page).click());
  $('#pickFile', page).onchange = async (e) => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    try {
      S.checked = await making(async () => {
        await fresh();
        const bytes = await f.arrayBuffer(); const read = await readPlan(await jszip(), bytes);
        if (!read.labels.length) throw new Error(tr('This file was not made by this page.', 'ไฟล์นี้ไม่ได้สร้างจากหน้านี้'));
        await call('planTemplate', { what: 'check', bytes: false }); // logged
        return { name: f.name, bytes, read, res: checkLabels(read.labels, S.plan) };
      });
      draw(page, ctx); $('#checked', page).scrollIntoView({ block: 'nearest' });
    } catch (err) { errorBox(err.message, tr('Couldn’t finish', 'ทำไม่สำเร็จ')); }
  };
  on('update', async () => {
    const { bytes, read, res, name } = S.checked;
    if (res.edited.length && !(await confirmBox(tr('Replace amounts changed by hand?', 'แทนที่จำนวนเงินที่แก้ด้วยมือหรือไม่'), tr('{n} filled amounts were changed in Word. Updating puts the site’s amounts back.', 'มีจำนวนเงิน {n} รายการที่ถูกแก้ใน Word การอัปเดตจะใส่จำนวนเงินของเว็บไซต์กลับ', { n: res.edited.length })))) return;
    const as = `${name.replace(/\.docx$/i, '').replace(/_updated_[\d_-]+$/, '')}_updated_${stamp()}.docx`;
    const blob = await making(async () => {
      await fresh();
      const b = await updatePlan(await jszip(), bytes, S.plan, read.review ? review() : null);
      if (read.review) await call('planTemplate', { what: 'update', bytes: false }); else await keep(b, as);
      return b;
    });
    download(blob, as);
  });
}
