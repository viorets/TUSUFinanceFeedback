// Budget plan: fills the tagged Word template in the browser, and reads a filled file back. Only word/document.xml
// changes, so fonts, styles, margins and pictures stay as the template has them.
// Tags: {{total}}, {{total:CT}}, {{pct:CT}}, {{group:VOL}}, … (keys of buildPlan's values). A chapter's list is a table of
// three sample rows (group, organization, project) whose first cell holds {{list:CT}}; each row has {{name}} and {{amount}}.
// Every filled value sits in a Word content control: tag "plan|<key>", title "<source> · <value as filled>". Amounts are locked.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const FILL = { site: 'DCEBFF', calc: 'FFF2CC', date: 'FFC9DE', reason: 'EDEDED' }; // review copy: from the site / calculated / every date and year / the part before SUMMARY
const SUMMARY = 'บันทึกวิเคราะห์สรุปสาระสำคัญ';
const all = (n, name) => [...n.getElementsByTagNameNS(W, name)];
const kids = (n, name) => [...n.children].filter((c) => c.localName === name && c.namespaceURI === W);
const attr = (n, name) => n?.getAttributeNS(W, name) || '';
const textOf = (n) => all(n, 't').map((t) => t.textContent).join('');
const TAG = /\{\{([^{}]*)\}\}/g;

function el(doc, name, attrs = {}, ...children) {
  const n = doc.createElementNS(W, `w:${name}`);
  for (const [k, v] of Object.entries(attrs)) n.setAttributeNS(W, `w:${k}`, v);
  n.append(...children);
  return n;
}

async function open(JSZip, bytes) {
  let zip; let xml;
  try { zip = await JSZip.loadAsync(bytes); xml = await zip.file('word/document.xml').async('string'); } catch { throw new Error('This is not a Word file (.docx)'); }
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('The Word file is damaged');
  return { zip, doc };
}
function save({ zip, doc }) {
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${new XMLSerializer().serializeToString(doc).replace(/^<\?xml.*?\?>\s*/, '')}`);
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: MIME });
}

// Cuts a run in two: everything from character `at` of its text element t goes to a new run after it.
function cut(t, at) {
  const run = t.parentNode; const next = run.cloneNode(false);
  const pr = kids(run, 'rPr')[0]; if (pr) next.append(pr.cloneNode(true));
  const rest = t.cloneNode(false); rest.textContent = t.textContent.slice(at); t.textContent = t.textContent.slice(0, at);
  [t, rest].forEach((x) => x.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'));
  let n = t.nextSibling; next.append(rest);
  while (n) { const after = n.nextSibling; next.append(n); n = after; }
  run.after(next);
}
// Characters from..to of a paragraph's text as whole runs of their own (Word splits a tag over many runs).
function runsAt(p, from, to) {
  for (const pos of [from, to]) {
    let at = 0;
    for (const t of all(p, 't')) {
      const end = at + t.textContent.length;
      if (pos >= at && pos < end) { if (pos > at || t.previousSibling?.localName !== 'rPr' && t.previousSibling) cut(t, pos - at); break; }
      if (pos === end && pos === to && t.nextSibling) { cut(t, pos - at); break; }
      at = end;
    }
  }
  const out = []; let at = 0;
  for (const t of all(p, 't')) { const end = at + t.textContent.length; if (at >= from && end <= to && end > at) out.push(t.parentNode); at = end; }
  return [...new Set(out)];
}
// Replaces every {{tag}} of a paragraph; make(tag, first run) → a node, or null to leave nothing.
function replaceTags(p, make) {
  for (const m of [...textOf(p).matchAll(TAG)].reverse()) {
    const runs = runsAt(p, m.index, m.index + m[0].length);
    const node = make(m[1].trim(), runs[0]);
    if (node) runs[0].before(node);
    runs.forEach((r) => r.remove());
  }
}

const LAST = ['shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']; // rPr keeps a fixed order
function format(doc, run, name, attrs) {
  let pr = kids(run, 'rPr')[0]; if (!pr) { pr = el(doc, 'rPr'); run.prepend(pr); }
  kids(pr, name).forEach((x) => x.remove());
  pr.insertBefore(el(doc, name, attrs), [...pr.children].find((c) => LAST.indexOf(c.localName) > LAST.indexOf(name)) || null);
}
const thai = (doc, run) => { if (/[ก-๛]/.test(textOf(run))) format(doc, run, 'cs'); return run; }; // without it Word breaks lines in the middle of Thai words
let nextId = 1;
const title = (v) => `${v.src.slice(0, 61 - Math.min(v.text.length, 30))} · ${v.text.slice(0, 30)}`; // Word: 64 characters at most
function control(doc, key, v, run, review) {
  const r = run.cloneNode(false); const pr = kids(run, 'rPr')[0]; if (pr) r.append(pr.cloneNode(true));
  r.append(el(doc, 't', {}, v.text));
  thai(doc, r);
  if (review) format(doc, r, 'shd', { val: 'clear', color: 'auto', fill: FILL[v.kind] });
  const name = key.startsWith('n:');
  return el(doc, 'sdt', {}, el(doc, 'sdtPr', {}, el(doc, 'alias', { val: name ? v.src.slice(0, 64) : title(v) }), el(doc, 'tag', { val: `plan|${key}` }),
    el(doc, 'id', { val: String(260000000 + nextId++) }), ...(name ? [] : [el(doc, 'lock', { val: 'contentLocked' })])), el(doc, 'sdtContent', {}, r));
}

const YEAR = '(?:25[5-9][0-9]|20[23][0-9]|๒๕[๕-๙][๐-๙])(?![0-9๐-๙]|\\.[0-9])';
const ERA = '[พค]\\s*\\.\\s*ศ\\s*\\.[\\s.]*';
const DAY = '[0-9๐-๙]{1,2}(?:\\s*(?:[-–—,]|และ|ถึง)\\s*[0-9๐-๙]{1,2})?\\s*';
const MONTH = 'มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม';
const SHORT = '(?:ม\\.ค|ก\\.พ|มี\\.ค|เม\\.ย|พ\\.ค|มิ\\.ย|ก\\.ค|ส\\.ค|ก\\.ย|ต\\.ค|พ\\.ย|ธ\\.ค)\\.'; // only after a day: ก.พ. is also an office
const DATES = new RegExp(`[0-9๐-๙]{1,2}/[0-9๐-๙]{1,2}/[0-9๐-๙]{2,4}|(?:(?:${DAY})?(?:${MONTH})|${DAY}${SHORT})(?:\\s*(?:${ERA})?${YEAR})?|${ERA}[0-9๐-๙]{4}|${YEAR}`, 'g');
/** Every date and year in a line of text → [from, to]. A year inside a longer number is not one. */
export const datesIn = (s) => [...s.matchAll(DATES)].filter((m) => !/[0-9๐-๙]/.test(s[m.index - 1] || '')).map((m) => [m.index, m.index + m[0].length]);

const BEFORE_SHD = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr']; // pPr keeps a fixed order
// Review copy: the reasons (all before the heading SUMMARY) on pale gray, then every date and year. A run's own colour shows over the gray.
function markReview(doc) {
  const ps = all(doc, 'p');
  ps.slice(0, Math.max(0, ps.findIndex((p) => textOf(p).replace(/\s/g, '') === SUMMARY))).forEach((p) => {
    let pr = kids(p, 'pPr')[0]; if (!pr) { pr = el(doc, 'pPr'); p.prepend(pr); }
    kids(pr, 'shd').forEach((x) => x.remove());
    pr.insertBefore(el(doc, 'shd', { val: 'clear', color: 'auto', fill: FILL.reason }), [...pr.children].find((c) => !BEFORE_SHD.includes(c.localName)) || null);
  });
  for (const p of ps) for (const [from, to] of datesIn(textOf(p))) runsAt(p, from, to).forEach((r) => format(doc, r, 'shd', { val: 'clear', color: 'auto', fill: FILL.date }));
}

function fillList(doc, table, rows, plan, review) {
  const samples = kids(table, 'tr');
  if (samples.length !== 3) return false;
  all(table, 'bookmarkStart').concat(all(table, 'bookmarkEnd')).forEach((b) => b.remove());
  if (!rows.length) { // a campus with no project: one plain line instead of an empty table
    const p = all(samples[1], 'p')[0].cloneNode(true); kids(kids(p, 'pPr')[0], 'numPr').forEach((x) => x.remove());
    replaceTags(p, (tag, run) => { const r = run.cloneNode(true); all(r, 't')[0].textContent = 'ไม่มีโครงการที่เสนอตั้งงบประมาณ'; return thai(doc, r); });
    table.before(p); table.remove(); return true;
  }
  for (const row of rows) {
    const tr = samples[row.level].cloneNode(true);
    for (const n of [tr, ...tr.getElementsByTagName('*')]) for (const a of [...n.attributes]) if (/^(paraId|textId)$/.test(a.localName)) n.removeAttributeNode(a); // must be unique in a file
    const used = [];
    all(tr, 'p').forEach((p) => replaceTags(p, (tag, run) => {
      if (tag.startsWith('list:')) return null;
      used.push(tag);
      if (tag === 'amount') return control(doc, row.key, plan.values[row.key], run, review);
      if (tag !== 'name') return null;
      if (row.nameKey) return control(doc, row.nameKey, plan.values[row.nameKey], run, review);
      const r = run.cloneNode(true); all(r, 't').forEach((t, i) => { t.textContent = i ? '' : row.name; }); return thai(doc, r);
    }));
    if (used.sort().join() !== 'amount,name') return false;
    samples[0].before(tr);
  }
  samples.forEach((s) => s.remove());
  return true;
}

// The review copy's last pages: every value, its source, when it changed and by whom, and the reasons.
function sourceList(doc, plan, { note, nameOf, notes }) {
  const rp = (bold, fill) => el(doc, 'rPr', {}, el(doc, 'rFonts', { ascii: 'TH SarabunPSK', hAnsi: 'TH SarabunPSK', cs: 'TH SarabunPSK' }), ...(bold ? [el(doc, 'b'), el(doc, 'bCs')] : []),
    el(doc, 'sz', { val: '24' }), el(doc, 'szCs', { val: '24' }), ...(fill ? [el(doc, 'shd', { val: 'clear', color: 'auto', fill })] : []));
  const run = (s, bold, fill) => { const t = el(doc, 't', {}, s); t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); return el(doc, 'r', {}, rp(bold, fill), t); };
  const para = (...runs) => el(doc, 'p', {}, ...runs);
  const widths = [2300, 3300, 1700, 1771];
  const row = (cells, bold, fill) => el(doc, 'tr', {}, el(doc, 'trPr', {}, el(doc, 'cantSplit'), ...(bold ? [el(doc, 'tblHeader')] : [])),
    ...cells.map((c, i) => el(doc, 'tc', {}, el(doc, 'tcPr', {}, el(doc, 'tcW', { w: String(widths[i]), type: 'dxa' })), para(run(c, bold, i ? '' : fill)))));
  const line = { val: 'single', sz: '4', space: '0', color: 'A6A6A6' };
  const table = el(doc, 'tbl', {}, el(doc, 'tblPr', {}, el(doc, 'tblW', { w: '9071', type: 'dxa' }),
    el(doc, 'tblBorders', {}, ...['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => el(doc, s, line))), el(doc, 'tblLayout', { type: 'fixed' })),
  el(doc, 'tblGrid', {}, ...widths.map((w) => el(doc, 'gridCol', { w: String(w) }))),
  row(['ค่าในเอกสาร', 'ที่มา', 'แก้ไขล่าสุด', 'เหตุผลที่ข้อมูลต่างกัน'], true));
  for (const [key, v] of Object.entries(plan.values)) {
    if (key.startsWith('n:')) continue;
    const when = v.at ? new Date(v.at).toLocaleString('th-TH', { dateStyle: 'short', timeStyle: 'short' }) : '';
    const org = /^o:/.test(key) ? key.slice(2) : /^p:/.test(key) ? key.slice(2).replace(/-P\d+$/, '') : '';
    table.append(row([v.text, v.src, when ? `${when} ${nameOf(v.by)}` : v.kind === 'calc' ? 'คำนวณ' : '', (org && notes[org]) || ''], false, FILL[v.kind]));
  }
  const first = para(run('ที่มาของตัวเลข (สำเนาสำหรับตรวจ)', true));
  first.prepend(el(doc, 'pPr', {}, el(doc, 'pageBreakBefore')));
  return el(doc, 'sdt', {}, el(doc, 'sdtPr', {}, el(doc, 'alias', { val: 'Source list' }), el(doc, 'tag', { val: 'plan-sources' }), el(doc, 'id', { val: String(260000000 + nextId++) })),
    el(doc, 'sdtContent', {}, first, para(run(note)), para(run('ค่าจากเว็บไซต์', false, FILL.site), run('   '), run('ค่าที่คำนวณ', false, FILL.calc), run('   '), run('วันที่และปี', false, FILL.date), run('   '), run(`ส่วนก่อน${SUMMARY} (ตรวจเหตุผล)`, false, FILL.reason), run('   ไม่มีสี = พิมพ์ในแม่แบบ')), table, para()));
}
const addSources = (doc, plan, review) => { const body = all(doc, 'body')[0]; body.insertBefore(sourceList(doc, plan, review), kids(body, 'sectPr')[0] || null); };

/**
 * review: null (clean copy) or { note, nameOf, notes }. → { blob, problems }; problems (blob null when any):
 * { code: 'unknown' | 'missing' | 'broken' | 'rows' | 'outside' | 'mismatch', tag }.
 */
export async function fillPlan(JSZip, bytes, plan, required, review = null) {
  const f = await open(JSZip, bytes); const { doc, zip } = f;
  const problems = []; const seen = new Set(); nextId = 1;
  for (const table of all(doc, 'tbl')) {
    const m = /\{\{\s*list:(\w+)\s*\}\}/.exec(textOf(table)); if (!m || !table.isConnected) continue;
    if (!(m[1] in plan.lists)) { problems.push({ code: 'unknown', tag: `list:${m[1]}` }); continue; }
    if (seen.has(`list:${m[1]}`) || !fillList(doc, table, plan.lists[m[1]], plan, review)) problems.push({ code: 'rows', tag: `list:${m[1]}` });
    seen.add(`list:${m[1]}`);
  }
  for (const p of all(doc, 'p')) {
    if (!textOf(p).includes('{{')) continue;
    replaceTags(p, (tag, run) => {
      const v = plan.values[tag];
      if (!v || /^[gopn]:/.test(tag)) { if (!problems.some((x) => x.tag.startsWith('list:') && x.code === 'rows')) problems.push({ code: 'unknown', tag }); return null; }
      seen.add(tag);
      return control(doc, tag, v, run, review);
    });
    const left = /.{0,20}(\{\{|\}\}).{0,20}/.exec(textOf(p));
    if (left) problems.push({ code: 'broken', tag: left[0] });
  }
  for (const name of Object.keys(zip.files)) {
    if (/^word\/(header|footer|footnotes|endnotes)\d*\.xml$/.test(name) && (await zip.file(name).async('string')).replace(/<[^>]+>/g, '').includes('{{')) problems.push({ code: 'outside', tag: name });
  }
  required.filter((t) => !seen.has(t)).forEach((tag) => problems.push({ code: 'missing', tag }));
  // what was written, read back: every amount of the plan is there once and says what the plan says
  const back = labels(doc);
  if (!problems.length) Object.keys(plan.values).filter((k) => /^[gop]:/.test(k)).forEach((k) => { const l = back.filter((x) => x.key === k); if (l.length !== 1 || l[0].text !== plan.values[k].text) problems.push({ code: 'mismatch', tag: k }); });
  if (problems.length) return { blob: null, problems };
  if (review) { markReview(doc); addSources(doc, plan, review); }
  return { blob: await save(f), problems };
}

const controls = (doc) => all(doc, 'sdt').map((s) => { const pr = kids(s, 'sdtPr')[0]; const tag = attr(pr && kids(pr, 'tag')[0], 'val'); return { s, pr, key: tag.startsWith('plan|') ? tag.slice(5) : '' }; }).filter((x) => x.key);
const labels = (doc) => controls(doc).map(({ s, pr, key }) => ({ key, text: textOf(s), was: attr(kids(pr, 'alias')[0], 'val').split(' · ').pop() }));
const sources = (doc) => all(doc, 'sdt').find((s) => attr(kids(kids(s, 'sdtPr')[0] || s, 'tag')[0], 'val') === 'plan-sources');

/** A filled file, perhaps edited in Word → { labels, typed: amounts that did not come from the site, with their line, review }. */
export async function readPlan(JSZip, bytes) {
  const { zip, doc } = await open(JSZip, bytes);
  const out = { labels: labels(doc), typed: [], review: !!sources(doc) };
  sources(doc)?.remove();
  controls(doc).forEach(({ s }) => s.remove());
  const notes = zip.file('word/footnotes.xml'); // the one other place people type amounts
  const parts = [doc, ...(notes ? [new DOMParser().parseFromString(await notes.async('string'), 'application/xml')] : [])];
  for (const p of parts.flatMap((d) => all(d, 'p'))) {
    const line = textOf(p);
    for (const m of line.matchAll(/[\d,]+\.\d\d(?!\d)/g)) out.typed.push({ amount: m[0], line: line.slice(Math.max(0, m.index - 60), m.index + 40).trim() });
  }
  return out;
}

/** The same file with every filled amount as the plan has it now; wording and names stay. The caller checked that no project was added or removed. */
export async function updatePlan(JSZip, bytes, plan, review = null) {
  const f = await open(JSZip, bytes); const { doc } = f;
  nextId = 100000;
  for (const { s, pr, key } of controls(doc)) {
    const v = plan.values[key]; if (key.startsWith('n:') || !v) continue;
    const [first, ...rest] = all(s, 't');
    if (first) { first.textContent = v.text; rest.forEach((t) => t.remove()); } else kids(s, 'sdtContent')[0].append(el(doc, 'r', {}, el(doc, 't', {}, v.text)));
    kids(pr, 'alias')[0]?.setAttributeNS(W, 'w:val', title(v));
  }
  if (review) markReview(doc);
  const old = sources(doc);
  if (old && review) { old.replaceWith(sourceList(doc, plan, review)); }
  return save(f);
}
