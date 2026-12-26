// Budget plan (ร่างแผนงบประมาณ): groups, sums, percentages and checks from the server's planData answer. No page code
// and no imports beyond bahtText, so tools/test-client.mjs runs it. Sums are in satang (whole numbers).
import { bahtText } from './markup/numbers.js';

// Chapter (หมวด) order of the document, and how each campus is written after a body's name.
export const CAMPUS = { CT: '', TP: ' ท่าพระจันทร์', RS: ' ศูนย์รังสิต', LP: ' ศูนย์ลำปาง', PY: ' ศูนย์พัทยา' };
export const CHAPTER = { CT: 'หมวด 2', TP: 'หมวด 3', RS: 'หมวด 4', LP: 'หมวด 5', PY: 'หมวด 6' };
const TU = 'มหาวิทยาลัยธรรมศาสตร์';
const CLUB = `ชุมนุมกิจกรรมนักศึกษา${TU} ประเภท`;
// Groups in the order a chapter lists them. direct: the group is one organization, its projects are listed under it.
const GROUPS = [
  ['TUSU', (c) => `คณะกรรมการบริหารองค์การนักศึกษา${TU}${CAMPUS[c]}`, true],
  ['COUNCIL', (c) => `สภานักศึกษา${TU}${CAMPUS[c]}`, true],
  ['ELECTION', () => `คณะกรรมการการเลือกตั้ง${TU}`, true],
  ['VOL', () => `${CLUB}บำเพ็ญประโยชน์`], ['ACA', () => `${CLUB}วิชาการ`], ['REL', () => `${CLUB}ศาสนาและจริยธรรม`],
  ['ART', () => `${CLUB}ศิลปวัฒนธรรม`], ['SPT', () => `${CLUB}กีฬา`],
  ['IND', () => `กลุ่มอิสระกิจกรรมนักศึกษา${TU} สังกัดองค์การนักศึกษา${TU}`],
  ['AFFAIRS', () => `กองกิจการนักศึกษา${TU}`, true],
];
// These bodies are "Others" in the master data; the document gives each its own line.
const BODY = {
  'CT-OTH-01': 'TUSU', 'TP-OTH-02': 'TUSU', 'RS-OTH-27': 'TUSU', 'LP-OTH-06': 'TUSU',
  'CT-OTH-02': 'COUNCIL', 'TP-OTH-03': 'COUNCIL', 'RS-OTH-28': 'COUNCIL', 'LP-OTH-07': 'COUNCIL', 'CT-OTH-03': 'ELECTION',
  'CT-OTH-04': 'AFFAIRS', 'TP-OTH-04': 'AFFAIRS', 'RS-OTH-29': 'AFFAIRS', 'LP-OTH-08': 'AFFAIRS',
};
// Lines of table 3.5: the first two groups by campus, the rest whole.
const TABLE = ['TUSU', 'COUNCIL'].flatMap((g) => ['CT', 'TP', 'RS', 'LP'].map((c) => `${g}-${c}`)).concat('ELECTION', 'AFFAIRS', 'VOL', 'ACA', 'REL', 'ART', 'SPT', 'IND');

const satang = (n) => Math.round((Number(n) || 0) * 100);
const sum = (list, f) => list.reduce((t, x) => t + f(x), 0);
export const fmt = (s) => (s / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const clean = (s) => String(s || '').replace(/\s+/g, ' ').trim();
export const NO_BUDGET = 'ไม่ตั้งงบประมาณ';

/**
 * d: planData; round1: satang already approved in round 1 (for the ceiling check).
 * → { values, lists, orgs, checks, total, campus }. values: key → { text, src, kind: 'site' | 'calc', at, by }, one per
 * tag of the template and per filled cell; lists: campus → rows { level, name, key, nameKey } of its chapter.
 */
export function buildPlan(d, round1 = 0) {
  const checks = []; const check = (level, code, ref = '', x = {}) => checks.push({ level, code, ref, ...x });
  const values = {}; const lists = {};
  const put = (key, text, src, kind = 'calc', more = {}) => { values[key] = { text, src, kind, ...more }; };
  const byOrg = {}; d.projects.forEach((p) => { (byOrg[p.org] = byOrg[p.org] || []).push(p); });
  const orgs = d.orgs.map((o) => {
    const ps = byOrg[o.ref] || [];
    const cat = GROUPS.some(([g, , direct]) => g === o.category && !direct) ? o.category : null;
    const group = o.campus in CAMPUS ? BODY[o.ref] || cat : null;
    const x = { ...o, name: clean(o.name), projects: ps, group, approved: sum(ps, (p) => satang(p.approved)),
      again: ps.some((p) => p.resub != null) ? sum(ps, (p) => satang(p.resub)) : null };
    if (!o.closed) check('block', 'open', o.ref);
    if (!group) check('block', 'group', o.ref, { name: x.name });
    else if (!BODY[o.ref]) {
      if ((group === 'IND') !== /^กลุ่มอิสระ/.test(x.name)) check('warn', 'kind', o.ref, { name: x.name });
      if (o.ref.slice(3, 6) !== group) check('warn', 'moved', o.ref, { name: x.name, group });
    }
    if (!ps.length) check('warn', 'empty', o.ref);
    if (o.excel && o.excelDecision !== 'Approved') check('warn', 'excelDecision', o.ref);
    ps.forEach((p) => {
      if (p.approved == null) check('block', 'budget', p.ref, { name: clean(p.name) });
      else if (!satang(p.approved)) check('info', 'zero', p.ref, { name: clean(p.name) });
      if (p.approved > 0 && p.resub == null) check('warn', 'notAgain', p.ref);
    });
    return x;
  });
  const inn = orgs.filter((o) => o.group && o.projects.length);
  const total = sum(inn, (o) => o.approved);
  const pct = (s) => (total ? ((s / total) * 100).toFixed(2) : '0.00');
  const of = (g, c) => sum(inn, (o) => ((!g || o.group === g) && (!c || o.campus === c) ? o.approved : 0));

  if (d.ceiling == null) check('block', 'ceiling');
  else if (total + round1 > satang(d.ceiling)) check('warn', 'over', '', { by: fmt(total + round1 - satang(d.ceiling)) });
  if (d.ceiling != null) {
    put('ceiling', fmt(satang(d.ceiling)), 'Year ceiling', 'site');
    put('ceilingText', bahtText(d.ceiling), 'Year ceiling in words');
  }
  put('requested', fmt(sum(inn, (o) => sum(o.projects, (p) => satang(p.requested)))), 'Sum of requested budgets');
  put('projects', String(sum(inn, (o) => o.projects.length)), 'Number of projects');
  put('total', fmt(total), 'Sum of all approved budgets');
  const campus = {};
  for (const c of Object.keys(CAMPUS)) {
    campus[c] = of('', c);
    put(`total:${c}`, fmt(campus[c]), `Sum of approved budgets, ${c}`);
    put(`pct:${c}`, pct(campus[c]), `${c} ÷ total approved`);
    lists[c] = [];
    for (const [g, name, direct] of GROUPS) {
      const own = inn.filter((o) => o.group === g && o.campus === c);
      if (!own.length) continue;
      put(`g:${c}:${g}`, `${fmt(of(g, c))} บาท`, `Sum of approved budgets, ${c} ${g}`);
      lists[c].push({ level: 0, name: name(c), key: `g:${c}:${g}` });
      for (const o of own) {
        if (!direct) {
          put(`o:${o.ref}`, o.approved ? `${fmt(o.approved)} บาท` : NO_BUDGET, `Sum of approved budgets, ${o.ref}`);
          put(`n:${o.ref}`, o.name, `${o.ref} Name, Master data`, 'site');
          lists[c].push({ level: 1, name: o.name, key: `o:${o.ref}`, nameKey: `n:${o.ref}` });
        }
        for (const p of o.projects) {
          const s = satang(p.approved);
          put(`p:${p.ref}`, p.approved == null ? 'รอข้อมูล' : s ? `${fmt(s)} บาท` : NO_BUDGET, `${p.ref} Final Approved Budget`, 'site', { at: p.at, by: p.by });
          put(`n:${p.ref}`, clean(p.name), `${p.ref} Project Name`, 'site');
          lists[c].push({ level: direct ? 1 : 2, name: clean(p.name), key: `p:${p.ref}`, nameKey: `n:${p.ref}` });
        }
      }
    }
    if (!lists[c].length) check('warn', 'noList', c);
  }
  const line = (key, s) => { put(`group:${key}`, fmt(s), `Sum of approved budgets, ${key}`); put(`gpct:${key}`, pct(s), `${key} ÷ total approved`); };
  TABLE.forEach((k) => { const [g, c] = k.split('-'); line(k, of(g, c)); });
  Object.keys(CAMPUS).forEach((c) => line(`AFFAIRS-${c}`, of('AFFAIRS', c)));
  return { values, lists, orgs, checks, total, campus };
}

/** Tags a template must have, or money would be missing from the document. */
export const requiredTags = (plan) => ['total', ...Object.keys(CAMPUS).flatMap((c) => [`total:${c}`, `list:${c}`]), ...TABLE.map((k) => `group:${k}`),
  ...Object.keys(CAMPUS).map((c) => `group:AFFAIRS-${c}`).filter((k) => plan.values[k].text !== '0.00')];

/** The Summary tab of a Correct Excel file as rows of cells → the รวมอนุมัติ total, or null when it is not on our form. */
export function excelTotal(rows) {
  const norm = (v) => String(v ?? '').replace(/\s+/g, '');
  let col = -1;
  for (const r of rows) {
    if (col < 0) { col = r.findIndex((v) => norm(v) === 'รวมอนุมัติ'); continue; }
    if (r.some((v, i) => i < col && /^(total|รวม|รวมทั้งสิ้น)$/i.test(norm(v)))) return typeof r[col] === 'number' ? r[col] : null;
  }
  return null;
}

/**
 * Three sources per organization: approved on the site, re-submitted, Correct Excel. excel: ref → number, null (cannot
 * be read) or undefined (not read yet). → the organizations that differ or cannot be compared: { ref, name, site, again, excel, why }.
 */
export function compare(plan, excel) {
  return plan.orgs.filter((o) => o.projects.length).map((o) => {
    const x = o.excel ? excel[o.ref] : null; const why = [];
    // project by project: two mistakes that cancel out inside one organization still show
    if (o.projects.some((p) => (p.approved > 0 ? satang(p.resub) !== satang(p.approved) || p.resub == null : satang(p.resub) > 0))) why.push('again');
    if (x === null) why.push('noExcel'); else if (x !== undefined && satang(x) !== o.approved) why.push('excel');
    return { ref: o.ref, name: o.name, site: o.approved, again: o.again, excel: x == null ? x : satang(x), why };
  }).filter((r) => r.why.length);
}

/**
 * Labels read from a Word file ({ key, text, was }) against the plan now.
 * edited: the text is no longer what the site wrote; stale: the site's figure changed since; added / gone: projects.
 */
export function checkLabels(labels, plan) {
  const seen = new Set(labels.map((l) => l.key));
  const money = labels.filter((l) => !l.key.startsWith('n:'));
  const same = (text, was) => text.slice(0, 30) === was; // a label's title keeps 30 characters of the value
  return {
    edited: money.filter((l) => !same(l.text, l.was)),
    stale: money.filter((l) => plan.values[l.key] && !same(plan.values[l.key].text, l.was)).map((l) => ({ ...l, now: plan.values[l.key].text })),
    gone: [...seen].filter((k) => !k.startsWith('n:') && !plan.values[k]),
    added: Object.keys(plan.values).filter((k) => /^[pog]:/.test(k) && !seen.has(k)),
  };
}
