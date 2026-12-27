// Page rule checks (v2.28): node tools/test-client.mjs
// The pitching-slot rules in public/js/slots.js: grouping, the 15-minute link rule, the next pitch, overview lanes.
import assert from 'node:assert/strict';
import { buildPlan, compare, excelTotal, checkLabels, requiredTags } from '../public/js/plan-data.js';
import { datesIn } from '../public/js/plan-docx.js';
import { bookings, firstStart, linkOpen, lanes } from '../public/js/slots.js';

let n = 0;
function test(name, fn) { fn(); n++; console.log('ok', name); }
const T = (hm) => Date.parse(`2026-12-18T${hm}:00+07:00`);
const bk = (start, end, link = 'https://x') => ({ ref: 'RS-ACA-01', date: '2026-12-18', start, end, link });

test('bookings: one per organization block, n = its projects, in time order', () => {
  const slot = (s, e) => ['2026-12-18', s, e, 'Room', 'https://x'];
  const b = bookings({ 'RS-ACA-02': { slots: [slot('10:00', '10:30')] }, 'RS-ACA-01': { slots: [slot('09:00', '09:45'), slot('09:00', '09:45'), slot('09:00', '09:45')] } });
  assert.deepEqual(b.map((x) => [x.ref, x.n]), [['RS-ACA-01', 3], ['RS-ACA-02', 1]]);
});

test('link: opens 15 minutes before, closes at the end; none without a link', () => {
  const b = bk('10:00', '10:30');
  assert.equal(linkOpen(b, T('09:44'), null), false);
  assert.equal(linkOpen(b, T('09:45'), null), true);
  assert.equal(linkOpen(b, T('10:29'), null), true);
  assert.equal(linkOpen(b, T('10:30'), null), false);
  assert.equal(linkOpen(bk('10:00', '10:30', ''), T('10:00'), null), false);
});

test('next pitch: always shows its link, even hours ahead; ended pitches are skipped', () => {
  const a = bk('09:00', '09:30'); const b = bk('13:00', '13:30');
  const first = firstStart([a, b], T('10:00'));
  assert.equal(first, T('13:00'));
  assert.equal(linkOpen(b, T('10:00'), first), true);
  assert.equal(firstStart([a], T('10:00')), null);
});

test('lanes: overlapping blocks sit side by side; touching blocks share a lane', () => {
  const m = (t) => Number(t.slice(0, 2)) * 60 + Number(t.slice(3, 5));
  const L = lanes([bk('09:00', '10:00'), bk('09:30', '10:30'), bk('10:30', '11:00'), bk('09:15', '09:45')], m);
  assert.deepEqual(L.map((x) => x.of), [3, 3, 1, 3]);
  assert.equal(new Set([L[0].lane, L[1].lane, L[3].lane]).size, 3);
  assert.deepEqual(lanes([bk('09:00', '09:30'), bk('09:30', '10:00')], m), [{ lane: 0, of: 1 }, { lane: 0, of: 1 }]);
});

// Budget plan. Made-up organizations and amounts only: this repository is public.
const org = (ref, campus, category, name, x = {}) => ({ ref, campus, category, name, closed: { at: 'T' }, excel: `f-${ref}`, excelDecision: 'Approved', resub: true, ...x });
const prj = (ref, approved, x = {}) => ({ ref, org: ref.slice(0, -4), no: Number(ref.slice(-2)), name: ` Project  ${ref} `, requested: 1000, approved, resub: approved || null, decision: 'Approved', at: 'T', by: 'a@x', ...x });
const sample = () => ({
  ceiling: 1000.5, projects: [prj('CT-OTH-01-P01', 0.1), prj('CT-OTH-01-P02', 0.2), prj('RS-VOL-01-P01', 100), prj('RS-VOL-01-P02', 0), prj('RS-IND-01-P01', 99.7)],
  orgs: [org('CT-OTH-01', 'CT', 'OTH', 'Body'), org('RS-VOL-01', 'RS', 'VOL', 'ชุมนุม A'), org('RS-IND-01', 'RS', 'IND', 'กลุ่มอิสระ B')],
});
const codes = (p, level) => p.checks.filter((c) => c.level === level).map((c) => `${c.code}:${c.ref}`);

test('plan: sums in satang, percentages of the total, 0 baht in words, projects under a body directly', () => {
  const p = buildPlan(sample());
  assert.equal(p.values.total.text, '200.00');
  assert.equal(p.values['total:CT'].text, '0.30');
  assert.equal(p.values['pct:RS'].text, '99.85');
  assert.equal(p.values['group:VOL'].text, '100.00');
  assert.equal(p.values['p:RS-VOL-01-P02'].text, 'ไม่ตั้งงบประมาณ');
  assert.equal(p.values.ceilingText.text, 'หนึ่งพันบาทห้าสิบสตางค์');
  assert.deepEqual(p.lists.CT.map((r) => [r.level, r.key]), [[0, 'g:CT:TUSU'], [1, 'p:CT-OTH-01-P01'], [1, 'p:CT-OTH-01-P02']]);
  assert.deepEqual(p.lists.RS.map((r) => r.level), [0, 1, 2, 2, 0, 1, 2]);
  assert.equal(p.lists.RS[2].name, 'Project RS-VOL-01-P01');
  assert.deepEqual(codes(p, 'block'), []);
});

test('plan: what blocks and what warns', () => {
  const d = sample();
  d.orgs[1].closed = null; d.orgs[2].name = 'ชุมนุม B'; d.orgs[0].excelDecision = '';
  d.orgs.push(org('CT-OTH-05', 'CT', 'OTH', 'No group')); d.projects.push(prj('CT-OTH-05-P01', 5), prj('RS-IND-01-P02', null));
  const p = buildPlan(d, 80060);
  assert.deepEqual(codes(p, 'block'), ['open:RS-VOL-01', 'budget:RS-IND-01-P02', 'group:CT-OTH-05']);
  assert.equal(p.values.total.text, '200.00'); // an organization in no group is not in the total: it blocks instead
  assert.ok(codes(p, 'warn').includes('kind:RS-IND-01'));
  assert.ok(codes(p, 'warn').includes('excelDecision:CT-OTH-01'));
  assert.equal(p.checks.find((c) => c.code === 'over').by, '0.10'); // 200.00 + 800.60 - 1,000.50
  assert.ok(!requiredTags(p).includes('group:AFFAIRS-LP'));
});

test('plan: a difference planted in each source is found; same everywhere is not listed', () => {
  const excel = { 'CT-OTH-01': 0.3, 'RS-VOL-01': 100, 'RS-IND-01': 99.7 };
  assert.deepEqual(compare(buildPlan(sample()), excel), []);
  const site = sample(); site.projects[2].approved = 101;
  assert.deepEqual(compare(buildPlan(site), excel).map((r) => [r.ref, r.why]), [['RS-VOL-01', ['again', 'excel']]]);
  const swap = sample(); swap.projects[0].resub = 0.2; swap.projects[1].resub = 0.1; // the organization's total still agrees
  assert.deepEqual(compare(buildPlan(swap), excel).map((r) => r.why), [['again']]);
  assert.deepEqual(compare(buildPlan(sample()), { ...excel, 'RS-IND-01': null }).map((r) => r.why), [['noExcel']]);
  assert.deepEqual(compare(buildPlan(sample()), { ...excel, 'RS-IND-01': 99 }).map((r) => r.why), [['excel']]);
});

test('plan: the approved total of a Correct Excel Summary tab; another form gives null', () => {
  const head = ['', 'รวม', 'เปลี่ยนแปลง', 'รวม อนุมัติ'];
  assert.equal(excelTotal([['Club'], head, [], ['Total', 50, 10, 40], ['P1', 50, 10, 40]]), 40);
  assert.equal(excelTotal([['Club'], head, ['P1', 50, 10, 40]]), null);
  assert.equal(excelTotal([['Total', 5]]), null);
});

test('plan: a filled file read back: typed over, changed on the site, project removed and added', () => {
  const p = buildPlan(sample());
  const labels = Object.entries(p.values).map(([key, v]) => ({ key, text: v.text, was: v.text.slice(0, 30) }));
  assert.deepEqual(checkLabels(labels, p), { edited: [], stale: [], gone: [], added: [] });
  labels.find((l) => l.key === 'p:RS-VOL-01-P01').text = '999.00 บาท';
  const d = sample(); d.projects[4] = prj('RS-IND-01-P02', 90);
  const c = checkLabels(labels, buildPlan(d));
  assert.deepEqual(c.edited.map((l) => l.key), ['p:RS-VOL-01-P01']);
  assert.ok(c.stale.some((l) => l.key === 'total' && l.now === '190.30'));
  assert.deepEqual([c.gone, c.added], [['p:RS-IND-01-P01'], ['p:RS-IND-01-P02']]);
});

test('budget plan: dates and years are found, amounts are not', () => {
  const found = (s) => datesIn(s).map(([a, b]) => s.slice(a, b));
  assert.deepEqual(found('ระหว่างวันที่ 18 – 30 มิถุนายน พ.ศ. 2569 และ 3 – 13 กรกฎาคม  พ.ศ. 2569'), ['18 – 30 มิถุนายน พ.ศ. 2569', '3 – 13 กรกฎาคม  พ.ศ. 2569']);
  assert.deepEqual(found('ปี พ.ศ..2570.วงเงิน ปีการศึกษา 2569/2570 เดือนเมษายนเป็น'), ['พ.ศ..2570', '2569', '2570', 'เมษายน']);
  assert.deepEqual(found('7 ส.ค. 2569, 26/12/2569, ๑ ตุลาคม ๒๕๖๙'), ['7 ส.ค. 2569', '26/12/2569', '๑ ตุลาคม ๒๕๖๙']);
  assert.deepEqual(found('2,570.00 บาท 12569 คน 2569.50 สำนักงาน ก.พ. RS-IND-14 รอบที่ 1 277 โครงการ'), []);
});

console.log(`${n} passed`);
