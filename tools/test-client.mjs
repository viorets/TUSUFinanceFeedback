// Page rule checks (v2.28): node tools/test-client.mjs
// The pitching-slot rules in public/js/slots.js: grouping, the 15-minute link rule, the next pitch, overview lanes.
import assert from 'node:assert/strict';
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

console.log(`${n} passed`);
