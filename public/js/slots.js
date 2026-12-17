// Pitching-slot rules (v2.28, moved out of views/schedule.js so tools/test-client.mjs can check them without a browser).
// A booking: { ref, date 'YYYY-MM-DD', start 'HH:MM', end 'HH:MM', room, link, n }; all times are Bangkok time.

// One booking per organization and time block: [{ ref, date, start, end, room, link, n }], in time order.
export function bookings(orgs) {
  const m = new Map();
  Object.entries(orgs || {}).forEach(([ref, o]) => (o.slots || []).forEach(([date, start, end, room = '', link = '']) => {
    const k = `${ref}|${date}|${start}|${end}`;
    if (m.has(k)) m.get(k).n++; else m.set(k, { ref, date, start, end, room, link, n: 1 });
  }));
  return [...m.values()].sort((a, b) => `${a.date} ${a.start} ${a.ref}`.localeCompare(`${b.date} ${b.start} ${b.ref}`));
}

export const at = (b, t) => Date.parse(`${b.date}T${String(t || '').padStart(5, '0')}:00+07:00`);
export const endOf = (b) => (b.end ? at(b, b.end) : at(b, b.start) + 20 * 60e3);
export const isNow = (b, now) => now >= at(b, b.start) && now < endOf(b);

// The start time of the next pitch (the earliest one not ended yet): its bookings always show their link.
export function firstStart(list, now) {
  const next = list.filter((b) => b.link && endOf(b) > now).map((b) => at(b, b.start)).sort((a, b) => a - b)[0];
  return next ?? null;
}
// The meeting link from 15 minutes before the start until the end, and always for the next pitch.
export function linkOpen(b, now, first) {
  if (!b.link || now >= endOf(b)) return false;
  return at(b, b.start) === first || now >= at(b, b.start) - 15 * 60e3;
}

// Side-by-side lanes for blocks that overlap in one room (v2.28): [{ lane, of }] in the order given. Blocks that touch
// (one ends when the next starts) share a lane; `of` = the lanes of the overlapping group the block is in.
export function lanes(items, mins) {
  const order = items.map((b, i) => i).sort((a, b) => mins(items[a].start) - mins(items[b].start));
  const out = []; let group = []; let groupEnd = -1; const ends = [];
  const close = () => { const of = Math.max(1, ...group.map((i) => out[i].lane + 1)); group.forEach((i) => { out[i].of = of; }); group = []; ends.length = 0; };
  order.forEach((i) => {
    const s = mins(items[i].start); const e = mins(items[i].end);
    if (group.length && s >= groupEnd) close();
    let lane = ends.findIndex((x) => x <= s);
    if (lane < 0) lane = ends.length;
    ends[lane] = e; out[i] = { lane, of: 1 }; group.push(i); groupEnd = Math.max(group.length > 1 ? groupEnd : -1, e);
  });
  if (group.length) close();
  return out;
}
