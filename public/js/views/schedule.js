// Pitch schedule (v2.27): every booked pitching time as a card, one section per day. Built from boot (orgs[ref].slots
// = one [date, start, end, room, link] per project, from the Schedule Sheet), so one organization's block shows once.
import { tr, locale } from '../i18n.js';
import { $, esc, icon, toast } from '../ui.js';
import { cached, peek } from '../api.js';
import { ORGS } from '../masterdata.js';
import { timeLeft } from '../project.js';

export async function render(page, ctx) {
  page.innerHTML = `<h1 class="grad">${tr('Pitch schedule', 'ตารางนำเสนอ')}</h1><p class="muted" id="sum">&nbsp;</p><div id="days"></div>`;
  const kept = peek('boot');
  if (kept) paint(page, kept);
  try {
    const fresh = await cached('boot');
    if (!kept || JSON.stringify(fresh) !== JSON.stringify(kept)) paint(page, fresh);
  } catch (e) {
    if (!kept) throw e;
    toast(e.message, 'bad');
  }
}

// One booking per organization and time block: [{ ref, date, start, end, room, link, n }], in time order.
export function bookings(orgs) {
  const m = new Map();
  Object.entries(orgs || {}).forEach(([ref, o]) => (o.slots || []).forEach(([date, start, end, room = '', link = '']) => {
    const k = `${ref}|${date}|${start}|${end}`;
    if (m.has(k)) m.get(k).n++; else m.set(k, { ref, date, start, end, room, link, n: 1 });
  }));
  return [...m.values()].sort((a, b) => `${a.date} ${a.start} ${a.ref}`.localeCompare(`${b.date} ${b.start} ${b.ref}`));
}

function paint(page, boot) {
  const list = bookings(boot.orgs).filter((b) => !(boot.removed || []).includes(b.ref));
  const days = [...new Set(list.map((b) => b.date))];
  $('#sum', page).textContent = list.length
    ? tr('{b} bookings · {d} days', '{b} การจอง · {d} วัน', { b: list.length, d: days.length }) : '';
  if (!list.length) {
    $('#days', page).innerHTML = `<div class="empty">${icon('clock', 28)}<p>${tr('No pitching times booked yet.', 'ยังไม่มีการจองเวลานำเสนอ')}</p></div>`;
    return;
  }
  const dayName = (d) => { const x = new Date(`${d}T00:00`); return Number.isNaN(+x) ? d : x.toLocaleDateString(locale(), { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }); };
  $('#days', page).innerHTML = days.map((d) => {
    const items = list.filter((b) => b.date === d);
    return `<section class="sch-day"><h2>${esc(dayName(d))} <span class="muted">· ${tr('{n} bookings', '{n} การจอง', { n: items.length })}</span></h2>
      <div class="sch-grid">${items.map((b) => {
        const o = ORGS.find((x) => x.code === b.ref);
        const left = timeLeft(b);
        return `<a class="sch-card" href="#/org/${encodeURIComponent(b.ref)}/pitching">
          <b class="num sch-time">${esc(b.start)}${b.end ? `–${esc(b.end)}` : ''}</b>
          <span class="sch-org">${esc(o?.en || b.ref)}</span>
          <small class="muted mono">${esc(b.ref)} · ${(b.n === 1 ? tr('1 project', '1 โครงการ') : tr('{n} projects', '{n} โครงการ', { n: b.n }))}</small>
          ${b.room && !/^https:/.test(b.room) ? `<small class="sch-room">${icon('user', 14)}${esc(b.room)}</small>` : ''}
          ${left ? `<span class="pill blue">${esc(left)}</span>` : ''}
        </a>`;
      }).join('')}</div></section>`;
  }).join('');
}
