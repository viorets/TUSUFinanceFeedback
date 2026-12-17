// Pitch schedule (v2.27): every booked pitching time, one section per day, as cards or as a list (the choice is kept on
// this device). Search and Day / Room / Campus filters. Built from boot (orgs[ref].slots = one [date, start, end, room,
// link] per project, from the pitching site's bookings), so one organization's block shows once.
import { tr, locale } from '../i18n.js';
import { $, esc, icon, toast } from '../ui.js';
import { cached, peek } from '../api.js';
import { ORGS, CAMPUSES } from '../masterdata.js';
import { timeLeft, meetLink } from '../project.js';

const F = { q: '', day: '', room: '', campus: '' }; // kept while the site is open
const viewOf = () => (localStorage.getItem('schedView') === 'list' ? 'list' : 'cards');

export async function render(page, ctx) {
  page.innerHTML = `<h1 class="grad">${tr('Pitch schedule', 'ตารางนำเสนอ')}</h1><p class="muted" id="sum">&nbsp;</p>
    <div class="toolbar search-bar"><input type="search" id="q" placeholder="${esc(tr('Search organization name or RefCode', 'ค้นหาชื่อองค์กรหรือรหัส'))}" value="${esc(F.q)}"></div>
    <div class="toolbar fbar sch-bar" role="group" aria-label="${esc(tr('Filters', 'ตัวกรอง'))}"><span class="muted small fbar-k">${icon('sliders', 16)}${tr('Filter', 'กรอง')}</span>
      <select id="fday" aria-label="${esc(tr('Day', 'วัน'))}"></select><select id="froom" aria-label="${esc(tr('Room', 'ห้อง'))}"></select><select id="fcampus" aria-label="${esc(tr('Campus', 'ศูนย์'))}"></select>
      <div class="seg sch-view" role="radiogroup" aria-label="${esc(tr('Show as', 'แสดงแบบ'))}">${[['cards', tr('Cards', 'การ์ด')], ['list', tr('List', 'รายการ')]].map(([k, l]) => `<label><input type="radio" name="schv" value="${k}" ${viewOf() === k ? 'checked' : ''}><span>${l}</span></label>`).join('')}</div>
    </div><div id="days"></div>`;
  let boot = peek('boot');
  const draw = () => boot && paint(page, boot);
  $('#q', page).oninput = (e) => { F.q = e.target.value; draw(); };
  page.addEventListener('change', (e) => {
    const t = e.target;
    if (t.name === 'schv') localStorage.setItem('schedView', t.value);
    else if (t.id === 'fday') F.day = t.value;
    else if (t.id === 'froom') F.room = t.value;
    else if (t.id === 'fcampus') F.campus = t.value;
    else return;
    draw();
  });
  draw();
  try {
    const fresh = await cached('boot');
    if (!boot || JSON.stringify(fresh) !== JSON.stringify(boot)) { boot = fresh; draw(); }
  } catch (e) {
    if (!boot) throw e;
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

const dayName = (d, long = true) => { const x = new Date(`${d}T00:00`); return Number.isNaN(+x) ? d : x.toLocaleDateString(locale(), long ? { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' } : { weekday: 'short', day: 'numeric', month: 'short' }); };
const nProjects = (n) => (n === 1 ? tr('1 project', '1 โครงการ') : tr('{n} projects', '{n} โครงการ', { n }));
const roomOf = (b) => (/^https:/.test(b.room) ? '' : b.room);
const options = (all, list, label) => `<option value="">${esc(all)}</option>${list.map(([v, l]) => `<option value="${esc(v)}">${esc(label ? label(l) : l)}</option>`).join('')}`;

function paint(page, boot) {
  const all = bookings(boot.orgs).filter((b) => !(boot.removed || []).includes(b.ref))
    .map((b) => ({ ...b, org: ORGS.find((x) => x.code === b.ref) || { code: b.ref } }));
  // Filter choices come from the bookings themselves; a choice that no longer exists is dropped.
  const uniq = (f) => [...new Map(all.map((b) => [f(b)[0], f(b)])).values()].filter(([v]) => v);
  const days = uniq((b) => [b.date, b.date]);
  const rooms = uniq((b) => [roomOf(b), roomOf(b)]).sort((a, b) => a[1].localeCompare(b[1]));
  const camps = uniq((b) => [b.org.campus, CAMPUSES.find((c) => c.code === b.org.campus)?.[locale() === 'th-TH' ? 'th' : 'en'] || b.org.campus]);
  [['day', days], ['room', rooms], ['campus', camps]].forEach(([k, l]) => { if (!l.some(([v]) => v === F[k])) F[k] = ''; });
  $('#fday', page).innerHTML = options(tr('All days', 'ทุกวัน'), days, (d) => dayName(d, false));
  $('#froom', page).innerHTML = options(tr('All rooms', 'ทุกห้อง'), rooms);
  $('#fcampus', page).innerHTML = options(tr('All campuses', 'ทุกศูนย์'), camps);
  $('#fday', page).value = F.day; $('#froom', page).value = F.room; $('#fcampus', page).value = F.campus;

  const q = F.q.trim().toLowerCase();
  const list = all.filter((b) => (!F.day || b.date === F.day) && (!F.room || roomOf(b) === F.room) && (!F.campus || b.org.campus === F.campus)
    && (!q || `${b.ref} ${b.org.en || ''} ${b.org.th || ''}`.toLowerCase().includes(q)));
  const shown = [...new Set(list.map((b) => b.date))];
  $('#sum', page).textContent = all.length
    ? tr('{b} of {a} bookings · {d} days', '{b} จาก {a} การจอง · {d} วัน', { b: list.length, a: all.length, d: shown.length }) : '';
  if (!list.length) {
    $('#days', page).innerHTML = `<div class="empty">${icon('clock', 28)}<p>${all.length ? tr('No bookings match these filters.', 'ไม่มีการจองที่ตรงกับตัวกรอง') : tr('No pitching times booked yet.', 'ยังไม่มีการจองเวลานำเสนอ')}</p></div>`;
    return;
  }
  const asList = viewOf() === 'list';
  $('#days', page).innerHTML = shown.map((d) => {
    const items = list.filter((b) => b.date === d);
    const head = `<h2>${esc(dayName(d))} <span class="muted">· ${tr('{n} bookings', '{n} การจอง', { n: items.length })}</span></h2>`;
    if (asList) {
      return `<section class="sch-day">${head}<div class="group scroll-x"><table class="grid-table sch-table"><thead><tr><th>${tr('Time', 'เวลา')}</th><th>${tr('Organization', 'องค์กร')}</th>
        <th>${tr('Projects', 'โครงการ')}</th><th>${tr('Room', 'ห้อง')}</th><th>${tr('Time left', 'เหลือเวลา')}</th><th>${tr('Meeting link', 'ลิงก์ประชุม')}</th></tr></thead><tbody>${items.map((b) => `
        <tr><td class="num nowrap"><b>${esc(b.start)}${b.end ? `–${esc(b.end)}` : ''}</b></td>
        <td><a href="#/org/${encodeURIComponent(b.ref)}/pitching">${esc(b.org.en || b.ref)}</a><small class="muted mono block">${esc(b.ref)}</small></td>
        <td class="num">${b.n}</td><td class="small">${esc(roomOf(b)) || '<span class="muted">—</span>'}</td>
        <td class="small">${esc(timeLeft(b)) || '<span class="muted">—</span>'}</td><td class="small">${meetLink(b, '<span class="muted">—</span>')}</td></tr>`).join('')}</tbody></table></div></section>`;
    }
    return `<section class="sch-day">${head}<div class="sch-grid">${items.map((b) => {
      const left = timeLeft(b);
      return `<a class="sch-card" href="#/org/${encodeURIComponent(b.ref)}/pitching">
        <b class="num sch-time">${esc(b.start)}${b.end ? `–${esc(b.end)}` : ''}</b>
        <span class="sch-org">${esc(b.org.en || b.ref)}</span>
        <small class="muted mono">${esc(b.ref)} · ${nProjects(b.n)}</small>
        ${roomOf(b) ? `<small class="sch-room">${icon('user', 14)}${esc(roomOf(b))}</small>` : ''}
        ${left ? `<span class="pill blue">${esc(left)}</span>` : ''}
      </a>`;
    }).join('')}</div></section>`;
  }).join('');
}
