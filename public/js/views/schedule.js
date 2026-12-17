// Pitch schedule (v2.27): every booked pitching time, one section per day, as cards or as a list (the choice is kept on
// this device). Search and Day / Campus / Category filters (the room, = the committee, follows from campus + category and is the meeting link's text). Built from boot (orgs[ref].slots = one [date, start, end, room,
// link] per project, from the pitching site's bookings), so one organization's block shows once.
import { tr, locale } from '../i18n.js';
import { $, esc, icon, toast } from '../ui.js';
import { cached, peek } from '../api.js';
import { ORGS, CAMPUSES, CATEGORIES } from '../masterdata.js';
import { timeLeft } from '../project.js';

const F = { q: '', day: '', campus: '', cat: '' }; // kept while the site is open
const viewOf = () => (localStorage.getItem('schedView') === 'list' ? 'list' : 'cards');

export async function render(page, ctx) {
  page.innerHTML = `<h1 class="grad">${tr('Pitch schedule', 'ตารางนำเสนอ')}</h1><p class="muted" id="sum">&nbsp;</p>
    <div class="toolbar search-bar"><input type="search" id="q" placeholder="${esc(tr('Search organization name or RefCode', 'ค้นหาชื่อองค์กรหรือรหัส'))}" value="${esc(F.q)}"></div>
    <div class="toolbar fbar sch-bar" role="group" aria-label="${esc(tr('Filters', 'ตัวกรอง'))}"><span class="muted small fbar-k">${icon('sliders', 16)}${tr('Filter', 'กรอง')}</span>
      <select id="fday" aria-label="${esc(tr('Day', 'วัน'))}"></select><select id="fcampus" aria-label="${esc(tr('Campus', 'ศูนย์'))}"></select><select id="fcat" aria-label="${esc(tr('Category', 'หมวด'))}"></select>
      <div class="seg sch-view" role="radiogroup" aria-label="${esc(tr('Show as', 'แสดงแบบ'))}">${[['cards', tr('Cards', 'การ์ด')], ['list', tr('List', 'รายการ')]].map(([k, l]) => `<label><input type="radio" name="schv" value="${k}" ${viewOf() === k ? 'checked' : ''}><span>${l}</span></label>`).join('')}</div>
    </div><div id="days"></div>`;
  let boot = peek('boot');
  const draw = () => boot && paint(page, boot);
  $('#q', page).oninput = (e) => { F.q = e.target.value; draw(); };
  page.addEventListener('change', (e) => {
    const t = e.target;
    if (t.name === 'schv') localStorage.setItem('schedView', t.value);
    else if (t.id === 'fday') F.day = t.value;
    else if (t.id === 'fcampus') F.campus = t.value;
    else if (t.id === 'fcat') F.cat = t.value;
    else if (t.name === 'ovday') ovDay = t.value;
    else return;
    draw();
  });
  // An overview block jumps to its booking's card or list row (v2.27), not to the organization page.
  page.addEventListener('click', (e) => {
    const go = e.target.closest('[data-goto]');
    if (!go) return;
    e.preventDefault();
    const el = document.getElementById(go.dataset.goto);
    if (!el) return;
    el.scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'center' });
    el.classList.remove('flash'); void el.offsetWidth; el.classList.add('flash');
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
  const camps = uniq((b) => [b.org.campus, CAMPUSES.find((c) => c.code === b.org.campus)?.[locale() === 'th-TH' ? 'th' : 'en'] || b.org.campus]);
  const lang = locale() === 'th-TH' ? 'th' : 'en';
  const cats = uniq((b) => [b.org.category, CATEGORIES.find((c) => c.code === b.org.category)?.[lang] || b.org.category]).sort((a, b) => a[1].localeCompare(b[1]));
  const campName = new Map(camps); const catName = new Map(cats);
  const tags = (b) => [campName.get(b.org.campus), catName.get(b.org.category)];
  [['day', days], ['campus', camps], ['cat', cats]].forEach(([k, l]) => { if (!l.some(([v]) => v === F[k])) F[k] = ''; });
  $('#fday', page).innerHTML = options(tr('All days', 'ทุกวัน'), days, (d) => dayName(d, false));
  $('#fcampus', page).innerHTML = options(tr('All campuses', 'ทุกศูนย์'), camps);
  $('#fcat', page).innerHTML = options(tr('All categories', 'ทุกหมวด'), cats);
  $('#fcat', page).value = F.cat;
  $('#fday', page).value = F.day; $('#fcampus', page).value = F.campus;

  const q = F.q.trim().toLowerCase();
  const list = all.filter((b) => (!F.day || b.date === F.day) && (!F.campus || b.org.campus === F.campus) && (!F.cat || b.org.category === F.cat)
    && (!q || `${b.ref} ${b.org.en || ''} ${b.org.th || ''}`.toLowerCase().includes(q)));
  const shown = [...new Set(list.map((b) => b.date))];
  $('#sum', page).textContent = all.length
    ? tr('{b} of {a} bookings · {d} days', '{b} จาก {a} การจอง · {d} วัน', { b: list.length, a: all.length, d: shown.length }) : '';
  if (!list.length) {
    $('#days', page).innerHTML = `<div class="empty">${icon('clock', 28)}<p>${all.length ? tr('No bookings match these filters.', 'ไม่มีการจองที่ตรงกับตัวกรอง') : tr('No pitching times booked yet.', 'ยังไม่มีการจองเวลานำเสนอ')}</p></div>`;
    return;
  }
  const asList = viewOf() === 'list';
  const now = Date.now();
  const first = firstStart(all, now);
  $('#days', page).innerHTML = overview(list, shown, now)
    + `<p class="sch-note">${icon('clock', 16)}<span>${tr(
    'Each time shows how long until that pitch starts. Meeting links open 15 minutes before a pitch starts and stay until it ends; the next pitch’s link is always shown.',
    'เวลาบนแต่ละรายการคือเวลาที่เหลือก่อนเริ่มนำเสนอ ลิงก์ประชุมจะแสดง 15 นาทีก่อนเริ่มและแสดงจนจบการนำเสนอ ส่วนการนำเสนอถัดไปจะแสดงลิงก์เสมอ')}</span></p>`
    + shown.map((d) => {
      const items = list.filter((b) => b.date === d);
      const head = `<h2>${esc(dayName(d))} <span class="muted">· ${tr('{n} bookings', '{n} การจอง', { n: items.length })}</span></h2>`;
      if (asList) {
        return `<section class="sch-day">${head}<div class="sch-glass scroll-x"><table class="grid-table sch-table"><thead><tr><th>${tr('Time', 'เวลา')}</th><th>${tr('Organization', 'องค์กร')}</th>
          <th>${tr('Campus · Category', 'ศูนย์ · หมวด')}</th><th class="r">${tr('Projects', 'โครงการ')}</th><th>${tr('Starts in', 'เริ่มในอีก')}</th><th>${tr('Meeting link', 'ลิงก์ประชุม')}</th></tr></thead><tbody>${items.map((b) => `
          <tr id="${esc(bkId(b))}"><td class="num"><b>${esc(b.start)}${b.end ? `–${esc(b.end)}` : ''}</b></td>
          <td class="sch-orgcell"><span class="mono muted">${esc(b.ref)}</span> <a href="#/org/${encodeURIComponent(b.ref)}/pitching" title="${esc(b.org.en || b.ref)}">${esc(b.org.en || b.ref)}</a></td>
          <td class="small">${esc(tags(b).filter(Boolean).join(' · ')) || '<span class="muted">—</span>'}</td><td class="r num">${b.n}</td>
          <td>${status(b, now)}</td><td>${joinLink(b, now, first) || closed(b, now)}</td></tr>`).join('')}</tbody></table></div></section>`;
      }
      return `<section class="sch-day">${head}<div class="sch-grid">${items.map((b) => `
        <article class="sch-card${isNow(b, now) ? ' live' : ''}" id="${esc(bkId(b))}">
          <div class="sch-top"><b class="num sch-time">${esc(b.start)}${b.end ? `–${esc(b.end)}` : ''}</b>${status(b, now)}</div>
          <a class="sch-org" href="#/org/${encodeURIComponent(b.ref)}/pitching">${esc(b.org.en || b.ref)}</a>
          <div class="sch-meta"><span class="mono">${esc(b.ref)}</span><span>${nProjects(b.n)}</span></div>
          <div class="sch-tags">${tags(b).filter(Boolean).map((t) => `<span class="pill">${esc(t)}</span>`).join('')}</div>
          <div class="sch-foot">${joinLink(b, now, first, true) || closed(b, now)}</div>
        </article>`).join('')}</div></section>`;
    }).join('');
  clearInterval(tick);
  tick = setInterval(() => { if (!page.isConnected) clearInterval(tick); else paint(page, boot); }, 60e3); // links open on time
}

let tick = 0;
const bkId = (b) => `bk-${b.ref}-${b.date}-${b.start.replace(':', '')}`;
let ovDay = ''; // the overview's day when no Day filter is set

// Overview (v2.27): one day as a timeline, a column per room (committee), each booking a block at its time, like the
// pitching site's Booking schedule. Today first when it has bookings; a line marks now.
const mins = (t) => Number(t.slice(0, 2)) * 60 + Number(t.slice(3, 5));
const hhmm = (m) => `${String(Math.floor(m / 60)).padStart(2, '0')}:${String(m % 60).padStart(2, '0')}`;
function overview(list, days, now) {
  if (!days.length) return '';
  const today = new Date(now + 7 * 36e5).toISOString().slice(0, 10); // Bangkok date
  if (!days.includes(ovDay)) ovDay = days.includes(today) ? today : days[0];
  const day = days.length === 1 ? days[0] : ovDay;
  const items = list.filter((b) => b.date === day && b.end);
  if (!items.length) return '';
  const rooms = [...new Set(items.map((b) => roomOf(b) || '—'))].sort((a, b) => a.localeCompare(b));
  const lo = Math.floor(Math.min(...items.map((b) => mins(b.start))) / 30) * 30;
  const hi = Math.ceil(Math.max(...items.map((b) => mins(b.end))) / 30) * 30;
  const PX = 2.8; // px per minute: a 15-minute booking still shows its name
  const y = (m) => Math.round((m - lo) * PX);
  const ticks = []; for (let m = lo; m <= hi; m += 30) ticks.push(m);
  const nowM = day === today ? Math.round(((now / 6e4) + 420) % 1440) : -1;
  const line = nowM >= lo && nowM <= hi ? `<div class="ov-now" style="top:${y(nowM)}px"></div>` : '';
  const pick = days.length > 1 ? `<div class="seg ov-days" role="radiogroup" aria-label="${esc(tr('Day', 'วัน'))}">${days.map((d) => `<label><input type="radio" name="ovday" value="${esc(d)}" ${d === day ? 'checked' : ''}><span>${esc(dayName(d, false))}</span></label>`).join('')}</div>` : '';
  return `<section class="sch-ov"><div class="ov-head"><h2>${tr('Overview', 'ภาพรวม')} <span class="muted">· ${esc(dayName(day))}</span></h2>${pick}</div>
    <div class="sch-glass ov-wrap"><div class="ov-grid" style="--cols:${rooms.length}">
      <div class="ov-corner"></div>${rooms.map((r) => { const n = items.filter((b) => (roomOf(b) || '—') === r).length;
        return `<div class="ov-room"><b title="${esc(r)}">${esc(r)}</b><small class="muted">${tr('{n} booked', 'จอง {n}', { n })}</small></div>`; }).join('')}
      <div class="ov-axis" style="height:${y(hi)}px">${ticks.map((m) => `<span style="top:${y(m)}px">${hhmm(m)}</span>`).join('')}</div>
      ${rooms.map((r) => `<div class="ov-col" style="height:${y(hi)}px">${ticks.map((m) => `<i style="top:${y(m)}px"></i>`).join('')}${line}
        ${items.filter((b) => (roomOf(b) || '—') === r).map((b) => `<a class="ov-block${mins(b.end) - mins(b.start) < 30 ? ' short' : ''}${isNow(b, now) ? ' live' : now >= endOf(b) ? ' done' : ''}" href="#/schedule" data-goto="${esc(bkId(b))}"
          style="top:${y(mins(b.start)) + 2}px;height:${Math.max(y(mins(b.end)) - y(mins(b.start)) - 4, 18)}px" title="${esc(`${b.start}–${b.end} · ${b.org.en || b.ref} · ${b.ref}`)}">
          <b>${esc(b.org.en || b.ref)}</b><small>${esc(b.start)}–${esc(b.end)} · ${nProjects(b.n)}</small></a>`).join('')}</div>`).join('')}
    </div></div></section>`;
}
const at = (b, t) => Date.parse(`${b.date}T${String(t || '').padStart(5, '0')}:00+07:00`); // slot times are Bangkok time
const endOf = (b) => (b.end ? at(b, b.end) : at(b, b.start) + 20 * 60e3);
const isNow = (b, now) => now >= at(b, b.start) && now < endOf(b);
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
const opensAt = (b) => { const m = (Number(b.start.slice(0, 2)) * 60 + Number(b.start.slice(3, 5)) - 15 + 1440) % 1440; return `${String(Math.floor(m / 60)).padStart(2, '0')}:${String(m % 60).padStart(2, '0')}`; };
const joinLink = (b, now, first, button) => (linkOpen(b, now, first)
  ? `<a class="${button ? 'btn primary sch-join' : 'sch-joinlink'}" href="${esc(b.link)}" target="_blank" rel="noopener" title="${esc(tr('Join meeting', 'เข้าร่วมประชุม'))}">${icon('ext', 15)}${esc(roomOf(b) || tr('Join meeting', 'เข้าร่วมประชุม'))}</a>` : '');
// The start of the next pitch across all organizations, from this device's copy of boot (null = none known: then only
// the 15-minute window opens links). My projects and the Pitching tab use it, so all pages open the same links.
export function nextStart(now = Date.now()) {
  const b = peek('boot');
  return b ? firstStart(bookings(b.orgs), now) : null;
}
// The meeting-link cell (also My projects): the link while it is open, else when it opens.
export const linkCell = (b, now, first) => joinLink(b, now, first) || closed(b, now);
// Instead of a link: when it opens, or why there is none.
const closed = (b, now) => `<span class="muted small sch-closed">${icon('clock', 14)}${!b.link ? tr('No meeting link', 'ไม่มีลิงก์ประชุม')
  : now >= endOf(b) ? tr('Pitch ended', 'นำเสนอจบแล้ว') : tr('Link opens at {t}', 'ลิงก์เปิดเวลา {t}', { t: opensAt(b) })}</span>`;
// "Starts in 9 hours" / "Pitching now" / "Pitched".
function status(b, now) {
  const left = timeLeft(b, now);
  if (!left) return '';
  if (isNow(b, now)) return `<span class="pill green">${tr('Pitching now', 'กำลังนำเสนอ')}</span>`;
  if (now >= endOf(b)) return `<span class="pill">${esc(left)}</span>`;
  return `<span class="pill blue">${tr('Starts in {t}', 'เริ่มในอีก {t}', { t: left })}</span>`;
}
