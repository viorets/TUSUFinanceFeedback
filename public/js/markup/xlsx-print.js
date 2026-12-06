// Excel editor > Print / PDF: which sheets (this one, all, some, or the selected cells), the paper, portrait or
// landscape, how a sheet fits the page (actual size, all columns on one page, all rows, the whole sheet, or a scale),
// the margins and gridlines, with a live preview of the pages. Print opens the browser's print window, where
// "Save as PDF" makes the PDF. The pages are laid out here, as Excel does (columns and rows split down, then over;
// title rows repeat; manual row breaks kept), so every browser prints the same pages. The first settings come from the
// sheet's own Page Setup in the file.
import { addr, cellCss, parseRange, shownText } from './xlsx-core.js';

const PX_MM = 96 / 25.4; const PX_IN = 96;
const PAPER = { a4: [210, 297, 'A4'], a3: [297, 420, 'A3'], letter: [215.9, 279.4, 'Letter'], legal: [215.9, 355.6, 'Legal'] };
const PAPER_CODE = { 9: 'a4', 8: 'a3', 1: 'letter', 5: 'legal' };
const MARGINS = { normal: [0.75, 0.7, 'Normal'], narrow: [0.75, 0.25, 'Narrow'], wide: [1, 1, 'Wide'] }; // [top and bottom, left and right] in inches, as Excel's presets
const FITS = [['actual', 'Actual size (100%)'], ['cols', 'Fit all columns on one page'], ['rows', 'Fit all rows on one page'], ['page', 'Fit sheet on one page'], ['scale', 'Custom scale']];
const PREVIEW_PAGES = 20;
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const sum = (a, b, f) => { let t = 0; for (let i = a; i <= b; i++) t += f(i); return t; };
const last = new WeakMap(); // workbook -> the settings used last, for the next print of the same file

// ---------- one sheet: sizes, merges, what prints ----------
function sheetModel(s, { valueOf, theme, hiddenRows, autoHeight }) {
  const dW = Math.round((s.properties.defaultColWidth || 8.43) * 7 + 5); const dH = Math.round((s.properties.defaultRowHeight || 15) * 4 / 3);
  const cw = new Map(); const rh = new Map();
  const colW = (c) => { if (!cw.has(c)) { const col = s.getColumn(c); cw.set(c, col.hidden ? 0 : col.width ? Math.round(col.width * 7 + 5) : dW); } return cw.get(c); };
  const rowH = (r) => {
    if (!rh.has(r)) {
      const row = s.findRow(r);
      let h = row?.hidden || hiddenRows?.has(r) ? 0 : row?.height ? Math.round(row.height * 4 / 3) : dH;
      if (h && row && !row.height) h = Math.max(h, autoHeight(row, new Proxy({}, { get: (_, c) => colW(+c) }), s));
      rh.set(r, h);
    }
    return rh.get(r);
  };
  const merges = Object.values(s._merges || {}).map((m) => m.model || m).filter((m) => m.top != null).map((m) => ({ r1: m.top, c1: m.left, r2: m.bottom, c2: m.right }));
  const covered = new Map(); merges.forEach((m) => { for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) covered.set(`${r}:${c}`, m); });
  const shows = (cell) => (cell.value != null && cell.value !== '') || (cell.fill?.type === 'pattern' && cell.fill.pattern && cell.fill.pattern !== 'none') || Object.values(cell.border || {}).some((b) => b?.style);
  // Excel prints the used range: from the first to the last cell that shows something (a value, a fill or a border).
  function used() {
    let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
    const take = (r, c) => { r1 = Math.min(r1, r); c1 = Math.min(c1, c); r2 = Math.max(r2, r); c2 = Math.max(c2, c); };
    s.eachRow({ includeEmpty: true }, (row, r) => row.eachCell({ includeEmpty: true }, (cell, c) => { if (shows(cell)) take(r, c); }));
    merges.forEach((m) => { take(m.r1, m.c1); take(m.r2, m.c2); });
    return r2 ? { r1, c1, r2, c2 } : null;
  }
  const ps = s.pageSetup || {};
  const area = parseRange(String(ps.printArea || '').split(',')[0].replace(/^.*!/, '')); // the first area, if the file sets one
  const tm = /^\$?(\d+):\$?(\d+)$/.exec(String(ps.printTitlesRow || '').replace(/^.*!/, ''));
  const breaks = new Set((s.rowBreaks || []).map((b) => +b.id).filter(Boolean)); // a manual break: a new page after that row
  const value = (cell) => valueOf(s, cell);
  return { s, colW, rowH, merges, covered, used, area, titles: tm ? [+tm[1], +tm[2]] : null, breaks, value, theme };
}

// ---------- pages ----------
// The scale and the pages of one sheet: [{ rows: [r…], cols: [c…], titles: [r…] }], in Excel's order.
function paginate(m, range, o) {
  const [pw, ph] = paperPx(o); const [mv, mh] = MARGINS[o.margins];
  const aw0 = pw - 2 * mh * PX_IN; const ah0 = ph - 2 * mv * PX_IN;
  const totalW = sum(range.c1, range.c2, m.colW); const totalH = sum(range.r1, range.r2, m.rowH);
  let k = o.fit === 'scale' ? o.scale / 100 : 1;
  if (o.fit === 'cols' || o.fit === 'page') k = Math.min(k, aw0 / totalW);
  if (o.fit === 'rows' || o.fit === 'page') k = Math.min(k, ah0 / totalH);
  k = Math.max(0.1, Math.min(4, k)); if (o.fit !== 'actual' && o.fit !== 'scale') k *= 0.998; // rounding: never one pixel over
  const aw = aw0 / k; const ah = ah0 / k;
  const split = (a, b, size, room, firstRoom = room, brk = null) => {
    const groups = []; let cur = []; let used = 0; let cap = firstRoom;
    for (let i = a; i <= b; i++) {
      const z = size(i);
      if (cur.length && used + z > cap) { groups.push(cur); cur = []; used = 0; cap = room; }
      cur.push(i); used += z;
      if (brk?.has(i) && i < b) { groups.push(cur); cur = []; used = 0; cap = room; }
    }
    if (cur.length) groups.push(cur);
    return groups;
  };
  const cols = split(range.c1, range.c2, m.colW, aw);
  // Title rows repeat at the top of every page that starts below them (if they leave room for the sheet).
  const t = m.titles && m.titles[1] < range.r2 ? m.titles : null; const tH = t ? sum(t[0], t[1], m.rowH) : 0;
  const useT = t && tH < ah * 0.5;
  const fitAll = o.fit === 'rows' || o.fit === 'page';
  const rows = split(range.r1, range.r2, m.rowH, useT ? ah - tH : ah, ah, fitAll ? null : m.breaks);
  // A page whose first row is below the titles gets them; the first page has them as its own rows.
  const tRows = useT ? Array.from({ length: t[1] - t[0] + 1 }, (_, i) => t[0] + i) : [];
  const pages = [];
  const page = (rg, cg) => ({ rows: rg, cols: cg, titles: useT && rg[0] > t[1] ? tRows : [] });
  if (o.order === 'overThenDown') rows.forEach((rg) => cols.forEach((cg) => pages.push(page(rg, cg))));
  else cols.forEach((cg) => rows.forEach((rg) => pages.push(page(rg, cg))));
  return { k, pages, aw0, ah0 };
}
const paperPx = (o) => { const [w, h] = PAPER[o.paper]; const a = [w * PX_MM, h * PX_MM]; return o.landscape ? [a[1], a[0]] : a; };

// One page as HTML: its cells placed as on the sheet, scaled, inside the margins. Scaled with zoom, not transform:
// Chrome shrinks the whole printout to fit a transformed box's unscaled width.
function pageHtml(m, pg, k, o, centre) {
  const { colW, rowH, covered } = m;
  const rowsAll = [...pg.titles, ...pg.rows]; const cols = pg.cols;
  const xs = new Map(); let x = 0; cols.forEach((c) => { xs.set(c, x); x += colW(c); }); const W = x;
  const ys = new Map(); let y = 0; rowsAll.forEach((r) => { ys.set(r, y); y += rowH(r); }); const H = y;
  // A merged cell that starts on an earlier page shows its part here: its corner is placed before the page edge.
  const xOf = (c) => (xs.has(c) ? xs.get(c) : -sum(c, cols[0] - 1, colW));
  const yOf = (r) => (ys.has(r) ? ys.get(r) : ys.get(pg.rows[0]) - sum(r, pg.rows[0] - 1, rowH));
  const out = [];
  if (o.grid) {
    cols.forEach((c) => { if (colW(c)) out.push(`<i class="gl" style="left:${xs.get(c)}px;top:0;width:1px;height:${H}px"></i>`); });
    out.push(`<i class="gl" style="left:${W - 1}px;top:0;width:1px;height:${H}px"></i>`);
    rowsAll.forEach((r) => { if (rowH(r)) out.push(`<i class="gl" style="left:0;top:${ys.get(r)}px;width:${W}px;height:1px"></i>`); });
    out.push(`<i class="gl" style="left:0;top:${H - 1}px;width:${W}px;height:1px"></i>`);
  }
  const cell = (r, c, w, h, spill = 0) => {
    const ce = m.s.findCell(r, c); if (!ce) return;
    const val = m.value(ce); const text = shownText(ce, val); const css = cellCss(ce, m.theme, val);
    if (!text && !/background:|border-/.test(css)) return;
    out.push(`<div class="c${spill ? ' sp' : ''}" style="left:${xOf(c)}px;top:${yOf(r)}px;width:${w}px;height:${h}px;${css}"><span${spill ? ` style="max-width:${spill}px"` : ''}>${esc(text)}</span></div>`);
  };
  const done = new Set();
  rowsAll.forEach((r) => {
    if (!rowH(r)) return;
    cols.forEach((c) => {
      if (!colW(c)) return;
      const mg = covered.get(`${r}:${c}`);
      if (mg) { // drawn once, from its top-left corner, even when that corner is on another page
        const key = `${mg.r1}:${mg.c1}:${pg.titles.includes(r) ? 't' : 'b'}`; if (done.has(key)) return; done.add(key);
        cell(mg.r1, mg.c1, sum(mg.c1, mg.c2, colW), sum(mg.r1, mg.r2, rowH));
        return;
      }
      // Text in a left-aligned cell runs on over the empty cells to its right, as in Excel.
      const ce = m.s.findCell(r, c); let spill = 0;
      if (ce && !ce.alignment?.wrapText && [undefined, 'general', 'left'].includes(ce.alignment?.horizontal)) {
        const v = m.value(ce);
        if (typeof v === 'string' || (v && typeof v === 'object' && v.richText)) {
          let w = colW(c);
          for (let i = cols.indexOf(c) + 1; i < cols.length; i++) {
            const n = m.s.findCell(r, cols[i]);
            if ((n && n.value != null && n.value !== '') || covered.has(`${r}:${cols[i]}`)) break;
            w += colW(cols[i]);
          }
          if (w > colW(c)) spill = w - 9; // less the cell's padding
        }
      }
      cell(r, c, colW(c), rowH(r), spill);
    });
  });
  const [pw, ph] = paperPx(o); const [mv, mh] = MARGINS[o.margins];
  const left = mh * PX_IN + (centre.h ? Math.max(0, (pw - 2 * mh * PX_IN - W * k) / 2) : 0);
  const top = mv * PX_IN + (centre.v ? Math.max(0, (ph - 2 * mv * PX_IN - H * k) / 2) : 0);
  return `<section class="pg"><div class="pw" style="left:${left.toFixed(2)}px;top:${top.toFixed(2)}px"><div class="pc" style="width:${W}px;height:${H}px;zoom:${k.toFixed(4)}">${out.join('')}</div></div></section>`;
}

// The whole print: every chosen sheet's pages. Resolves { html, pages, perSheet: [[name, n]] }.
function build(ctx, o, limit = Infinity) {
  const jobs = [];
  if (o.what === 'sel') jobs.push({ s: ctx.active, range: ctx.selection });
  else {
    const list = o.what === 'this' ? [ctx.active] : o.what === 'all' ? ctx.wb.worksheets.filter((s) => s.state !== 'hidden' && s.state !== 'veryHidden') : ctx.wb.worksheets.filter((s) => o.sheets.has(s.name));
    list.forEach((s) => jobs.push({ s, range: null }));
  }
  const body = []; const perSheet = []; let n = 0;
  for (const j of jobs) {
    const m = sheetModel(j.s, { valueOf: ctx.valueOf, theme: ctx.theme, hiddenRows: ctx.hiddenRows(j.s), autoHeight: ctx.autoHeight });
    let range = j.range || m.area || m.used();
    if (range && j.range) { const u = m.used(); if (u) range = { r1: range.r1, c1: range.c1, r2: Math.min(range.r2, Math.max(u.r2, range.r1)), c2: Math.min(range.c2, Math.max(u.c2, range.c1)) }; }
    if (!range) { perSheet.push([j.s.name, 0]); continue; }
    const ps = j.s.pageSetup || {};
    const { k, pages } = paginate(m, range, { ...o, order: ps.pageOrder });
    perSheet.push([j.s.name, pages.length]);
    for (const pg of pages) {
      n++; if (n > limit) continue;
      if (limit !== Infinity) body.push(`<p class="lbl">${esc(j.s.name)} · page ${n}</p>`);
      body.push(pageHtml(m, pg, k, o, { h: !!ps.horizontalCentered, v: !!ps.verticalCentered }));
    }
  }
  return { body: body.join(''), pages: n, perSheet };
}

function docHtml(body, o, title, pz = 1) {
  const [w, h] = PAPER[o.paper]; const [W, H] = o.landscape ? [h, w] : [w, h];
  const base = new URL('.', document.baseURI).href;
  return `<!doctype html><html lang="th" style="--pz:${pz}"><head><meta charset="utf-8"><title>${esc(title)}</title><base href="${base}">
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@400;700&family=Sarabun:ital,wght@0,400;0,700;1,400;1,700&display=swap" rel="stylesheet">
<link rel="stylesheet" href="css/markup.css">
<style>
@page{size:${W}mm ${H}mm;margin:0}
html,body{margin:0;padding:0;background:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.pg{position:relative;box-sizing:border-box;width:${W}mm;height:${H - 0.5}mm;overflow:hidden;background:#fff;break-after:page;page-break-after:always}
.pg:last-child{break-after:auto;page-break-after:auto}
.pw{position:absolute}
.pc{position:relative;overflow:hidden;font-family:Calibri,"Segoe UI","Noto Sans Thai",sans-serif;font-size:11pt;color:#000}
.c{position:absolute;box-sizing:border-box;display:flex;align-items:flex-end;padding:1px 4px;overflow:hidden;white-space:pre;line-height:1.25;background-clip:padding-box}
.c>span{min-width:0;overflow:hidden}
.c.sp{overflow:visible;z-index:1}
.c.sp>span{flex:none}
.gl{position:absolute;background:#c8c8c8}
.lbl{display:none}
@media screen{
  body{background:#dfe6ea;padding:10px 0 4px}
  .pg{margin:0 auto 6px;zoom:var(--pz,1);box-shadow:0 1px 4px rgba(0,0,0,.25)}
  .lbl{display:block;margin:0 0 4px;text-align:center;font:12px/1.3 system-ui,sans-serif;color:#3d5a6c}
}
</style></head><body>${body}</body></html>`;
}

// ---------- the dialog ----------
// ctx: { wb, active (sheet), selection ({ r1, c1, r2, c2 } or null), valueOf(s, cell), theme, hiddenRows(s), autoHeight,
// status(text) }. Resolves when the dialog closes.
export function printDialog(ctx) {
  const { wb, active } = ctx;
  const ps = active.pageSetup || {};
  const fitOf = () => {
    if (ps.fitToPage) { const w = ps.fitToWidth ?? 1, h = ps.fitToHeight ?? 1; return w && h ? 'page' : w ? 'cols' : h ? 'rows' : 'actual'; }
    return ps.scale && ps.scale !== 100 ? 'scale' : 'actual';
  };
  const lm = ps.margins?.left;
  const o = last.get(wb) ? { ...last.get(wb), sheets: new Set(last.get(wb).sheets) } : {
    what: 'this', sheets: new Set([active.name]), landscape: ps.orientation === 'landscape', paper: PAPER_CODE[ps.paperSize] || 'a4',
    fit: fitOf(), scale: ps.scale || 100, margins: lm == null ? 'normal' : lm <= 0.3 ? 'narrow' : lm >= 0.95 ? 'wide' : 'normal', grid: !!ps.showGridLines,
  };
  const sel = ctx.selection && (ctx.selection.r2 > ctx.selection.r1 || ctx.selection.c2 > ctx.selection.c1) ? ctx.selection : null;
  if (o.what === 'sel' && !sel) o.what = 'this';
  if (o.what === 'this') o.sheets = new Set([active.name]);
  const visible = wb.worksheets.filter((s) => s.state !== 'hidden' && s.state !== 'veryHidden');
  const many = wb.worksheets.length > 1;
  const radio = (name, v, label, on) => `<label class="xp-opt"><input type="radio" name="${name}" value="${v}"${on ? ' checked' : ''}> <span>${label}</span></label>`;
  const icon = (land) => `<svg width="${land ? 22 : 16}" height="${land ? 16 : 22}" viewBox="0 0 ${land ? 22 : 16} ${land ? 16 : 22}" aria-hidden="true"><rect x="1" y="1" width="${land ? 20 : 14}" height="${land ? 14 : 20}" rx="2" fill="none" stroke="currentColor" stroke-width="1.6"/><path d="M${land ? '5 6h12M5 10h8' : '4 7h8M4 11h8M4 15h5'}" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>`;

  const back = document.createElement('div'); back.className = 'vt-modal-back xp-back';
  back.innerHTML = `<div class="vt-modal xp" role="dialog" aria-modal="true" aria-labelledby="xp-h">
    <h2 id="xp-h">Print or save as PDF</h2>
    <div class="xp-body">
      <div class="xp-opts">
        <fieldset class="xp-set"><legend>Print</legend>
          ${radio('xp-what', 'this', `This sheet <small>${esc(active.name)}</small>`, o.what === 'this')}
          ${many ? radio('xp-what', 'all', `All sheets <small>${visible.length}</small>`, o.what === 'all') : ''}
          ${many ? radio('xp-what', 'pick', 'Choose sheets', o.what === 'pick') : ''}
          ${sel ? radio('xp-what', 'sel', `Selected cells <small>${addr(sel.r1, sel.c1)}:${addr(sel.r2, sel.c2)}</small>`, o.what === 'sel') : ''}
          ${many ? `<div class="xp-sheets" ${o.what === 'pick' ? '' : 'hidden'}>${wb.worksheets.map((s) => `<label class="xp-opt xp-sub"><input type="checkbox" value="${esc(s.name)}"${o.sheets.has(s.name) ? ' checked' : ''}> <span>${esc(s.name)}${s.state === 'hidden' || s.state === 'veryHidden' ? ' <small>hidden</small>' : ''}</span></label>`).join('')}</div>` : ''}
        </fieldset>
        <fieldset class="xp-set"><legend>Orientation</legend><div class="xp-seg">
          <label><input type="radio" name="xp-or" value="p"${o.landscape ? '' : ' checked'}><span>${icon(false)} Portrait</span></label>
          <label><input type="radio" name="xp-or" value="l"${o.landscape ? ' checked' : ''}><span>${icon(true)} Landscape</span></label></div>
        </fieldset>
        <label class="xp-field">Fit<select id="xp-fit">${FITS.map(([v, t]) => `<option value="${v}"${o.fit === v ? ' selected' : ''}>${t}</option>`).join('')}</select></label>
        <label class="xp-field xp-scale" ${o.fit === 'scale' ? '' : 'hidden'}>Scale (%)<input id="xp-scale" type="number" inputmode="numeric" min="10" max="400" step="5" value="${Math.round(o.scale)}"></label>
        <div class="xp-row">
          <label class="xp-field">Paper<select id="xp-paper">${Object.entries(PAPER).map(([v, p]) => `<option value="${v}"${o.paper === v ? ' selected' : ''}>${p[2]}</option>`).join('')}</select></label>
          <label class="xp-field">Margins<select id="xp-margins">${Object.entries(MARGINS).map(([v, p]) => `<option value="${v}"${o.margins === v ? ' selected' : ''}>${p[2]}</option>`).join('')}</select></label>
        </div>
        <label class="xp-opt"><input type="checkbox" id="xp-grid"${o.grid ? ' checked' : ''}> <span>Print gridlines</span></label>
      </div>
      <div class="xp-prev"><iframe id="xp-frame" title="Print preview" tabindex="-1"></iframe><p class="xp-count" id="xp-count" role="status"></p></div>
    </div>
    <p class="xp-note">In the print window, choose <b>Save as PDF</b> as the printer to get a PDF file.</p>
    <div class="vt-modal-acts"><button type="button" class="vt-modal-btn" data-x="cancel">Cancel</button><button type="button" class="vt-modal-btn primary" data-x="print">Print / Save as PDF</button></div></div>`;
  const $ = (s) => back.querySelector(s);
  const frame = $('#xp-frame'); const count = $('#xp-count'); const go = $('[data-x="print"]');

  const read = () => {
    o.what = back.querySelector('input[name="xp-what"]:checked')?.value || 'this';
    if (o.what === 'pick') o.sheets = new Set([...back.querySelectorAll('.xp-sheets input:checked')].map((i) => i.value));
    o.landscape = back.querySelector('input[name="xp-or"]:checked').value === 'l';
    o.fit = $('#xp-fit').value; o.scale = Math.max(10, Math.min(400, +$('#xp-scale').value || 100));
    o.paper = $('#xp-paper').value; o.margins = $('#xp-margins').value; o.grid = $('#xp-grid').checked;
    const sh = $('.xp-sheets'); if (sh) sh.hidden = o.what !== 'pick';
    $('.xp-scale').hidden = o.fit !== 'scale';
  };
  let t = 0;
  const preview = () => {
    read();
    if (o.what === 'pick' && !o.sheets.size) { count.textContent = 'Choose at least one sheet'; go.disabled = true; frame.srcdoc = docHtml('', o, ''); return; }
    const r = build(ctx, o, PREVIEW_PAGES);
    go.disabled = !r.pages;
    const parts = r.perSheet.map(([nm, n]) => (n ? `${nm} ${n}` : `${nm} is empty`));
    count.textContent = r.pages ? `${r.pages} page${r.pages > 1 ? 's' : ''}${r.perSheet.length > 1 ? `: ${parts.join(' · ')}` : ''}${r.pages > PREVIEW_PAGES ? `. The preview shows the first ${PREVIEW_PAGES}` : ''}` : 'Nothing to print: the sheet is empty';
    frame.srcdoc = docHtml(r.body, o, '', Math.max(0.1, (frame.clientWidth - 28) / paperPx(o)[0]).toFixed(4)); // the pages fill the frame's width
  };
  back.addEventListener('input', () => { clearTimeout(t); t = setTimeout(preview, 120); });
  back.addEventListener('change', () => { clearTimeout(t); preview(); });

  return new Promise((resolve) => {
    const before = document.activeElement;
    const close = (v) => { back.remove(); removeEventListener('keydown', key, true); before?.focus?.({ preventScroll: true }); resolve(v); };
    const key = (e) => {
      if (e.key === 'Escape') { e.stopPropagation(); e.preventDefault(); close(false); return; }
      if (e.key === 'Tab') { // the focus stays in the dialog
        const all = [...back.querySelectorAll('input, select, button')].filter((x) => !x.disabled && x.offsetParent !== null && !(x.type === 'radio' && !x.checked));
        const i = all.indexOf(document.activeElement);
        if (e.shiftKey ? i <= 0 : i === all.length - 1) { e.preventDefault(); all[e.shiftKey ? all.length - 1 : 0].focus(); }
      }
    };
    back.addEventListener('click', (e) => {
      if (e.target === back) { close(false); return; }
      const b = e.target.closest('[data-x]'); if (!b) return;
      if (b.dataset.x === 'cancel') { close(false); return; }
      read(); last.set(wb, { ...o, sheets: [...o.sheets] });
      const r = build(ctx, o);
      if (!r.pages) return;
      close(true);
      printHtml(docHtml(r.body, o, ctx.title || active.name));
      ctx.status?.(`${r.pages} page${r.pages > 1 ? 's' : ''} sent to the print window. Choose "Save as PDF" there to get a PDF.`);
    });
    addEventListener('keydown', key, true);
    document.body.append(back);
    preview();
    (back.querySelector('input[name="xp-what"]:checked') || go).focus();
  });
}

// Prints the pages from a hidden frame, once their fonts are ready.
function printHtml(html) {
  const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0'; f.title = 'Print'; f.setAttribute('aria-hidden', 'true');
  document.body.append(f);
  const d = f.contentDocument; d.open(); d.write(html); d.close();
  const go = () => { f.contentWindow.focus(); f.contentWindow.print(); setTimeout(() => f.remove(), 60000); };
  const ready = Promise.race([d.fonts?.ready || Promise.resolve(), new Promise((r) => setTimeout(r, 3000))]);
  (d.readyState === 'complete' ? ready : new Promise((r) => f.addEventListener('load', r, { once: true })).then(() => ready)).then(() => setTimeout(go, 150));
}
