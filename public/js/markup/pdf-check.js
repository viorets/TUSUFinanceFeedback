// Number check in the PDF editor (Feedback v2.19, from TUSUFinanceteamTools index.html addCheckButton / numberCheck).
// A panel at the right of the editor box: totals in each table are added up again, amounts in Thai words are compared
// with their figures, and every figure can be copied, page by page. A finding scrolls to its page.
// Read only: it reads the PDF's text (js/markup/pdf-text.js) and changes no mark and no file.
// OCR is not part of this site, so pages that are pictures, or whose Thai the PDF keeps damaged, are listed as
// "check by eye" instead of being read.
import { pdfToBlocks } from './pdf-text.js';
import { findingsPanel, iconBtn, progress } from './view-tools.js';

const CHECK_IC = '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 6h9M4 12h6M4 18h9"/><path d="m14 15 2.5 2.5L21 12"/><path d="M17 4v5M14.5 6.5h5"/></svg>';
const fig = (n) => n.toLocaleString('en-US', Number.isInteger(n) ? {} : { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const short = (s, n = 48) => (s.length > n ? `${s.slice(0, n - 1)}…` : s);
// A table block's cells as text, row by row.
const cellRows = (b) => b.rows.map((row) => row.map((runs) => (runs || []).map((x) => x.t).join('').replace(/[ \t]+/g, ' ').trim()));

// Adds the "Check numbers" button before "?" on the PDF bar. ed: the editor handle (doc, goTo); t(en, th) translates;
// status(text) shows a line under the editor.
export function addNumberCheck(mk, ed, { t = (en) => en, status = () => {} } = {}) {
  const help = mk?.querySelector('#mk-help');
  if (!help || mk.querySelector('#mk-check')) return;
  const label = t('Check numbers: totals and amounts in words', 'ตรวจตัวเลข: ยอดรวมและจำนวนเงินตัวหนังสือ');
  help.insertAdjacentHTML('beforebegin', iconBtn('mk-check', label, CHECK_IC));
  const btn = mk.querySelector('#mk-check'); btn.setAttribute('aria-expanded', 'false');
  let read = null; let busy = false; // the text is read once per opened file: marks do not change it

  btn.onclick = async () => {
    let side = mk.querySelector(':scope > .vt-side#mk-numcheck');
    if (side && !side.hidden) { side.hidden = true; btn.setAttribute('aria-expanded', 'false'); return; }
    if (busy) return;
    const close = () => { side.hidden = true; btn.setAttribute('aria-expanded', 'false'); btn.focus(); };
    if (!side) {
      side = document.createElement('aside'); side.className = 'vt-side'; side.id = 'mk-numcheck'; side.setAttribute('aria-label', t('Number check', 'ตรวจตัวเลข'));
      side.innerHTML = '<div class="vt-side-body"></div>';
      mk.append(side); btn.setAttribute('aria-controls', side.id);
      side.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.stopPropagation(); close(); } });
    }
    side.style.top = `${Math.max(8, (mk.querySelector('.mk-bar')?.getBoundingClientRect().bottom || 0) - mk.getBoundingClientRect().top + 8)}px`;
    side.hidden = false; btn.setAttribute('aria-expanded', 'true');
    const copy = document.createElement('button'); copy.type = 'button'; copy.className = 'vt-side-btn'; copy.disabled = true; copy.textContent = t('Copy every figure', 'คัดลอกตัวเลขทั้งหมด');
    const panel = findingsPanel(side.querySelector('.vt-side-body'), {
      title: t('Number check', 'ตรวจตัวเลข'), empty: t('Every total adds up, and every amount in words matches its figure.', 'ยอดรวมทุกช่องถูกต้อง และจำนวนเงินตัวหนังสือตรงกับตัวเลขทุกจุด'),
      onPick: (it) => ed.goTo(it.page), onClose: close, closeLabel: t('Close the number check', 'ปิดการตรวจตัวเลข'), actions: [copy],
      noun: [t('finding', 'รายการ'), t('findings', 'รายการ')],
    });
    busy = true;
    try { read ||= await readText(mk, ed, t, status); }
    catch (err) { read = null; side.hidden = true; btn.setAttribute('aria-expanded', 'false'); status(err?.name === 'AbortError' ? t('Stopped. Nothing was checked.', 'หยุดแล้ว ยังไม่ได้ตรวจ') : t(`Could not read the text: ${err.message}`, `อ่านข้อความไม่ได้: ${err.message}`)); if (err?.name !== 'AbortError') console.error(err); return; }
    finally { busy = false; }
    const r = read;
    const { checkTable, checkWords, figureList } = await import('./number-check.js');
    const eye = new Set([...r.scanned, ...r.damaged]);
    const byEye = (n) => (eye.has(n) ? t(' · check by eye', ' · ตรวจด้วยตา') : '');
    const pg = (n) => t(`Page ${n}`, `หน้า ${n}`);
    const items = []; const per = {};
    const tbs = r.blocks.filter((b) => b.type === 'table');
    tbs.forEach((b) => {
      per[b.pg] = (per[b.pg] || 0) + 1; const k = per[b.pg];
      checkTable(cellRows(b)).forEach((f) => items.push({ kind: f.rounding ? 'warn' : 'error', group: pg(b.pg), page: b.pg,
        text: `${f.label ? `“${short(f.label)}”` : t(`Row ${f.r + 1}`, `แถว ${f.r + 1}`)}: ${fig(f.written)}, ${f.dir === 'col' ? t('but the figures above add up to', 'แต่ตัวเลขด้านบนรวมได้') : t('but the figures to its left add up to', 'แต่ตัวเลขทางซ้ายรวมได้')} ${fig(f.expected)}`,
        detail: `${t(`Table ${k}`, `ตาราง ${k}`)}, ${f.dir === 'col' ? t(`column ${f.c + 1}`, `คอลัมน์ ${f.c + 1}`) : t(`row ${f.r + 1}`, `แถว ${f.r + 1}`)} · ${t('difference', 'ต่างกัน')} ${fig(f.diff)}${f.rounding ? t(' · may be rounding', ' · อาจเป็นการปัดเศษ') : ''}${byEye(b.pg)}` }));
    });
    r.texts.forEach((s, i) => checkWords(s).forEach((w) => items.push({ kind: w.value == null ? 'warn' : 'error', group: pg(i + 1), page: i + 1,
      text: w.value == null ? t(`${w.figure}: the amount in words could not be read as a number`, `${w.figure}: อ่านจำนวนเงินตัวหนังสือเป็นตัวเลขไม่ได้`) : t(`${w.figure} in figures, but ${fig(w.value)} in words`, `ตัวเลข ${w.figure} แต่ตัวหนังสือเป็น ${fig(w.value)}`),
      detail: `${short(w.words, 70)}${byEye(i + 1)}` })));
    [...eye].forEach((n) => items.push({ kind: 'info', group: pg(n), page: n,
      text: r.scanned.includes(n) ? t('A picture page: check its figures by eye', 'หน้านี้เป็นรูปภาพ: ตรวจตัวเลขด้วยตา') : t('Thai text damaged in the PDF: check this page by eye', 'ข้อความภาษาไทยในไฟล์เสียหาย: ตรวจหน้านี้ด้วยตา'),
      detail: t('This page has no text the check can read, so its figures were not checked.', 'หน้านี้ไม่มีข้อความที่ระบบอ่านได้ จึงไม่ได้ตรวจตัวเลข') }));
    items.sort((a, b) => a.page - b.page);
    const figs = r.texts.flatMap((s, i) => figureList(s).map((f) => `${i + 1}\t${f}`));
    panel.set(items, tbs.length ? t(`${tbs.length} table${tbs.length > 1 ? 's' : ''} on ${r.pages} page${r.pages > 1 ? 's' : ''} checked.`, `ตรวจ ${tbs.length} ตาราง ใน ${r.pages} หน้า`)
      : t(`No tables found on ${r.pages} page${r.pages > 1 ? 's' : ''}; amounts in words were checked.`, `ไม่พบตารางใน ${r.pages} หน้า ตรวจเฉพาะจำนวนเงินตัวหนังสือ`));
    copy.textContent = `${t('Copy every figure', 'คัดลอกตัวเลขทั้งหมด')} (${figs.length.toLocaleString()})`; copy.disabled = !figs.length;
    copy.onclick = async () => {
      try { await navigator.clipboard.writeText(`Page\tFigure\n${figs.join('\n')}`); status(t(`${figs.length.toLocaleString()} figures copied, one per line with its page number. Paste them into Excel.`, `คัดลอกตัวเลข ${figs.length.toLocaleString()} ค่าแล้ว บรรทัดละค่าพร้อมเลขหน้า วางใน Excel ได้`)); }
      catch { status(t('The figures could not be copied: this browser did not allow it.', 'คัดลอกตัวเลขไม่ได้ เบราว์เซอร์ไม่อนุญาต')); }
    };
  };
}

// The PDF's text as blocks, with a progress bar (Cancel stops before the next page) at the foot of the editor box.
async function readText(mk, ed, t, status) {
  let ph = mk.querySelector(':scope > .vt-prog-float'); if (!ph) { ph = document.createElement('div'); ph.className = 'vt-prog-float'; mk.append(ph); }
  const bar = progress(ph, { label: t('Reading the PDF\'s text', 'กำลังอ่านข้อความใน PDF'), onCancel: () => status(t('Stopped. Nothing was checked.', 'หยุดแล้ว ยังไม่ได้ตรวจ')) });
  const stop = () => { if (bar.signal.aborted) throw new DOMException('Stopped', 'AbortError'); };
  try {
    const r = await pdfToBlocks(ed.doc, { PDFLib: window.PDFLib, onPage: (n, all) => { stop(); bar.set(n - 1, all, t(`Reading the text of page ${n} of ${all}…`, `กำลังอ่านหน้า ${n} จาก ${all}…`)); } });
    stop(); return r;
  } finally { bar.done(); }
}
