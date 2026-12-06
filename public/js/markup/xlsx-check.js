// Check numbers and formulas in a workbook (the Excel editor's Formulas > Check). Pure: it works on a plain model that
// js/xlsx-edit.js builds from ExcelJS and HyperFormula, so it can be tested on its own.
//
// model: { sheets: [{ name, state: 'visible'|'hidden'|'veryHidden', hiddenRows: [r], hiddenCols: [c],
//   cells: [{ r, c, formula?: 'SUM(B2:B9)' (no "="), value?: literal (number, string, boolean, Date, null),
//             calc?: the recalculated result (number, string, boolean, { error: '#REF!' }),
//             stale?: { saved } the result saved in the file, when it differed from the recalculated one on opening }] }] }
// Returns [{ kind: 'error'|'warn'|'info', type, sheet, r, c, text, detail }], sheet by sheet, top to bottom.
import { addr, colName, mapRefs } from './xlsx-core.js';
import { parseNumber, looksLikeYear } from './numbers.js';

const ERRORS = /^#(?:REF!|DIV\/0!|N\/A|VALUE!|NAME\?|NUM!|NULL!|SPILL!|CALC!|ERROR!?)$/;
const VOLATILE = /\b(?:TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;
const isNum = (v) => typeof v === 'number' && Number.isFinite(v);
const errOf = (v) => (v && typeof v === 'object' && v.error ? String(v.error) : typeof v === 'string' && ERRORS.test(v) ? v : null);

/** A formula written relative to its own cell (R1C1): copies of one formula read the same. */
export function toR1C1(formula, r, c) {
  const one = (x) => `${x.absR ? `R${x.row}` : x.row === r ? 'R' : `R[${x.row - r}]`}${x.absC ? `C${x.col}` : x.col === c ? 'C' : `C[${x.col - c}]`}`;
  return mapRefs(formula, (sh, a, b) => `${sh != null ? `'${sh}'!` : ''}${one(a)}${b ? `:${one(b)}` : ''}`).replace(/\s+/g, '').toUpperCase();
}

// "B12" for sheet-local findings; ranges of rows or columns as "5–8".
const span = (ns) => ns.reduce((out, n) => { const l = out.at(-1); if (l && n === l[1] + 1) l[1] = n; else out.push([n, n]); return out; }, []);
const fmt = (v) => (isNum(v) ? v.toLocaleString('en-US', { maximumFractionDigits: 6 }) : v instanceof Date ? v.toISOString().slice(0, 10) : JSON.stringify(v));

export function checkWorkbook(model) {
  const out = [];
  // With Google Sheets formulas in the workbook, the cells that read them calculate to "" here, so saved results
  // are not compared anywhere in it.
  const anyGoogle = model.sheets.some((sh) => sh.cells.some((x) => x.formula && /__xludf\.DUMMYFUNCTION/i.test(x.formula)));
  for (const sh of model.sheets) {
    const at = new Map(sh.cells.map((x) => [`${x.r}:${x.c}`, x]));
    const get = (r, c) => at.get(`${r}:${c}`);
    const add = (kind, type, x, text, detail = '') => out.push({ kind, type, sheet: sh.name, r: x?.r ?? 0, c: x?.c ?? 0, text: x ? `${addr(x.r, x.c)}: ${text}` : text, detail });
    const flagged = new Set(); // one finding per cell for the formula checks
    const once = (x, ...rest) => { const k = `${x.r}:${x.c}`; if (flagged.has(k)) return; flagged.add(k); add(...rest.slice(0, 2), x, ...rest.slice(2)); };

    if (sh.state && sh.state !== 'visible') add('info', 'hidden', null, `Sheet "${sh.name}" is ${sh.state === 'veryHidden' ? 'very hidden (only a macro or the VBA editor shows it)' : 'hidden'}`, 'Its cells are still used by formulas that point to it.');
    span([...(sh.hiddenRows || [])].sort((a, b) => a - b)).forEach(([a, b]) => add('info', 'hidden', { r: a, c: 1 }, a === b ? `row ${a} is hidden` : `rows ${a}–${b} are hidden`, 'Totals still count hidden rows.'));
    span([...(sh.hiddenCols || [])].sort((a, b) => a - b)).forEach(([a, b]) => add('info', 'hidden', { r: 1, c: a }, a === b ? `column ${colName(a)} is hidden` : `columns ${colName(a)}–${colName(b)} are hidden`, 'Totals still count hidden columns.'));

    const cells = [...sh.cells].sort((a, b) => a.r - b.r || a.c - b.c);
    const google = []; const textByCol = new Map();
    for (const x of cells) {
      // Google Sheets functions (IMPORTRANGE, GOOGLEFINANCE…) saved to .xlsx as __xludf.DUMMYFUNCTION: only Google
      // Sheets calculates them, so they are noted once for the sheet, not as errors.
      if (x.formula && /__xludf\.DUMMYFUNCTION/i.test(x.formula)) { x._g = true; google.push(x); continue; }
      if (x.formula) {
        // a link to another workbook cannot be calculated here, so its error (if any) is not the formula's fault
        const link = /\[[^\]]+\][^!]*!/.test(x.formula.replace(/"(?:[^"]|"")*"/g, ''));
        const e = link ? null : errOf(x.calc) || (/#REF!/i.test(x.formula) ? '#REF!' : null);
        if (e) once(x, 'error', 'error', `${e} in =${x.formula}`, `${ERROR_HELP[e.toUpperCase()] || ''}${anyGoogle ? ' It may also read a Google Sheets result, which is empty here: check it in Google Sheets.' : ''}`.trim());
        if (link) once(x, 'warn', 'link', `points to another workbook: =${x.formula}`, 'The value comes from a file that is not open here, so it may be out of date.');
      } else if (typeof x.value === 'string') {
        const t = x.value.trim(); const n = parseNumber(t);
        // a figure typed as text: not a year, a code with leading zeros, a lone dash, or digits only with 8 or more
        // (an ID, a phone or account number)
        if (n != null && /\d/.test(t.replace(/[๐-๙]/g, '0')) && !looksLikeYear(t) && !/^0\d/.test(t) && !/^\d{8,}$/.test(t)) {
          if (!textByCol.has(x.c)) textByCol.set(x.c, []); textByCol.get(x.c).push(x);
        }
      }
    }
    // Numbers as text: one by one, or once for a column that holds many (more likely codes than slips).
    textByCol.forEach((xs, c) => {
      if (xs.length < 4) { xs.forEach((x) => add('warn', 'text', x, `the number ${x.value.trim()} is stored as text`, 'SUM and other formulas skip it. Retype it, or remove the apostrophe or space in front.')); return; }
      add('info', 'text', xs[0], `column ${colName(c)} holds ${xs.length} numbers stored as text (${xs.slice(0, 4).map((x) => addr(x.r, x.c)).join(', ')}${xs.length > 4 ? '…' : ''})`, 'If they are amounts, SUM and other formulas skip them. If they are codes or IDs, they are fine as text.');
    });
    if (google.length) {
      const names = [...new Set(google.map((x) => /DUMMYFUNCTION\(\s*"+([A-Z][A-Z0-9_.]*)\(/i.exec(x.formula)?.[1]?.toUpperCase()).filter(Boolean))];
      add('warn', 'link', google[0], `${google.length} formula${google.length > 1 ? 's use' : ' uses'} Google Sheets functions${names.length ? ` (${names.slice(0, 3).join(', ')})` : ''}`, `Only Google Sheets calculates them; Excel and this editor show the value saved with the file, so saved results are not compared in this workbook${google.length > 1 ? ` (${google.slice(0, 5).map((x) => addr(x.r, x.c)).join(', ')}${google.length > 5 ? '…' : ''})` : ''}.`);
    }

    // SUM ranges that stop one cell short of the figures next to them.
    for (const x of cells) {
      if (!x.formula) continue;
      const f = x.formula.replace(/"(?:[^"]|"")*"/g, '');
      for (const m of f.matchAll(/\bSUM\s*\(\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)/gi)) {
        const [r1, r2] = [+m[2], +m[4]]; const c1 = colNum(m[1]); const c2 = colNum(m[3]);
        const isFig = (y) => y && !y.formula && isNum(y.value) && !looksLikeYear(String(y.value));
        let miss = null;
        if (c1 === c2 && x.c === c1) { // a column: the cell after the range, before the formula; or just above the range
          if (x.r > r2 + 1 && isFig(get(r2 + 1, c1))) miss = get(r2 + 1, c1);
          else if (x.r > r2 && r1 > 1 && isFig(get(r1 - 1, c1)) && isFig(get(r1, c1)) && !isFig(get(r1 - 2, c1)) && get(r1 - 2, c1)?.value != null) miss = get(r1 - 1, c1);
        } else if (r1 === r2 && x.r === r1) { // a row
          if (x.c > c2 + 1 && isFig(get(r1, c2 + 1))) miss = get(r1, c2 + 1);
        }
        if (miss) once(x, 'error', 'short', `=${x.formula} leaves out ${addr(miss.r, miss.c)} (${fmt(miss.value)})`, `The range stops one cell short of the figures next to it.`);
      }
    }
    // Formulas that differ from their neighbours: runs of 3 or more formula cells in a row or a column.
    const runs = (dir) => {
      const lines = new Map();
      cells.forEach((x) => { const k = dir === 'col' ? x.c : x.r; if (!lines.has(k)) lines.set(k, []); lines.get(k).push(x); });
      const res = [];
      lines.forEach((xs) => {
        xs.sort((a, b) => (dir === 'col' ? a.r - b.r : a.c - b.c));
        let run = [];
        const pos = (x) => (dir === 'col' ? x.r : x.c);
        const flush = () => { if (run.length >= 3) res.push(run); run = []; };
        xs.forEach((x) => { if (run.length && pos(x) !== pos(run.at(-1)) + 1) flush(); run.push(x); });
        flush();
      });
      return res;
    };
    // Each formula's R1C1 form, and whether it reads like a formula next to it in a row or in a column: a total in a
    // corner (=SUM(E2:E6) under the row totals) matches the totals beside it, so it is not out of line (as in Excel).
    cells.forEach((x) => { if (x.formula) x._f = toR1C1(x.formula, x.r, x.c); });
    // A total at the end of a run that adds up the run (=SUM(F5:F102) in F4, above the items it adds).
    const covers = (x, y) => { let hit = false; mapRefs(x.formula, (sh, a, b) => { if (sh == null && b && y.r >= Math.min(a.row, b.row) && y.r <= Math.max(a.row, b.row) && y.c >= Math.min(a.col, b.col) && y.c <= Math.max(a.col, b.col)) hit = true; return null; }); return hit; };
    // (at the end of the run's formulas: a heading may sit above it)
    const runTotal = (x, run) => { const i = run.indexOf(x); const p = run[i - 1]; const n = run[i + 1]; if (p?.formula && n?.formula) return false; const nb = n?.formula ? n : p?.formula ? p : null; return !!nb && covers(x, nb); };
    cells.forEach((x) => { if (x._g) delete x.formula; }); // Google Sheets formulas take no part in the formula checks
    const fits = (x, dir) => (dir === 'row' ? [get(x.r, x.c - 1), get(x.r, x.c + 1)] : [get(x.r - 1, x.c), get(x.r + 1, x.c)]).some((y) => y?._f && y._f === x._f);
    for (const dir of ['col', 'row']) {
      for (const run of runs(dir)) {
        // within a run of filled cells, the stretches that are mostly formulas
        const fs = run.filter((x) => x.formula);
        if (fs.length < 3) continue;
        const forms = new Map();
        fs.forEach((x) => forms.set(x._f, (forms.get(x._f) || 0) + 1));
        const [top, n] = [...forms].sort((a, b) => b[1] - a[1])[0];
        // out of line: not the common form, not like a formula beside it, and not the run's own total at either end
        const offs = fs.filter((x) => x._f !== top && !fits(x, dir === 'col' ? 'row' : 'col') && !runTotal(x, run));
        if (n < 2 || offs.length > 1) continue; // only one formula may be out of line
        // a number typed between formulas of the same form
        run.forEach((x, i) => {
          if (x.formula || !isNum(x.value)) return;
          const before = run[i - 1]; const after = run[i + 1];
          if (before?._f === top && after?._f === top) once(x, 'warn', 'typed', `the number ${fmt(x.value)} is typed among formulas`, `The cells ${dir === 'col' ? 'above and below' : 'either side'} calculate =${before.formula} and =${after.formula}; this one may be a total typed over.`);
        });
        if (!offs.length) continue;
        const odd = offs[0]; const like = fs.find((x) => x._f === top);
        once(odd, 'warn', 'odd', `=${odd.formula} differs from the formulas ${dir === 'col' ? 'above and below' : 'beside'} it`, `${addr(like.r, like.c)} has =${like.formula}. Copied the same way, this cell would read the same.`);
      }
    }

    // Saved results that differ from the calculated ones: last, so a more exact finding on the same cell comes first.
    for (const x of cells) {
      if (anyGoogle || !x.formula || errOf(x.calc) || /\[[^\]]+\][^!]*!/.test(x.formula)) continue;
      if (x.stale && !VOLATILE.test(x.formula)) {
        const s = x.stale.saved; const v = x.calc;
        const differ = isNum(s) && isNum(v) ? Math.abs(s - v) > 1e-9 * Math.max(1, Math.abs(s), Math.abs(v)) : s !== v;
        if (differ) once(x, 'warn', 'stale', `saved as ${fmt(s)}, but it calculates to ${fmt(v)}`, 'The file was saved without calculating again (or by a program that does not calculate). Excel shows the new value when it calculates.');
      }
    }
  }
  return foldNotes(out, model.sheets.length);
}

// The same note on 3 or more sheets ("column P is hidden" on each project sheet) becomes one note, so it does not
// bury the real findings. It points to the first of those sheets.
function foldNotes(out, nSheets) {
  const core = (f) => f.text.replace(/^\$?[A-Z]{1,3}\$?\d+: /, '');
  const groups = new Map();
  out.forEach((f) => { if (f.kind !== 'info' || f.type !== 'hidden' || /^Sheet "/.test(f.text)) return; const k = `${f.type}|${core(f)}`; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(f); });
  const drop = new Set();
  groups.forEach((fs) => {
    const sheets = [...new Set(fs.map((f) => f.sheet))]; if (sheets.length < 3) return;
    fs.slice(1).forEach((f) => drop.add(f));
    const c = core(fs[0]); const all = sheets.length === nSheets;
    fs[0].text = `${c.replace(/ (is|are) hidden$/, '')} ${/ are hidden$/.test(c) ? 'are' : 'is'} hidden on ${all ? 'every sheet' : `${sheets.length} sheets`}`;
    fs[0].detail = `${fs[0].detail}${all ? '' : ` Sheets: ${sheets.slice(0, 6).join(', ')}${sheets.length > 6 ? '…' : ''}.`}`.trim();
  });
  return out.filter((f) => !drop.has(f));
}
const colNum = (s) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

const ERROR_HELP = {
  '#REF!': 'The formula points to a cell that was deleted.',
  '#DIV/0!': 'It divides by zero or by an empty cell.',
  '#N/A': 'A lookup did not find its value.',
  '#VALUE!': 'A value has the wrong type, such as text where a number belongs.',
  '#NAME?': 'A function or name is misspelt, or not known.',
  '#NUM!': 'A number is too large, or a calculation has no answer.',
  '#NULL!': 'Two ranges that do not meet.',
};
