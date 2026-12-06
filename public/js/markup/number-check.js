// Number check: totals in tables added up again, amounts in words compared with their figures, and every figure of a
// page listed. Pure functions on text; the PDF editor (index.html) reads the text and shows the findings.
import { parseNumber, normDigits, amountsInWords, figuresIn, looksLikeYear } from './numbers.js';

// A total's label: รวม…, ยอดรวม…, รวมทั้งสิ้น, Total…, Subtotal, Grand total.
export const TOTAL = /^\s*(?:รวม|ยอดรวม|ผลรวม|total\b|sub-?total\b|grand\s+total\b)/i;
// Columns that hold numbers that are not amounts: No., ลำดับ, ที่, หมายเหตุ, Note.
const NOT_AMOUNT = /^\s*(?:ลำดับ(?:ที่)?|ที่|no\.?|#|หมายเหตุ|note[s]?|รหัส|code)\s*$/i;
const SAME = 0.005;
const r2 = (n) => Math.round(n * 100) / 100;

/**
 * Totals in one table, added up again. rows: the cells' text, row by row (string[][]).
 * Down a column: a row labelled as a total is compared with the figures above it, back to the total before it; a
 * grand total may also be the totals above it, or everything above. Across a row: a column headed as a total is
 * compared with the figures to its left. Returns [{ dir: 'col'|'row', r, c, label, written, expected, diff, rounding }]
 * for each total that matches none of those.
 */
export function checkTable(rows) {
  const W = Math.max(0, ...rows.map((r) => r.length));
  const text = rows.map((r) => Array.from({ length: W }, (_, c) => normDigits(r[c] ?? '').trim()));
  const val = text.map((r) => r.map((t) => parseNumber(t)));
  // a header row: no figure other than years (2567, 2568)
  const head = text.map((r, i) => r.every((t, c) => val[i][c] == null || (looksLikeYear(t) && !t.includes(','))));
  const firstData = head.findIndex((h, i) => !h && val[i].some((v) => v != null));
  if (firstData < 0) return [];
  const label = text.map((r, i) => r.find((t, c) => t && val[i][c] == null) || '');
  const isTotal = label.map((l) => TOTAL.test(l));
  const colHead = Array.from({ length: W }, (_, c) => text.slice(0, firstData).map((r) => r[c]).filter(Boolean).join(' ') || '');
  const skipCol = colHead.map((h) => NOT_AMOUNT.test(h));
  const out = [];
  const off = (a, b) => Math.abs(a - b) >= SAME;
  const rounding = (written, expected, parts) => Math.abs(written - expected) <= 1 + 1e-9 && [written, ...parts].every((v) => Number.isInteger(r2(v)));

  // Down each column
  for (let r = firstData; r < rows.length; r++) {
    if (!isTotal[r]) continue;
    for (let c = 0; c < W; c++) {
      const written = val[r][c];
      if (written == null || skipCol[c] || text[r][c] === label[r]) continue;
      const above = []; // { v, total } for rows above in this column, nearest first
      for (let k = r - 1; k >= firstData; k--) { if (!head[k] && val[k][c] != null) above.push({ v: val[k][c], total: isTotal[k] }); }
      if (!above.length) continue;
      const seg = []; for (const a of above) { if (a.total) break; seg.push(a.v); }
      const sum = (xs) => xs.reduce((s, x) => s + x, 0);
      const tries = [];
      if (seg.length) tries.push(sum(seg));
      // the totals above (the nearest k of them), plus the plain figures after the last of those
      const totals = above.filter((a) => a.total).map((a) => a.v);
      for (let k = 2; k <= totals.length; k++) tries.push(sum(totals.slice(0, k)) + sum(seg));
      if (totals.length === 1) tries.push(totals[0] + sum(seg));
      // everything above that is not a total
      tries.push(sum(above.filter((a) => !a.total).map((a) => a.v)));
      if (tries.some((t) => !off(t, written))) continue;
      const expected = seg.length ? sum(seg) : totals.length >= 2 ? totals[0] + totals[1] : tries.at(-1);
      out.push({ dir: 'col', r, c, label: label[r], written, expected: r2(expected), diff: r2(written - expected), rounding: rounding(written, expected, seg.length ? seg : totals) });
    }
  }
  // Across each row, for columns headed as totals
  for (let c = 1; c < W; c++) {
    if (!TOTAL.test(colHead[c])) continue;
    let from = 0; for (let k = c - 1; k > 0; k--) if (TOTAL.test(colHead[k])) { from = k + 1; break; }
    for (let r = firstData; r < rows.length; r++) {
      const written = val[r][c]; if (written == null || head[r]) continue;
      const parts = []; for (let k = Math.max(from, 1); k < c; k++) if (!skipCol[k] && val[r][k] != null && text[r][k] !== label[r]) parts.push(val[r][k]);
      if (parts.length < 2) continue;
      const expected = parts.reduce((s, x) => s + x, 0);
      if (!off(expected, written)) continue;
      if (out.some((f) => f.r === r && f.c === c)) continue;
      out.push({ dir: 'row', r, c, label: label[r] || colHead[c], written, expected: r2(expected), diff: r2(written - expected), rounding: rounding(written, expected, parts) });
    }
  }
  return out;
}

/**
 * Amounts written in Thai words, compared with the figure next to them (the nearest before, within 80 characters,
 * else the nearest after). Returns [{ words, value, figure, figureValue, index }] for words that do not match, and for
 * words that do not read as an amount (value null).
 */
export function checkWords(text) {
  const s = normDigits(text);
  const figs = figuresIn(s).filter((f) => Math.abs(f.value) >= 1 || /\./.test(f.text));
  const out = [];
  for (const a of amountsInWords(s)) {
    if (/[฀-๿]/.test(s[a.index - 1] || '')) continue; // starts inside a word: the words were not read whole (damaged Thai)
    const before = figs.filter((f) => f.index + f.text.length <= a.index && a.index - (f.index + f.text.length) <= 80).at(-1);
    const end = a.index + a.words.length;
    const after = figs.find((f) => f.index >= end && f.index - end <= 40);
    const f = before || after;
    if (!f) continue;
    if (a.value == null) { out.push({ words: a.words, value: null, figure: f.text, figureValue: f.value, index: a.index }); continue; }
    if (Math.abs(Math.abs(f.value) - Math.abs(a.value)) >= SAME) out.push({ words: a.words, value: a.value, figure: f.text, figureValue: f.value, index: a.index });
  }
  return out;
}

/** Every figure in a page's text, in reading order: ['1,250,000.00', …]. */
export const figureList = (text) => figuresIn(normDigits(text)).map((f) => f.text);
