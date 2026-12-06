// Number helpers shared by the number check, Tables to Excel, Find in files and Compare. Pure functions, no DOM.

const THAI_DIGITS = '๐๑๒๓๔๕๖๗๘๙';

/** Thai digits (๐-๙) to Arabic digits; everything else unchanged. */
export function normDigits(text) {
  return String(text ?? '').replace(/[๐-๙]/g, (d) => String(THAI_DIGITS.indexOf(d)));
}

// 1,234,567.89 (commas in threes) or 1234567.89 or .5
const PLAIN = /^(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d+)?$/;

/**
 * A figure as written in a document → a number, or null when the text is not one figure.
 * Thai digits; thousands commas; (1,234.50) and a trailing or leading minus are negative; a lone dash is 0;
 * 12% → 0.12; ฿ and $ in front and spaces are ignored.
 */
export function parseNumber(text) {
  if (text == null) return null;
  if (typeof text === 'number') return Number.isFinite(text) ? text : null;
  let s = normDigits(text).replace(/[\s ​]+/g, '').replace(/[−–—]/g, '-');
  if (!s) return null;
  if (/^-+$/.test(s)) return 0; // a dash in an amount column means nothing, that is 0
  let neg = false; let pct = false;
  const paren = /^\((.*)\)$/.exec(s); if (paren) { neg = true; s = paren[1]; }
  if (s.endsWith('%')) { pct = true; s = s.slice(0, -1); }
  s = s.replace(/^[฿$]/, '');
  if (s.startsWith('-')) { if (neg) return null; neg = true; s = s.slice(1); } else if (s.endsWith('-')) { if (neg) return null; neg = true; s = s.slice(0, -1); }
  s = s.replace(/^[฿$]/, '');
  if (s.endsWith('%')) { if (pct) return null; pct = true; s = s.slice(0, -1); }
  if (!s || s === '.' || !PLAIN.test(s)) return null;
  let n = Number(s.replace(/,/g, ''));
  if (!Number.isFinite(n)) return null;
  if (pct) n = round(n / 100, 10);
  return neg ? -n : n;
}

/** How many decimals a written figure shows (1,234.50 → 2), for keeping its format in Excel. */
export function decimalsOf(text) { const m = /\.(\d+)/.exec(normDigits(text)); return m ? m[1].length : 0; }

const round = (n, d = 2) => { const k = 10 ** d; return Math.round((n + Math.sign(n) * Number.EPSILON) * k) / k; };

// ---------- amounts in Thai words ----------
const DIGIT_W = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const PLACE_W = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];

// 0 < n < 1,000,000 → words. A 1 in the units place reads เอ็ด when the group has tens or more (สิบเอ็ด, ร้อยเอ็ด).
function group(n) {
  const ds = String(n).split('').reverse().map(Number);
  let out = '';
  for (let i = ds.length - 1; i >= 0; i--) {
    const d = ds[i]; if (!d) continue;
    if (i === 1) out += (d === 1 ? '' : d === 2 ? 'ยี่' : DIGIT_W[d]) + 'สิบ';
    else if (i === 0) out += d === 1 && n > 10 ? 'เอ็ด' : DIGIT_W[d];
    else out += DIGIT_W[d] + PLACE_W[i];
  }
  return out;
}
function integerWords(n) { // n: a whole number ≥ 0 (as a BigInt-safe string of digits)
  if (n === 0) return '';
  const parts = [];
  while (n > 0) { parts.unshift(n % 1000000); n = Math.floor(n / 1000000); }
  return parts.map((g, i) => (g ? group(g) : '') + (i < parts.length - 1 ? 'ล้าน' : '')).join('');
}

/** An amount in Thai words, as written on cheques and forms: 1000 → "หนึ่งพันบาทถ้วน", 1.25 → "หนึ่งบาทยี่สิบห้าสตางค์". */
export function bahtText(n) {
  if (typeof n !== 'number' || !Number.isFinite(n)) return '';
  const neg = n < 0; const v = round(Math.abs(n), 2);
  const baht = Math.floor(v); const satang = Math.round((v - baht) * 100);
  let out = baht ? `${integerWords(baht)}บาท` : '';
  if (satang) out += `${integerWords(satang)}สตางค์`;
  else out = baht ? `${out}ถ้วน` : 'ศูนย์บาทถ้วน';
  return (neg && v ? 'ลบ' : '') + out;
}

const WORD = /ศูนย์|หนึ่ง|เอ็ด|สอง|ยี่|สาม|สี่|ห้า|หก|เจ็ด|แปด|เก้า|สิบ|ร้อย|พัน|หมื่น|แสน|ล้าน/y;
const DIGIT_OF = { ศูนย์: 0, หนึ่ง: 1, เอ็ด: 1, สอง: 2, ยี่: 2, สาม: 3, สี่: 4, ห้า: 5, หก: 6, เจ็ด: 7, แปด: 8, เก้า: 9 };
const PLACE_OF = { สิบ: 10, ร้อย: 100, พัน: 1000, หมื่น: 10000, แสน: 100000 };
function wordsToInt(s) { // Thai number words → a whole number, or null
  if (!s) return 0;
  let total = 0; let grp = 0; let digit = null; WORD.lastIndex = 0;
  while (WORD.lastIndex < s.length) {
    const m = WORD.exec(s); if (!m) return null;
    const w = m[0];
    if (w in DIGIT_OF) { if (digit != null) return null; digit = DIGIT_OF[w]; }
    else if (w === 'ล้าน') { total = (total + grp + (digit ?? 0)) * 1000000; grp = 0; digit = null; }
    else { grp += (digit ?? 1) * PLACE_OF[w]; digit = null; }
  }
  return total + grp + (digit ?? 0);
}

/** Thai words of an amount → the number (the inverse of bahtText; หนึ่ง and เอ็ด both read as 1), or null. */
export function parseBahtText(text) {
  let s = String(text ?? '').replace(/[\s ​()（）]+/g, '');
  let neg = false; if (s.startsWith('ลบ')) { neg = true; s = s.slice(2); }
  let baht = 0; let satang = 0;
  const k = s.indexOf('บาท');
  if (k > 0) {
    baht = wordsToInt(s.slice(0, k)); const rest = s.slice(k + 3);
    if (rest && rest !== 'ถ้วน' && rest !== 'ตรง') { if (!rest.endsWith('สตางค์') || rest.length === 6) return null; satang = wordsToInt(rest.slice(0, -6)); }
  } else if (k < 0 && s.length > 6 && s.endsWith('สตางค์')) satang = wordsToInt(s.slice(0, -6));
  else return null;
  if (baht == null || satang == null || satang > 99) return null;
  const v = round(baht + satang / 100, 2);
  return neg ? -v : v;
}

/** The amounts in words inside a text: [{ words, value, index }] (value null when the words do not read as a number). */
const AMOUNT_WORDS = /(?:ลบ)?(?:(?:ศูนย์|หนึ่ง|เอ็ด|สอง|ยี่|สาม|สี่|ห้า|หก|เจ็ด|แปด|เก้า|สิบ|ร้อย|พัน|หมื่น|แสน|ล้าน)\s*)+บาท(?:\s*ถ้วน|\s*ตรง|(?:\s*(?:ศูนย์|หนึ่ง|เอ็ด|สอง|ยี่|สาม|สี่|ห้า|หก|เจ็ด|แปด|เก้า|สิบ)\s*)+สตางค์)?|(?:(?:หนึ่ง|เอ็ด|สอง|ยี่|สาม|สี่|ห้า|หก|เจ็ด|แปด|เก้า|สิบ)\s*)+สตางค์/g;
export function amountsInWords(text) {
  return [...String(text ?? '').matchAll(AMOUNT_WORDS)].map((m) => ({ words: m[0], value: parseBahtText(m[0]), index: m.index }));
}

/** Every figure in a text: [{ text, value, index }]. Page numbers inside words, dates and times are not figures. */
const FIGURE = /\(?-?[฿$]?(?:[0-9๐-๙]{1,3}(?:,[0-9๐-๙]{3})+|[0-9๐-๙]+)(?:\.[0-9๐-๙]+)?%?\)?-?/g;
export function figuresIn(text) {
  const s = String(text ?? ''); const out = [];
  for (const m of s.matchAll(FIGURE)) {
    const before = s[m.index - 1] || ''; const after = s[m.index + m[0].length] || '';
    if (/[0-9๐-๙/:.,]/.test(before) || /[0-9๐-๙/:]/.test(after)) continue; // part of a date, a time or a longer number
    let t = m[0];
    if (t.startsWith('(') !== t.endsWith(')')) t = t.replace(/^\(|\)$/g, '');
    t = t.replace(/-$/, ''); // a dash after a figure is more often a range than a minus in running text
    const value = parseNumber(t); if (value == null) continue;
    out.push({ text: t, value, index: m.index + m[0].indexOf(t) });
  }
  return out;
}

/** A number written the usual way: 1234.5 → "1,234.50" (2 decimals unless whole and decimals is 0). */
export function formatNumber(n, decimals = 2) {
  if (n == null || !Number.isFinite(n)) return '';
  return n.toLocaleString('en-US', { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
}

/** Is n a year as written in Thai or English documents (1900-2100, 2400-2700)? */
export const looksLikeYear = (text) => /^(?:19|20|24|25|26)\d{2}$/.test(normDigits(String(text ?? '')).trim());
