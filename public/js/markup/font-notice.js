// Fonts a file uses that this device does not have (v2.21, 9 Dec 2026). The editors show such text in a free
// look-alike, so its width changes; a notice says so when the file opens and suggests a Text box for comments.
// A font counts as installed when the browser can load it from the computer (FontFace with local(): no permission
// prompt). Fonts the site hosts, symbol fonts and the PDF's built-in fonts never count as missing.

const key = (n) => String(n).toLowerCase().replace(/[^a-z0-9]/g, '');
// Hosted in public/fonts (the same on every device)
const HOSTED = new Set(['thsarabunnew', 'thsarabunpsk', 'sarabun', 'notosansthai', 'notosansthailooped', 'lineseedsansth', 'lineseedsansthapp', 'prompt']);
// Symbols, PDF built-ins and system UI fonts: nobody edits text in these
const SKIP = /^(symbol|wingdings|webdings|zapfdingbats|dingbats|segoeuisymbol|segoeuiemoji|cambriamath|helvetica|times|courier|thonburiui|sfui|sfpro|applesystem|cidfont|wrdembed|t3font|enus)/;
// Display names for the PostScript names PDFs use
const NAMES = {
  tahoma: 'Tahoma', arialunicodems: 'Arial Unicode MS', cordianew: 'Cordia New', cordiaupc: 'CordiaUPC', browallianew: 'Browallia New',
  browalliaupc: 'BrowalliaUPC', angsananew: 'Angsana New', angsanaupc: 'AngsanaUPC', eucrosiaupc: 'EucrosiaUPC', leelawadeeui: 'Leelawadee UI',
  leelawadee: 'Leelawadee', calibri: 'Calibri', calibrilight: 'Calibri Light', cambria: 'Cambria', georgia: 'Georgia', aptos: 'Aptos',
  aptosdisplay: 'Aptos Display', arial: 'Arial', timesnewroman: 'Times New Roman', couriernew: 'Courier New', segoeui: 'Segoe UI',
  consolas: 'Consolas', verdana: 'Verdana', fciconic: 'FC Iconic', microsoftsansserif: 'Microsoft Sans Serif', kanit: 'Kanit',
};
// "ABCDEF+Tahoma-Bold", "ArialMT", "TimesNewRomanPS-BoldMT" -> "Tahoma", "Arial", "Times New Roman"
export function displayName(ps) {
  let n = String(ps).replace(/^[A-Z]{6}\+/, '').replace(/#20/g, ' ');
  n = n.replace(/[-,](?:Bold|Italic|Oblique|Regular|Light|Medium|Semi\w*|Black|Heavy|Thin|Rg|Bd|It)\w*$/i, ''); // "MS-PGothic" keeps its hyphen part
  n = n.replace(/(?:PS)?MT$|PS$/, '').replace(/(Bold|Italic|Oblique|Regular)+$/i, '');
  return NAMES[key(n)] || n.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/-/g, ' ').trim();
}
// The PDF's font names (each font's /BaseFont), read from the file's bytes without rendering it
export function pdfFontNames(bytes) {
  const s = new TextDecoder('latin1').decode(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
  return [...new Set([...s.matchAll(/\/BaseFont\s*\/([^\s/[\]<>()]+)/g)].map((m) => displayName(m[1])))];
}
const probed = new Map();
function installed(name) {
  if (!probed.has(name)) {
    const ff = new FontFace(`probe-${key(name)}`, `local("${name.replace(/"/g, '')}"), local("${name.replace(/\s+/g, '')}")`);
    probed.set(name, ff.load().then(() => true, () => false));
  }
  return probed.get(name);
}
// Of these font names, the ones this device does not have (sorted)
export async function missingFonts(names) {
  const list = [...new Set(names.map((n) => String(n || '').trim()).filter(Boolean))]
    .filter((n) => { const k = key(n); return k && !HOSTED.has(k) && !SKIP.test(k); });
  const out = [];
  for (const n of list) if (!(await installed(n))) out.push(n);
  return out.sort();
}
// The notice: a note that can be closed. kind 'pdf' or 'docx'.
export function fontNotice(names, kind, t = (en) => en) {
  const p = document.createElement('p'); p.className = 'font-notice'; p.setAttribute('role', 'note');
  const list = names.join(', ');
  // v2.21 (9 Dec): the advice in bold; buttons for the page's own Download (open it in Microsoft Word) and
  // "Open in Google Docs instead", where the page has them
  const [lead, advice] = kind === 'pdf'
    ? [t(`This PDF uses fonts that are not installed on this device: ${list}. Edit text shows them in a look-alike, so edited lines can be wider or narrower than the original.`,
      `PDF นี้ใช้แบบอักษรที่ไม่มีในเครื่องนี้: ${list} การแก้ข้อความจะแสดงด้วยแบบอักษรที่คล้ายกัน บรรทัดที่แก้อาจกว้างหรือแคบกว่าเดิม`),
      t('For comments, use Text box instead of Edit text, or download the file and edit it in Adobe Acrobat instead.', 'ถ้าจะเขียนความเห็น ให้ใช้กล่องข้อความแทนการแก้ข้อความ หรือดาวน์โหลดไฟล์ไปแก้ใน Adobe Acrobat แทน')]
    : [t(`This file uses fonts that are not installed on this device: ${list}. They show in a look-alike, so lines and pages can break differently than in Word.`,
      `ไฟล์นี้ใช้แบบอักษรที่ไม่มีในเครื่องนี้: ${list} จึงแสดงด้วยแบบอักษรที่คล้ายกัน การตัดบรรทัดและหน้าอาจต่างจากใน Word`),
      t('Add a Text box instead of typing into the text, or open the file in Microsoft Word or Google Docs instead.', 'ให้เพิ่มกล่องข้อความแทนการพิมพ์ลงในเนื้อความ หรือเปิดไฟล์ใน Microsoft Word หรือ Google Docs แทน')];
  p.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 9v4M12 17h.01"/><path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/></svg><span><span></span> <b></b></span><span class="font-notice-acts"></span><button type="button" class="font-notice-x"></button>';
  p.querySelector('span > span').textContent = lead; p.querySelector('b').textContent = advice;
  const acts = p.querySelector('.font-notice-acts');
  const act = (sel, en, th, tip) => {
    const target = document.querySelector(sel); if (!target) return;
    const b = document.createElement('button'); b.type = 'button'; b.className = 'font-notice-act'; b.textContent = t(en, th); b.title = tip; b.onclick = () => target.click(); acts.append(b);
  };
  if (kind === 'pdf') act('[data-a="dl"]', 'Download for Adobe Acrobat', 'ดาวน์โหลดไปแก้ใน Adobe Acrobat', t('Download the PDF with your marks, then edit it in Adobe Acrobat', 'ดาวน์โหลด PDF พร้อมเครื่องหมาย แล้วแก้ใน Adobe Acrobat'));
  else {
    act('[data-a="dl"]', 'Download for Microsoft Word', 'ดาวน์โหลดไปเปิดใน Microsoft Word', t('Download the file with your edits, then open it in Microsoft Word', 'ดาวน์โหลดไฟล์พร้อมการแก้ไข แล้วเปิดใน Microsoft Word'));
    act('[data-a="google"]', 'Open in Google Docs', 'เปิดใน Google Docs', t('Edit a Google copy instead', 'แก้ไขสำเนา Google แทน'));
  }
  if (!acts.children.length) acts.remove();
  const x = p.querySelector('.font-notice-x'); x.textContent = '×'; x.title = t('Close this note', 'ปิดข้อความนี้'); x.setAttribute('aria-label', x.title);
  x.onclick = () => p.remove();
  return p;
}
