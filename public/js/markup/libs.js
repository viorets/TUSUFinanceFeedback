// Libraries loaded the first time a tool needs them, not with the page. Each URL is fetched once; every caller gets
// the same promise, which resolves to the library's global. The PDF editor keeps its own loaders (pdf-markup.js
// loadLibs, pdf-realtext.js loadFontkit).
const loaded = new Map();

/** Add a <script> for `url` once; resolves when it has run, rejects (and can be tried again) if it fails. */
export function loadScript(url) {
  if (!loaded.has(url)) {
    loaded.set(url, new Promise((res, rej) => {
      const s = document.createElement('script'); s.src = url;
      s.onload = () => res();
      s.onerror = () => { loaded.delete(url); s.remove(); rej(new Error('A part of this tool could not be loaded. Check the internet connection and try again.')); };
      document.head.append(s);
    }));
  }
  return loaded.get(url);
}

const lib = (url, name) => () => (window[name] ? Promise.resolve(window[name]) : loadScript(url).then(() => window[name]));

/** SheetJS: reads Excel and CSV files. */
export const xlsx = lib('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', 'XLSX');
/** Plotly: draws the charts of Chart from Excel and writes their SVG. */
export const plotly = lib('https://cdn.plot.ly/plotly-2.27.0.min.js', 'Plotly');
/** jsdiff: line and word differences (Compare two versions). */
export const jsdiff = lib('https://cdnjs.cloudflare.com/ajax/libs/jsdiff/5.2.0/diff.min.js', 'Diff');
/** JSZip: reads and writes .docx, .xlsx and .zip files. */
export const jszip = lib('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js', 'JSZip');
