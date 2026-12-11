// Libraries loaded the first time a tool needs them, not with the page. Each URL is fetched once; every caller gets
// the same promise, which resolves to the library's global. The PDF editor keeps its own loaders (pdf-markup.js
// loadLibs, pdf-realtext.js loadFontkit).
const loaded = new Map();

// Subresource integrity: the browser runs a CDN script only if its hash matches, so a changed CDN copy can't run in a
// signed-in page. Values from api.cdnjs.com / data.jsdelivr.com. A new library version needs its new hash here.
// shortcut: pdf.js (pdf-markup.js) loads as an ES module through import(), which takes no hash; upgrade with an
// import map "integrity" entry when the site drops older browsers.
export const SRI = {
  'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js': 'sha512-r22gChDnGvBylk90+2e/ycr3RVrDi8DIOkIGNhJlKfuyQM4tIRAI062MaV8sfjQKYVGjOBaZBOA87z+IhZE9DA==',
  'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js': 'sha512-XMVd28F1oH/O71fzwBnV7HucLxVwtxf26XV8P4wPk26EDxuGZ91N8bsOttmnomcCD3CS5ZMRL50H0GgOHvegtg==',
  'https://cdnjs.cloudflare.com/ajax/libs/pdf-lib/1.17.1/pdf-lib.min.js': 'sha512-z8IYLHO8bTgFqj+yrPyIJnzBDf7DDhWwiEsk4sY+Oe6J2M+WQequeGS7qioI5vT6rXgVRb4K1UVQC5ER7MKzKQ==',
  'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js': 'sha512-dlPw+ytv/6JyepmelABrgeYgHI0O+frEwgfnPdXDTOIZz+eDgfW07QXG02/O8COfivBdGNINy+Vex+lYmJ5rxw==',
  'https://cdn.jsdelivr.net/npm/hyperformula@3.0.1/dist/hyperformula.full.min.js': 'sha256-8OIl6nrHFbA6iC4dSMzU5N4JSPjPMGpJ1hMG29nU4S0=',
  'https://cdn.jsdelivr.net/npm/@pdf-lib/fontkit@1.1.1/dist/fontkit.umd.min.js': 'sha256-2N9WG5+6mOJPLlEw5AlIgJKBu7xVogxBI1nxoKXrNaY=',
};

/** Add a <script> for `url` once; resolves when it has run, rejects (and can be tried again) if it fails. */
export function loadScript(url) {
  if (!loaded.has(url)) {
    loaded.set(url, new Promise((res, rej) => {
      const s = document.createElement('script'); s.src = url; s.crossOrigin = 'anonymous'; s.integrity = SRI[url] || '';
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
/** JSZip: reads and writes .docx, .xlsx and .zip files. */
export const jszip = lib('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js', 'JSZip');
