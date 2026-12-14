// Excel cell styles (v2.26 security): values from an uploaded file must not break out of style="…".
// node tools/test-xlsx-css.mjs
import assert from 'node:assert/strict';
import { cellCss } from '../public/js/markup/xlsx-core.js';

const evil = cellCss({ font: { name: 'x\'" onmouseover="alert(1)', size: '9" onclick="x' }, alignment: { horizontal: '"><img src=x onerror=alert(1)>' } }, [], 'a');
assert.ok(!/["<>()]/.test(evil), `unsafe characters left: ${evil}`);
assert.match(evil, /text-align:left/);
const ok = cellCss({ font: { name: 'TH Sarabun New', size: 14, bold: true }, alignment: { horizontal: 'center' } }, [], 'a');
assert.match(ok, /font-family:'TH Sarabun New'/);
assert.match(ok, /font-size:14pt/);
assert.match(ok, /text-align:center/);
assert.match(cellCss({ font: { name: 'ไทยสารบรรณ' } }, [], 1), /font-family:'ไทยสารบรรณ'.*text-align:right/);
assert.match(cellCss({ font: { name: 'อังสนา' } }, [], 1), /font-family:'อังสนา'/); // Thai vowel and tone marks kept
console.log('ok xlsx cell css');
