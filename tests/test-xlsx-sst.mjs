import { JSDOM } from 'jsdom';
import fs from 'node:fs';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
import { fileURLToPath as __f } from 'node:url';
process.chdir(__f(new URL('../samples', import.meta.url)));
const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
const core = require('../engines/core.js'); globalThis.MiniDocCore = core;
const X = require('../engines/xlsx.js');

const original = new Uint8Array(fs.readFileSync('book_sst.xlsx'));
const book = await X.readXlsx(original);
console.log('共享字符串:', book.sharedStrings.length, '条');
console.log('前 5 条:', book.sharedStrings.slice(0,5));

const snapshot = { sheets: {} };
for (const sh of book.sheets) {
  const cellData = {};
  for (const [ref, cell] of sh.cells) {
    const rc = X.refToRC(ref);
    cellData[rc.r] = cellData[rc.r] || {};
    cellData[rc.r][rc.c] = { v: cell.v, ...(cell.f ? { f: cell.f } : {}), ...(cell.s ? { s: cell.s } : {}) };
  }
  snapshot.sheets[sh.sheetId] = { name: sh.name, cellData };
}
// 只改一个原本是共享字符串的格子
const s1 = snapshot.sheets['1'];
console.log('改动前 F2 =', s1.cellData[2][6].v);
s1.cellData[2][6].v = '改过的备注';

const { bytes, report } = await X.patchXlsx(original, snapshot);
fs.writeFileSync('book_sst_patched.xlsx', Buffer.from(bytes));
console.log('report:', JSON.stringify(report.sheets), 'stylesAdded=', report.stylesAdded);
