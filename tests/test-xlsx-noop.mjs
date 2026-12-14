/* 不做任何编辑，回写结果应与原文件完全一致 */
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

for (const f of ['book_real.xlsx', 'book_sst.xlsx']) {
  const bytes = new Uint8Array(fs.readFileSync(f));
  const book = await X.readXlsx(bytes);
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
  const { bytes: out, report } = await X.patchXlsx(bytes, snapshot);
  console.log(f, '→', out ? `有变化 (${report.message})` : '无变化 ✓', '| touched=', report.sheets.map(s=>s.modified+s.added+s.deleted).join(','));
  if (out) fs.writeFileSync(f.replace('.xlsx','_noop.xlsx'), Buffer.from(out));
}
