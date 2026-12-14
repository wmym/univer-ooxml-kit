/**
 * Generate committed before/after sample files for examples/deerflow:
 *   files/word_before.docx  -> files/word_edited.docx
 *   files/book_before.xlsx  -> files/book_edited.xlsx
 *   files/pptx_before.pptx  -> files/pptx_edited.pptx
 */
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { JSDOM } from 'jsdom';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const samplesDir = path.join(root, 'samples');
const outDir = path.join(here, 'files');
fs.mkdirSync(outDir, { recursive: true });

const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');

const require = createRequire(import.meta.url);
const core = require(path.join(root, 'engines/core.js'));
globalThis.MiniDocCore = core;
const patch = require(path.join(root, 'engines/patch.js'));
const xlsx = require(path.join(root, 'engines/xlsx.js'));
const pptx = require(path.join(root, 'engines/pptx.js'));

function assert(cond, message) {
  if (!cond) throw new Error('ASSERT FAILED: ' + message);
}

/* ---------------- DOCX ---------------- */
{
  const original = new Uint8Array(fs.readFileSync(path.join(samplesDir, 'word_real.docx')));
  fs.writeFileSync(path.join(outDir, 'word_before.docx'), original);
  const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const files = await core.Zip.read(original);
  const doc = new DOMParser().parseFromString(new TextDecoder().decode(files['word/document.xml']), 'application/xml');
  const body = doc.getElementsByTagNameNS(NS_W, 'body')[0];
  const bodyP = [...body.getElementsByTagNameNS(NS_W, 'p')].filter((p) => {
    let n = p.parentNode;
    while (n && n !== body) { if (n.localName === 'tbl') return false; n = n.parentNode; }
    return true;
  });
  const texts = bodyP.map((p) => [...p.getElementsByTagNameNS(NS_W, 't')].map((t) => t.textContent).join(''));
  const edited = texts.map((t) => {
    if (t === '二级标题') return '二级标题（DeerFlow 编辑）';
    if (t.includes('以及蓝色')) return t.replace('以及蓝色', '以及DeerFlow编辑的蓝色');
    return t;
  });
  const snapshot = { body: { dataStream: edited.map((t) => t + '\r').join(''), textRuns: [], paragraphs: [] } };
  const { bytes, report } = await patch.patchDocx(original, snapshot);
  assert(bytes && report.ok && report.changed === 2, 'DOCX example patch');
  fs.writeFileSync(path.join(outDir, 'word_edited.docx'), Buffer.from(bytes));
  console.log('word_before.docx -> word_edited.docx', bytes.length, 'bytes');
}

/* ---------------- XLSX ---------------- */
{
  const original = new Uint8Array(fs.readFileSync(path.join(samplesDir, 'book_real.xlsx')));
  fs.writeFileSync(path.join(outDir, 'book_before.xlsx'), original);
  const wb = await xlsx.readXlsx(original);
  const snapshot = { sheets: {} };
  for (const sh of wb.sheets) {
    const cellData = {};
    for (const [ref, cell] of sh.cells) {
      const rc = xlsx.refToRC(ref);
      cellData[rc.r] = cellData[rc.r] || {};
      const next = { v: cell.v };
      if (cell.f) next.f = cell.f;
      if (cell.s) next.s = cell.s;
      cellData[rc.r][rc.c] = next;
    }
    snapshot.sheets[sh.sheetId] = { name: sh.name, cellData };
  }
  const first = snapshot.sheets[wb.sheets[0].sheetId];
  first.cellData[2][6].v = 'DeerFlow 编辑款';
  const { bytes, report } = await xlsx.patchXlsx(original, snapshot);
  assert(bytes && report.ok, 'XLSX example patch');
  fs.writeFileSync(path.join(outDir, 'book_edited.xlsx'), Buffer.from(bytes));
  console.log('book_before.xlsx -> book_edited.xlsx', bytes.length, 'bytes');
}

/* ---------------- PPTX ---------------- */
{
  const original = new Uint8Array(fs.readFileSync(path.join(samplesDir, 'pptx_real.pptx')));
  fs.writeFileSync(path.join(outDir, 'pptx_before.pptx'), original);
  const model = await pptx.readPptx(original);
  const snapshot = pptx.buildSnapshot(model);
  snapshot.slides[0].shapes[0].paragraphs[0] = 'Quarterly Review 2026';
  const tableShape = snapshot.slides[2].shapes.find((s) => s.kind === 'table');
  assert(tableShape && tableShape.rows[1] && tableShape.rows[1][1], 'PPTX example table cell found');
  tableShape.rows[1][1].paragraphs[0] = 'Very High';
  const { bytes, report } = await pptx.patchPptx(original, snapshot);
  assert(bytes && report.ok, 'PPTX example patch');
  fs.writeFileSync(path.join(outDir, 'pptx_edited.pptx'), Buffer.from(bytes));
  console.log('pptx_before.pptx -> pptx_edited.pptx', bytes.length, 'bytes');
}
