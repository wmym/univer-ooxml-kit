/*
 * XLSX 扩展能力：工作表新增/重命名/删除、合并单元格更新、数字格式样式、
 * 公式与缓存值、非改动部件字节一致、幂等、LibreOffice 可打开
 */
import { JSDOM } from 'jsdom';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath as __f } from 'node:url';

const require = createRequire(import.meta.url);
const root = path.resolve(__f(new URL('..', import.meta.url)));
const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');

const core = require('../engines/core.js');
globalThis.MiniDocCore = core;
const X = require('../engines/xlsx.js');

function assert(cond, msg) {
  if (!cond) throw new Error('ASSERT FAILED: ' + msg);
}

function snapshotFromBook(book) {
  const out = { sheets: {} };
  for (const sh of book.sheets) {
    const cellData = {};
    for (const [ref, cell] of sh.cells) {
      const rc = X.refToRC(ref);
      if (!rc) continue;
      cellData[rc.r] = cellData[rc.r] || {};
      const next = { v: cell.v };
      if (cell.f) next.f = cell.f;
      if (cell.s) next.s = cell.s;
      cellData[rc.r][rc.c] = next;
    }
    const entry = { name: sh.name, cellData };
    if (Array.isArray(sh.merges) && sh.merges.length) entry.merges = sh.merges.slice();
    out.sheets[sh.sheetId] = entry;
  }
  return out;
}

const original = new Uint8Array(fs.readFileSync(path.join(root, 'samples', 'book_real.xlsx')));
const book = await X.readXlsx(original);
assert(book.sheets.length === 2, 'sample has 2 sheets');
assert(book.sheets[0].merges.includes('A7:D7'), 'sample merge A7:D7 read');

/* ---------- 重命名 / 删除 / 新增 + 合并区 + 数字格式 + 公式 ---------- */
let resultBytes;
{
  const snapshot = snapshotFromBook(book);
  const s1 = snapshot.sheets[book.sheets[0].sheetId];
  s1.name = '销售汇总';
  s1.merges = ['A7:D7', 'F9:G10'];
  s1.cellData[4][4] = { v: 0.25, s: { nf: '0.00%' } };
  s1.cellData[9] = {
    1: { v: 'Summary Cell' },
    2: { f: 'SUM(1,2)', v: 3 },
    3: { v: 1234.5, s: { bl: 1, cl: { rgb: '#ff0000' }, nf: '#,##0.00' } },
  };
  snapshot.sheets[book.sheets[1].sheetId] = { name: book.sheets[1].name, deleted: true };
  snapshot.sheets.new = {
    name: '新增表',
    new: true,
    cellData: {
      1: { 1: { v: 'New Sheet Cell' } },
      2: { 2: { f: '1+2', v: 3 } },
      3: { 1: { v: 'styled', s: { bl: 1, bg: { rgb: '#ffff00' } } } },
    },
    merges: ['A5:B5'],
  };

  const { bytes, report } = await X.patchXlsx(original, snapshot);
  assert(bytes, 'patch produced bytes: ' + report.message);
  assert(report.ok, 'report ok');
  assert(report.sheetsRenamed === 1, 'one sheet renamed: ' + JSON.stringify(report));
  assert(report.sheetsDeleted === 1, 'one sheet deleted');
  assert(report.sheetsAdded === 1, 'one sheet added');
  assert(report.mergesUpdated >= 1, 'merges updated');
  assert(report.numFmtsAdded >= 2, 'custom number formats added: ' + report.numFmtsAdded);
  assert(report.stylesAdded >= 3, 'styles added: ' + report.stylesAdded);
  assert(report.changedParts.includes('xl/workbook.xml'), 'workbook changed');
  assert(report.changedParts.includes('xl/_rels/workbook.xml.rels'), 'workbook rels changed');
  assert(report.changedParts.includes('[Content_Types].xml'), 'content types changed');
  assert(report.changedParts.includes('xl/styles.xml'), 'styles changed');
  resultBytes = bytes;

  const reread = await X.readXlsx(bytes);
  assert(reread.sheets.length === 2, '2 sheets after delete+add, got ' + reread.sheets.length);
  assert(reread.sheets[0].name === '销售汇总', 'renamed sheet persisted');
  assert(reread.sheets[1].name === '新增表', 'new sheet persisted');
  assert(reread.sheets[0].merges.includes('F9:G10'), 'new merge persisted: ' + reread.sheets[0].merges);
  assert(reread.sheets[0].merges.includes('A7:D7'), 'old merge kept');
  assert(reread.sheets[1].merges.includes('A5:B5'), 'new sheet merge persisted');
  assert(reread.sheets[0].cells.get('A9').v === 'Summary Cell', 'new sheet1 cell persisted');
  assert(reread.sheets[0].cells.get('B9').f === 'SUM(1,2)', 'new sheet1 formula persisted');
  assert(reread.sheets[1].cells.get('A1').v === 'New Sheet Cell', 'new sheet cell persisted');
  assert(reread.sheets[1].cells.get('B2').f === '1+2', 'new sheet formula persisted');

  const outFiles = await core.Zip.read(bytes);
  const srcFiles = await core.Zip.read(original);
  const allowed = new Set(report.changedParts);
  allowed.add('xl/worksheets/sheet2.xml');
  allowed.add('xl/worksheets/_rels/sheet2.xml.rels');
  for (const name of Object.keys(srcFiles)) {
    if (allowed.has(name) || name.startsWith('xl/worksheets/sheet2.xml')) continue;
    const a = srcFiles[name], b = outFiles[name];
    assert(b, 'part missing: ' + name);
    assert(a.length === b.length && a.every((v, i) => v === b[i]), 'untouched part byte-identical: ' + name);
  }
  assert(!outFiles['xl/worksheets/sheet2.xml'], 'deleted sheet part removed');
  const sheet1Xml = new TextDecoder().decode(outFiles['xl/worksheets/sheet1.xml'] || srcFiles['xl/worksheets/sheet1.xml']);
  assert(sheet1Xml.includes('conditionalFormatting'), 'conditional formatting preserved');
  assert(sheet1Xml.includes('dataValidation'), 'data validation preserved');
  const stylesXml = new TextDecoder().decode(outFiles['xl/styles.xml']);
  assert(stylesXml.includes('formatCode="0.00%"'), 'percent format code in styles.xml');
  assert(stylesXml.includes('formatCode="#,##0.00"'), 'thousands format code in styles.xml');
  assert(/applyNumberFormat="1"/.test(stylesXml), 'xf applyNumberFormat set');

  const wbXml = new TextDecoder().decode(outFiles['xl/workbook.xml']);
  assert(/fullCalcOnLoad="1"/.test(wbXml), 'fullCalcOnLoad set for formulas');

  // 幂等：重开后的快照再回写应无变化
  const noop = await X.patchXlsx(bytes, snapshotFromBook(reread));
  assert(noop.bytes === null, 'reopened file no-op idempotent: ' + noop.report.message);

  // LibreOffice 可打开
  if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-ext-'));
    try {
      const outPath = path.join(tmp, 'book.xlsx');
      fs.writeFileSync(outPath, Buffer.from(bytes));
      execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', tmp, outPath], { stdio: 'pipe', timeout: 120000 });
      const txt = execFileSync('/usr/bin/pdftotext', [path.join(tmp, 'book.pdf'), '-'], { encoding: 'utf8' });
      assert(txt.includes('New Sheet Cell') && txt.includes('Summary Cell'), 'pdf contains new cells');
      console.log('LibreOffice 工作表/合并区/数字格式校验通过');
    } finally {
      fs.rmSync(tmp, { recursive: true, force: true });
    }
  }
}

/* ---------- 单表场景：只改样式与合并区，非改动部件字节级保留 ---------- */
{
  const only = book.sheets[0];
  const snapshot = snapshotFromBook({ sheets: [only] });
  const sh = snapshot.sheets[only.sheetId];
  sh.merges = ['A7:D7'];
  sh.cellData[1][1] = { v: 'Styled Header', s: { bl: 1, it: 1, fs: 14, nf: '0.00' } };
  const { bytes, report } = await X.patchXlsx(original, snapshot);
  // 原文件有两张表而快照只剩一张且未标 deleted：只处理匹配到的已有表，不应删除另一张
  const reread = await X.readXlsx(bytes || original);
  assert(report.ok, 'single sheet style patch ok');
  if (bytes) {
    assert(reread.sheets.length === 2, 'unmatched existing sheet kept');
    const outFiles = await core.Zip.read(bytes);
    const srcFiles = await core.Zip.read(original);
    for (const name of Object.keys(srcFiles)) {
      if (report.changedParts.includes(name)) continue;
      const a = srcFiles[name], b = outFiles[name];
      assert(b && a.length === b.length && a.every((v, i) => v === b[i]), 'style-only untouched part identical: ' + name);
    }
  }
}

/* ---------- 禁止删除最后一张工作表 ---------- */
{
  const snapshot = snapshotFromBook(book);
  for (const id of Object.keys(snapshot.sheets)) {
    snapshot.sheets[id] = { name: snapshot.sheets[id].name, deleted: true };
  }
  const { bytes, report } = await X.patchXlsx(original, snapshot);
  assert(bytes === null && report.ok === false, 'deleting all sheets rejected');
  assert(/至少保留一个工作表/.test(report.message), 'reject message');
}

console.log('XLSX 扩展测试通过 ✓');
