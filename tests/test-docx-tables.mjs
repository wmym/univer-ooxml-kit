/*
 * DOCX 表格单元格编辑：保真回写、非改动部件字节一致、幂等、LibreOffice 可打开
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
const dom = new JSDOM('<!doctype html><html><body></body></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');

const core = require('../engines/core.js');
globalThis.MiniDocCore = core;
const { patchDocx } = require('../engines/patch.js');

function assert(cond, msg) {
  if (!cond) throw new Error('ASSERT FAILED: ' + msg);
}

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const original = new Uint8Array(fs.readFileSync(path.join(root, 'samples', 'word_real.docx')));

function paragraphText(p) {
  return [...p.getElementsByTagNameNS(NS_W, 't')].map((t) => t.textContent).join('');
}

function snapshotFromDocxDoc(doc) {
  const body = doc.getElementsByTagNameNS(NS_W, 'body')[0];
  const allP = [...body.getElementsByTagNameNS(NS_W, 'p')];
  const bodyP = allP.filter((p) => {
    let n = p.parentNode;
    while (n && n !== body) {
      if (n.localName === 'tbl') return false;
      n = n.parentNode;
    }
    return true;
  });
  const texts = bodyP.map(paragraphText);
  const tables = [...body.getElementsByTagNameNS(NS_W, 'tbl')].map((tbl) => ({
    rows: [...tbl.children].filter((c) => c.localName === 'tr').map((tr) => ({
      cells: [...tr.children].filter((c) => c.localName === 'tc').map((tc) => ({
        paragraphs: [...tc.children].filter((c) => c.localName === 'p').map(paragraphText),
      })),
    })),
  }));
  return {
    body: { dataStream: texts.map((t) => t + '\r').join(''), textRuns: [], paragraphs: [] },
    tables,
  };
}

async function parseDocumentXml(bytes) {
  const files = await core.Zip.read(bytes);
  const xml = new TextDecoder().decode(files['word/document.xml']);
  return DOMParser.prototype ? new DOMParser().parseFromString(xml, 'application/xml') : null;
}

const srcFiles = await core.Zip.read(original);
const originalDoc = new DOMParser().parseFromString(
  new TextDecoder().decode(srcFiles['word/document.xml']), 'application/xml'
);
const snapshot = snapshotFromDocxDoc(originalDoc);
assert(snapshot.tables.length === 1, 'sample has 1 table');
assert(snapshot.tables[0].rows.length === 2 && snapshot.tables[0].rows[0].cells.length === 3, 'table 2x3');

snapshot.tables[0].rows[0].cells[1].paragraphs[0] = '列B（已改）';
snapshot.tables[0].rows[1].cells[0].paragraphs[0] = '新数据1';
snapshot.tables[0].rows[1].cells[2].paragraphs[0] = '新数据3';

const { bytes, report } = await patchDocx(original, snapshot);
assert(bytes, 'table patch produced bytes');
assert(report.ok, 'report ok');
assert(report.tableCellsChanged === 3, '3 table cells changed, got ' + report.tableCellsChanged);
assert(report.changed === 3, 'changed count includes table cells');
assert(report.tables === 1, 'table count reported');

const imported = await core.Docx.import(bytes);
assert(imported.html.includes('列B（已改）'), 'reopened html has edited header cell');
assert(imported.html.includes('新数据1') && imported.html.includes('新数据3'), 'reopened html has edited body cells');
assert(imported.html.includes('列A') && imported.html.includes('数据2'), 'untouched cells kept');
assert(/<table>[\s\S]*<\/table>/.test(imported.html), 'table structure kept');

const outFiles = await core.Zip.read(bytes);
for (const name of Object.keys(srcFiles)) {
  if (name === 'word/document.xml') continue;
  const a = srcFiles[name], b = outFiles[name];
  assert(b && a.length === b.length && a.every((v, i) => v === b[i]), 'untouched part byte-identical: ' + name);
}
const docXml = new TextDecoder().decode(outFiles['word/document.xml']);
assert(docXml.includes('<w:tbl>') && docXml.includes('<w:tcPr>'), 'table XML preserved');

// 段落文本不变、只改表格：正文不变，表格改动生效
const reopenedSnapshot = snapshotFromDocxDoc(
  new DOMParser().parseFromString(docXml, 'application/xml')
);
const noop = await patchDocx(bytes, reopenedSnapshot);
assert(noop.bytes === null, 'reopened table file no-op idempotent: ' + noop.report.message);

// 仅正文段落改动仍可用，且表格快照不匹配时安全跳过
const mixed = snapshotFromDocxDoc(originalDoc);
const plainIdx = mixed.body.dataStream.split('\r').findIndex((t) => t.includes('分页之后'));
const lines = mixed.body.dataStream.split('\r');
lines[plainIdx] = '分页之后的内容已被修改。';
mixed.body.dataStream = lines.join('\r');
mixed.tables[0].rows.pop(); // 行数不匹配 -> 跳过并上报
const mixedRes = await patchDocx(original, mixed);
assert(mixedRes.bytes, 'mixed paragraph patch works');
assert(mixedRes.report.skipped.some((s) => s.table === 0), 'mismatched table skipped');
const mixedHtml = (await core.Docx.import(mixedRes.bytes)).html;
assert(mixedHtml.includes('分页之后的内容已被修改。'), 'paragraph change applied');
assert(mixedHtml.includes('列A') && mixedHtml.includes('数据1'), 'table preserved when skipped');

if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docx-tbl-'));
  try {
    const outPath = path.join(tmp, 'word.docx');
    fs.writeFileSync(outPath, Buffer.from(bytes));
    execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', tmp, outPath], { stdio: 'pipe', timeout: 120000 });
    const txt = execFileSync('/usr/bin/pdftotext', [path.join(tmp, 'word.pdf'), '-'], { encoding: 'utf8' });
    const compact = txt.replace(/\s+/g, '');
    assert(compact.includes('列B（已改）') && compact.includes('新数据1'), 'pdf contains edited table cells');
    console.log('LibreOffice 表格单元格校验通过');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
}

console.log('DOCX 表格编辑测试通过 ✓');
