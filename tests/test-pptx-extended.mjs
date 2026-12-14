/* PPTX 扩展能力：幻灯片复制/删除/重排、表格行列增删、文本框增删、空白新建页 */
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

const core = require('../engines/core.js');
globalThis.MiniDocCore = core;
const P = require('../engines/pptx.js');

function assert(cond, msg) {
  if (!cond) throw new Error('ASSERT FAILED: ' + msg);
}

const bytes = new Uint8Array(fs.readFileSync(path.join(root, 'samples', 'pptx_real.pptx')));

/* ---------- 幻灯片复制 / 重排 / 删除 ---------- */
{
  const model = await P.readPptx(bytes);
  P.duplicateModelSlide(model, 0); // [0, copy(1), 1, 2]
  assert(model.slides.length === 4, 'duplicated slide in model');
  model.slides[1].shapes[0].paragraphs[0].text = 'Copied Title';
  P.moveModelSlide(model, 1, 3); // [0, 1, 2, copy]
  P.deleteModelSlide(model, 1); // remove original slide 2 -> [0, 2, copy]
  P.moveModelSlide(model, 0, 1); // reorder existing -> [2, 0, copy]
  assert(model.slides.length === 3, 'model slides after delete');
  const snap = P.buildSnapshot(model);
  const res = await P.patchPptx(bytes, snap);
  assert(res.bytes, 'slide ops produced bytes');
  assert(res.report.ok, 'report ok');
  assert(res.report.slidesAdded === 1 && res.report.slidesDeleted === 1, 'added/deleted counts: ' + JSON.stringify(res.report));
  assert(res.report.slidesReordered, 'reorder flagged');
  assert(res.report.changedParts.includes('ppt/presentation.xml'), 'presentation changed');
  assert(res.report.changedParts.includes('ppt/_rels/presentation.xml.rels'), 'presentation rels changed');
  assert(res.report.changedParts.includes('[Content_Types].xml'), 'content types changed');

  const reread = await P.readPptx(res.bytes);
  assert(reread.slides.length === 3, 'reopened slide count 3, got ' + reread.slides.length);
  assert(reread.slides[0].shapes[0].paragraphs[0].text === 'Metrics', 'slide3 moved to index 0');
  assert(reread.slides[1].shapes[0].paragraphs[0].text === 'Quarterly Review', 'slide1 kept at index 1');
  assert(reread.slides[2].shapes[0].paragraphs[0].text === 'Copied Title', 'copied slide moved to end and edited');
  assert(reread.slides[2].shapes[0].paragraphs[0].runs[0].style.bold === true, 'copied slide preserves style');

  // 非改动部件字节一致（除幻灯片/元数据部件外）
  const srcFiles = await core.Zip.read(bytes);
  const outFiles = await core.Zip.read(res.bytes);
  const allowed = new Set([
    ...res.report.changedParts,
    'ppt/slides/slide2.xml',
    'ppt/slides/_rels/slide2.xml.rels',
    'ppt/notesSlides/notesSlide2.xml',
    'ppt/notesSlides/_rels/notesSlide2.xml.rels',
  ]);
  for (const name of Object.keys(srcFiles)) {
    if (allowed.has(name)) continue;
    const a = srcFiles[name], b = outFiles[name];
    assert(b, 'part missing: ' + name);
    assert(a.length === b.length && a.every((v, i) => v === b[i]), 'untouched part byte-identical: ' + name);
  }
  assert(!outFiles['ppt/slides/slide2.xml'], 'deleted slide part removed');
  assert(outFiles['ppt/slides/slide4.xml'], 'new slide part created');

  // 重开后再无改动幂等
  const noop = await P.patchPptx(res.bytes, P.buildSnapshot(reread));
  assert(noop.bytes === null, 'reopened slide-ops file no-op idempotent');

  // LibreOffice 可打开
  if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-ext-'));
    try {
      const outPath = path.join(tmp, 'slides.pptx');
      fs.writeFileSync(outPath, Buffer.from(res.bytes));
      execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', tmp, outPath], { stdio: 'pipe', timeout: 120000 });
      const txt = execFileSync('/usr/bin/pdftotext', [path.join(tmp, 'slides.pdf'), '-'], { encoding: 'utf8' });
      assert(txt.includes('Copied Title'), 'pdf has copied slide title');
      assert(txt.includes('Metrics'), 'pdf has kept slide 3');
      assert(!txt.includes('Native OOXML text stays very editable.'), 'deleted slide content absent');
      console.log('LibreOffice 幻灯片增删重排校验通过');
    } finally {
      fs.rmSync(tmp, { recursive: true, force: true });
    }
  }
}

/* ---------- 表格行列增删 + 单元格回写 ---------- */
{
  // 增加一行一列：3x3 -> 4x4
  const model = await P.readPptx(bytes);
  const table = model.slides[2].shapes.find((s) => s.kind === 'table');
  assert(table.rows.length === 3 && table.rows[0].length === 3, 'sample table starts at 3x3');
  P.addTableRow(table);
  table.rows[3][1].paragraphs[0].text = 'New Row Cell';
  P.addTableColumn(table);
  table.rows[0][3].paragraphs[0].text = 'Extra';
  const res = await P.patchPptx(bytes, P.buildSnapshot(model));
  assert(res.bytes, 'table grow produced bytes');
  assert(res.report.tableRowsAdded === 1 && res.report.tableColsAdded === 1, 'row/col added counts: ' + JSON.stringify(res.report));
  assert(res.report.changedParts.join(',') === 'ppt/slides/slide3.xml', 'only slide3 changed: ' + res.report.changedParts);

  const reread = await P.readPptx(res.bytes);
  const rtbl = reread.slides[2].shapes.find((s) => s.kind === 'table');
  assert(rtbl.rows.length === 4 && rtbl.rows[0].length === 4, 'reopened table dims 4x4, got ' + rtbl.rows.length + 'x' + rtbl.rows[0].length);
  assert(rtbl.rows[0][0].paragraphs[0].text === 'Metric', 'header cell kept');
  assert(rtbl.rows[0][3].paragraphs[0].text === 'Extra', 'new col cell persisted');
  assert(rtbl.rows[3][1].paragraphs[0].text === 'New Row Cell', 'new row cell persisted');
  const noop = await P.patchPptx(res.bytes, P.buildSnapshot(reread));
  assert(noop.bytes === null, 'table grow file no-op idempotent');

  // 删除一行一列：3x3 -> 2x2，按目标快照位置回写
  const model2 = await P.readPptx(bytes);
  const table2 = model2.slides[2].shapes.find((s) => s.kind === 'table');
  P.deleteTableRow(table2, 1);
  P.deleteTableColumn(table2, 2);
  assert(table2.rows.length === 2 && table2.rows[0].length === 2, 'model table dims 2x2');
  const res2 = await P.patchPptx(bytes, P.buildSnapshot(model2));
  assert(res2.bytes, 'table shrink produced bytes');
  assert(res2.report.tableRowsDeleted === 1 && res2.report.tableColsDeleted === 1, 'row/col deleted counts: ' + JSON.stringify(res2.report));
  const reread2 = await P.readPptx(res2.bytes);
  const rtbl2 = reread2.slides[2].shapes.find((s) => s.kind === 'table');
  assert(rtbl2.rows.length === 2 && rtbl2.rows[0].length === 2, 'reopened table dims 2x2, got ' + rtbl2.rows.length + 'x' + rtbl2.rows[0].length);
  // 目标快照 [原行0, 原行2] 已按位置回写
  assert(rtbl2.rows[0][0].paragraphs[0].text === 'Metric', 'shrink header stays');
  assert(rtbl2.rows[1][0].paragraphs[0].text === table2.rows[1][0].paragraphs[0].text, 'shrink second row follows snapshot');
  const noop2 = await P.patchPptx(res2.bytes, P.buildSnapshot(reread2));
  assert(noop2.bytes === null, 'table shrink file no-op idempotent');

  if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-tbl-'));
    try {
      const outPath = path.join(tmp, 'table.pptx');
      fs.writeFileSync(outPath, Buffer.from(res.bytes));
      execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', tmp, outPath], { stdio: 'pipe', timeout: 120000 });
      const txt = execFileSync('/usr/bin/pdftotext', [path.join(tmp, 'table.pdf'), '-'], { encoding: 'utf8' });
      assert(txt.includes('New Row Cell') && txt.includes('Extra'), 'pdf has new table row/col text');
      console.log('LibreOffice 表格行列增删校验通过');
    } finally {
      fs.rmSync(tmp, { recursive: true, force: true });
    }
  }
}

/* ---------- 文本框新增 / 删除 + 空白页 ---------- */
{
  const snap = P.buildSnapshot(await P.readPptx(bytes));
  // 删除第 3 页 footer 形状（id=4, name=Text 1）
  snap.slides[2].shapes.push({ id: '4', name: 'Text 1', kind: 'shape', deleted: true });
  // 第 1 页新增文本框
  snap.slides[0].shapes.push({ new: true, kind: 'shape', name: 'Added Box', x: 914400, y: 3000000, cx: 3000000, cy: 600000, paragraphs: ['Added text box'] });
  // 追加一张空白新页
  snap.slides.push({ newSlide: true, shapes: [{ new: true, kind: 'shape', x: 914400, y: 914400, cx: 4000000, cy: 800000, paragraphs: ['Blank slide text'] }] });
  const res = await P.patchPptx(bytes, snap);
  assert(res.bytes, 'shape add/delete + blank slide produced bytes');
  assert(res.report.shapesAdded === 2 && res.report.shapesDeleted === 1, 'shape counts: ' + JSON.stringify(res.report));
  assert(res.report.slidesAdded === 1, 'blank slide added');
  const reread = await P.readPptx(res.bytes);
  assert(reread.slides.length === 4, '4 slides after blank add');
  const s1 = reread.slides[0];
  assert(s1.shapes.some((s) => s.name === 'Added Box' && s.paragraphs[0].text === 'Added text box'), 'new text box exists');
  const s3 = reread.slides[2];
  assert(!s3.shapes.some((s) => s.name === 'Text 1'), 'footer text shape deleted');
  assert(s3.shapes.find((s) => s.kind === 'table'), 'table shape still kept after deleting footer');
  const s4 = reread.slides[3];
  assert(s4.shapes.some((s) => s.paragraphs[0].text === 'Blank slide text'), 'blank slide has text box');
  const noop = await P.patchPptx(res.bytes, P.buildSnapshot(reread));
  assert(noop.bytes === null, 'shape/slide add file no-op idempotent');

  if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-shape-'));
    try {
      const outPath = path.join(tmp, 'shape.pptx');
      fs.writeFileSync(outPath, Buffer.from(res.bytes));
      execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', tmp, outPath], { stdio: 'pipe', timeout: 120000 });
      const txt = execFileSync('/usr/bin/pdftotext', [path.join(tmp, 'shape.pdf'), '-'], { encoding: 'utf8' });
      assert(txt.includes('Added text box') && txt.includes('Blank slide text'), 'pdf has added text boxes');
      console.log('LibreOffice 文本框与空白页校验通过');
    } finally {
      fs.rmSync(tmp, { recursive: true, force: true });
    }
  }
}

console.log('PPTX 扩展测试通过 ✓');
