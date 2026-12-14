/* PPTX 引擎：读取、幂等、编辑回写、格式保真、其他部件字节不变、LibreOffice 可打开 */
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

const samplePath = path.join(root, 'samples', 'pptx_real.pptx');
const bytes = new Uint8Array(fs.readFileSync(samplePath));

const model = await P.readPptx(bytes);
assert(model.stats.slides === 3, '3 slides');
assert(model.stats.tables === 1, '1 table');
assert(model.stats.shapes === 8, '8 text shapes');
assert(model.stats.paragraphs === 19, '19 paragraphs');
const slide3Table = model.slides[2].shapes.find((s) => s.kind === 'table');
assert(slide3Table && slide3Table.rows.length === 3 && slide3Table.rows[1][1].paragraphs[0].text === 'High', 'table cell read');

/* ---------- 无编辑幂等 ---------- */
{
  const snap = P.buildSnapshot(model);
  const res = await P.patchPptx(bytes, snap);
  assert(res.bytes === null, 'no-op returns bytes=null');
  assert(res.report.changedParts.length === 0, 'no changed parts');
  assert(res.report.paragraphsChanged === 0, 'no paragraphs changed');
}

/* ---------- DOM 编辑同步 ---------- */
{
  const m2 = await P.readPptx(bytes);
  const html = P.renderPptxHtml(m2, { editable: true });
  const host = dom.window.document.createElement('div');
  host.innerHTML = html;
  const editTitle = host.querySelector('[data-shape-id="2"][data-para-index="0"]');
  assert(editTitle, 'editable title node rendered');
  editTitle.textContent = 'Quarterly Review DOM';
  P.applyDomEdits(m2, host);
  assert(m2.slides[0].shapes[0].paragraphs[0].text === 'Quarterly Review DOM', 'DOM edit applied');
}

/* ---------- 文本编辑 / 混排 / 表格 / 段落增删 ---------- */
const edited = await P.readPptx(bytes);
// slide 0 title
edited.slides[0].shapes[0].paragraphs[0].text = 'Quarterly Review 2026';
// slide 1 mixed run paragraph
edited.slides[1].shapes[1].paragraphs[0].text = 'Native OOXML text stays very editable.';
// slide 1 bullet list: change first, keep second, replace third with two paragraphs
{
  const sh = edited.slides[1].shapes.find((s) => s.id === '4');
  sh.paragraphs[0].text = 'Bullet one edited';
  sh.paragraphs[2].text = 'New tail paragraph';
  sh.paragraphs.push({ text: 'Added bullet', runs: [{ text: 'Added bullet' }], bullet: true, level: 0 });
}
// slide 2 table cell
{
  const tbl = edited.slides[2].shapes.find((s) => s.kind === 'table');
  tbl.rows[1][1].paragraphs[0].text = 'Very High';
}
const snap = P.buildSnapshot(edited);
const result = await P.patchPptx(bytes, snap);
assert(result.bytes !== null, 'patch produced bytes');
assert(result.report.ok, 'report ok');
assert(result.report.slidesTouched === 3, '3 slides touched, got ' + result.report.slidesTouched);
assert(result.report.changedParts.join(',') === 'ppt/slides/slide1.xml,ppt/slides/slide2.xml,ppt/slides/slide3.xml', 'changed parts: ' + result.report.changedParts);

const outBytes = result.bytes;
const srcFiles = await core.Zip.read(bytes);
const outFiles = await core.Zip.read(outBytes);
const changedSet = new Set(result.report.changedParts);
assert(changedSet.size === 3, '3 changed parts');
for (const name of Object.keys(srcFiles)) {
  const a = srcFiles[name], b = outFiles[name];
  assert(b, 'part missing: ' + name);
  if (changedSet.has(name)) continue;
  assert(a.length === b.length && a.every((v, i) => v === b[i]), 'unchanged part byte-identical: ' + name);
}
for (const name of Object.keys(outFiles)) assert(srcFiles[name], 'unexpected part: ' + name);

const reread = await P.readPptx(outBytes);
assert(reread.slides[0].shapes[0].paragraphs[0].text === 'Quarterly Review 2026', 'title persisted');
assert(reread.slides[0].shapes[0].paragraphs[0].runs[0].style.bold === true, 'title bold preserved');
assert(reread.slides[0].shapes[0].paragraphs[0].runs[0].style.color === '#1F4E79', 'title color preserved');

const mixed = reread.slides[1].shapes[1].paragraphs[0];
assert(mixed.text === 'Native OOXML text stays very editable.', 'mixed text persisted');
assert(mixed.runs[0].text.startsWith('Native OOXML') && mixed.runs[0].style.bold === true && mixed.runs[0].style.color === '#C00000', 'first run keeps bold red rPr: ' + JSON.stringify(mixed.runs[0]));
assert(mixed.runs.some((r) => r.text.includes('text stays') && !r.style.bold), 'second run remains non-bold');

const bullets = reread.slides[1].shapes.find((s) => s.id === '4').paragraphs;
assert(bullets.length === 4, 'paragraph inserted, got ' + bullets.length);
assert(bullets[0].text === 'Bullet one edited' && bullets[0].bullet === true, 'bullet 0 edited');
const italicRun = bullets[1].runs.find((r) => r.text.includes('italic'));
assert(italicRun && italicRun.style.italic === true && italicRun.style.color === '#2E75B6', 'italic run style preserved');
assert(bullets[3].text === 'Added bullet' && bullets[3].bullet === true, 'inserted paragraph keeps bullet format');

const rtbl = reread.slides[2].shapes.find((s) => s.kind === 'table');
assert(rtbl.rows[1][1].paragraphs[0].text === 'Very High', 'table cell persisted');
assert(rtbl.rows[0][0].paragraphs[0].text === 'Metric', 'table header untouched');
assert(reread.slides[2].shapes.find((s) => s.kind === 'shape' && s.id === '4' && s.name === 'Text 1').paragraphs[0].text === 'Footer stays intact', 'footer untouched');

/* ---------- 保存回写后再次无改动应幂等 ---------- */
{
  const res2 = await P.patchPptx(outBytes, P.buildSnapshot(reread));
  assert(res2.bytes === null, 'reopened file no-op idempotent');
}

/* ---------- 错误输入 ---------- */
let threw = false;
try { await P.readPptx(new Uint8Array([1, 2, 3, 4])); } catch (e) { threw = true; }
assert(threw, 'invalid pptx rejected');

/* ---------- LibreOffice 可打开并转为 PDF + 文本校验 ---------- */
if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-check-'));
  const outPath = path.join(tmp, 'edited.pptx');
  fs.writeFileSync(outPath, Buffer.from(outBytes));
  try {
    execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', tmp, outPath], { stdio: 'pipe', timeout: 120000 });
    const pdf = path.join(tmp, 'edited.pdf');
    assert(fs.existsSync(pdf), 'soffice produced pdf');
    const txt = execFileSync('/usr/bin/pdftotext', [pdf, '-'], { encoding: 'utf8' });
    assert(txt.includes('Quarterly Review 2026'), 'pdf contains edited title');
    assert(txt.includes('Very High'), 'pdf contains edited table cell');
    assert(txt.includes('Added bullet'), 'pdf contains inserted bullet');
    console.log('LibreOffice PDF 校验通过');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
} else {
  console.log('未找到 soffice/pdftotext，跳过 LibreOffice 校验');
}

console.log('PPTX 全部测试通过 ✓', '|', result.report.message);
