/**
 * Minimal embed example browser verification:
 *   - mountOoxmlEmbed(container, options) renders preview + basic editing
 *   - save() runs fidelity writeback and calls the host save hook
 *   - DOCX / XLSX / PPTX patched outputs re-open and keep untouched content
 *
 * Requires Playwright + Chromium; skips when Playwright is unavailable.
 */
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { JSDOM } from 'jsdom';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const require = createRequire(import.meta.url);

function assert(cond, msg) {
  if (!cond) throw new Error('ASSERT FAILED: ' + msg);
}

function loadPlaywright() {
  try { return require('playwright'); } catch (e) {}
  try {
    const globalRoot = execFileSync('npm', ['root', '-g'], { encoding: 'utf8' }).trim();
    return createRequire(path.join(globalRoot, 'noop.js'))('playwright');
  } catch (e) {
    return null;
  }
}
const pw = loadPlaywright();
if (!pw) {
  console.warn('Playwright not found; skipping vanilla embed browser test.');
  process.exit(0);
}

const mimes = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.png': 'image/png',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

const server = http.createServer((req, res) => {
  const pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname);
  if (pathname === '/favicon.ico') { res.writeHead(204); res.end(); return; }
  const file = path.join(root, pathname);
  if (!file.startsWith(root)) { res.writeHead(403); res.end(); return; }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); res.end('not found'); return; }
    res.writeHead(200, { 'Content-Type': mimes[path.extname(file)] || 'application/octet-stream' });
    res.end(data);
  });
});
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
const baseUrl = `http://127.0.0.1:${server.address().port}`;
const executablePath = process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH
  || ['/usr/bin/chromium', '/usr/bin/google-chrome'].find((p) => fs.existsSync(p));
const browser = await pw.chromium.launch({ headless: true, executablePath, args: ['--no-sandbox'] });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ooxml-embed-'));

const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');
const core = require(path.join(root, 'engines/core.js'));
globalThis.MiniDocCore = core;
const MiniXlsx = require(path.join(root, 'engines/xlsx.js'));
const MiniPptx = require(path.join(root, 'engines/pptx.js'));

async function savePatched(page, expectedName) {
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    page.click('#save'),
  ]);
  assert(download.suggestedFilename() === expectedName, 'expected patched filename ' + expectedName + ', got ' + download.suggestedFilename());
  const outPath = path.join(tmp, download.suggestedFilename());
  await download.saveAs(outPath);
  return outPath;
}

try {
  const page = await browser.newPage({ acceptDownloads: true });
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push(e.message));
  page.on('console', (m) => { if (m.type() === 'error' && !/favicon/.test(m.text())) pageErrors.push('console: ' + m.text()); });

  await page.goto(baseUrl + '/examples/vanilla/embed.html');
  await page.waitForFunction(() => !!window.__vanilla, null, { timeout: 30000 });
  await page.waitForFunction(() => !!document.querySelector('[data-sample="word_real.docx"]'));

  /* ---------------- DOCX: preview -> edit -> save hook -> re-open ---------------- */
  await page.click('[data-sample="word_real.docx"]');
  await page.waitForSelector('.ooxml-embed[data-format="docx"] .ooxml-embed-doc', { timeout: 20000 });
  const docInitial = await page.locator('.ooxml-embed-doc').innerText();
  assert(docInitial.includes('真实 Word 文档测试'), 'DOCX preview rendered body text');

  await page.evaluate(() => {
    const doc = document.querySelector('.ooxml-embed-doc');
    const h2 = doc.querySelector('h2');
    if (!h2) throw new Error('DOCX heading not found in embed preview');
    h2.textContent = '二级标题（Embed 编辑）';
    h2.dispatchEvent(new Event('input', { bubbles: true }));
    const cell = doc.querySelector('table td');
    if (!cell) throw new Error('DOCX table cell not found in embed preview');
    cell.textContent = 'Embed 表格单元格';
    cell.dispatchEvent(new Event('input', { bubbles: true }));
  });
  const docxOut = await savePatched(page, 'word_real_patched.docx');
  const docxImported = await core.Docx.import(new Uint8Array(fs.readFileSync(docxOut)));
  assert(docxImported.html.includes('二级标题（Embed 编辑）'), 'DOCX re-open contains edited heading');
  assert(docxImported.html.includes('Embed 表格单元格'), 'DOCX re-open contains edited table cell');
  assert(docxImported.html.includes('<strong>加粗文字</strong>'), 'DOCX bold run preserved');
  assert(docxImported.html.includes('<em>和斜体</em>'), 'DOCX italic run preserved');
  assert(docxImported.html.includes('color:#1155CC'), 'DOCX color run preserved');
  console.log('✓ vanilla embed DOCX：预览 / 正文与表格编辑 / 保存回写 / 重开通过');

  /* ---------------- XLSX: preview -> edit cell -> save hook -> re-open ---------------- */
  await page.click('[data-sample="book_real.xlsx"]');
  await page.waitForSelector('.ooxml-embed[data-format="xlsx"] .ooxml-embed-grid', { timeout: 20000 });
  const xlsxCell = await page.evaluate(() => {
    const cells = [...document.querySelectorAll('.ooxml-embed-grid [data-xlsx-r][data-xlsx-c]')];
    const target = cells.find((el) => (el.textContent || '').trim() !== '');
    if (!target) return null;
    const info = {
      r: target.getAttribute('data-xlsx-r'),
      c: target.getAttribute('data-xlsx-c'),
      sheet: target.getAttribute('data-xlsx-sheet'),
    };
    target.textContent = 'Embed Edited';
    target.dispatchEvent(new Event('input', { bubbles: true }));
    return info;
  });
  assert(xlsxCell, 'found an editable XLSX cell');
  await page.click('[data-xlsx-action="add-sheet"]');
  await page.waitForFunction(() => document.querySelectorAll('.ooxml-embed-tab').length === 3, null, { timeout: 10000 });
  page.once('dialog', (dialog) => dialog.accept('汇总表'));
  await page.click('[data-xlsx-action="rename-sheet"]');
  await page.waitForFunction(
    () => [...document.querySelectorAll('.ooxml-embed-tab')].some((el) => el.textContent === '汇总表'),
    null,
    { timeout: 10000 }
  );
  const xlsxOut = await savePatched(page, 'book_real_patched.xlsx');
  const workbook = await MiniXlsx.readXlsx(new Uint8Array(fs.readFileSync(xlsxOut)));
  assert(workbook.sheets.length === 3, 'XLSX re-opened with added sheet');
  assert(workbook.sheets.some((s) => s.name === '汇总表'), 'XLSX renamed sheet persists');
  const sheet = workbook.sheets.find((s) => String(s.sheetId) === xlsxCell.sheet);
  assert(sheet, 'XLSX sheet re-opened');
  const ref = MiniXlsx.rcToRef(Number(xlsxCell.r), Number(xlsxCell.c));
  const cell = sheet.cells.get(ref);
  assert(cell && String(cell.v) === 'Embed Edited', 'XLSX edited cell persists after save');
  console.log('✓ vanilla embed XLSX：预览 / 单元格与工作表操作 / 保存回写 / 重开通过');

  /* ---------------- PPTX: preview -> edit title -> save hook -> re-open ---------------- */
  await page.click('[data-sample="pptx_real.pptx"]');
  await page.waitForSelector('.ooxml-embed[data-format="pptx"] [data-pptx-slide="0"] [data-pptx-edit="1"]', { timeout: 20000 });
  assert(await page.locator('.ooxml-embed .pptx-slide').count() === 3, 'PPTX preview rendered 3 slides');
  await page.evaluate(() => {
    const node = document.querySelector('.ooxml-embed [data-pptx-slide="0"] [data-pptx-edit="1"]');
    if (!node) throw new Error('PPTX editable title not found');
    node.textContent = 'Quarterly Review Embed';
    node.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.click('[data-pptx-action="duplicate-slide"]');
  await page.waitForFunction(
    () => document.querySelectorAll('.ooxml-embed .pptx-slide').length === 4,
    null,
    { timeout: 10000 }
  );
  const pptxOut = await savePatched(page, 'pptx_real_patched.pptx');
  const pptxModel = await MiniPptx.readPptx(new Uint8Array(fs.readFileSync(pptxOut)));
  assert(pptxModel.slides.length === 4, 'PPTX re-open includes duplicated slide');
  const pptxTitle = pptxModel.slides[0].shapes[0].paragraphs[0];
  assert(pptxTitle.text === 'Quarterly Review Embed', 'PPTX re-open contains edited title');
  assert(pptxTitle.runs[0].style.bold === true && pptxTitle.runs[0].style.color === '#1F4E79', 'PPTX title style preserved');
  console.log('✓ vanilla embed PPTX：预览 / 编辑与幻灯片操作 / 保存回写 / 重开通过');

  const eventText = await page.locator('#events').innerText();
  assert(eventText.includes('event open: word_real.docx'), 'host onOpen event fired');
  assert(eventText.includes('event save:'), 'host onSave event fired');
  assert(eventText.includes('save hook: host persisted'), 'host save hook called');

  const unexpected = pageErrors.filter((e) => !/Failed to load resource/.test(e));
  assert(unexpected.length === 0, 'no page errors: ' + unexpected.join(' | '));
  console.log('examples/vanilla 最小嵌入浏览器测试全部通过 ✓');
} finally {
  await browser.close();
  server.close();
  fs.rmSync(tmp, { recursive: true, force: true });
}
