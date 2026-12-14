/**
 * End-to-end browser verification:
 *   1. Mount DeerFlow's official office-preview extension through its
 *      `artifactPreviews` contract (read-only preview).
 *   2. Layer Univer Docs (DOCX), the embed cell grid (XLSX), and the
 *      MiniPptx editable view (PPTX).
 *   3. Edit -> save fidelity patch -> re-open in DeerFlow preview + engine.
 *
 * This is only an example host integration; the kit itself has no DeerFlow dependency.
 * Requires: npm install, npm run build:deerflow, a DeerFlow checkout
 * (env DEERFLOW_DIR, default ../univer-ooxml-kit-ref/deer-flow-main),
 * Playwright + Chromium.
 */
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync, spawnSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const deerflowDir = path.resolve(root, process.env.DEERFLOW_DIR || '../univer-ooxml-kit-ref/deer-flow-main');
const extRoot = path.join(deerflowDir, 'examples/deerflow-extension-office-preview/deerflow_extension_office_preview');

function assert(cond, msg) {
  if (!cond) throw new Error('ASSERT FAILED: ' + msg);
}

if (!fs.existsSync(path.join(extRoot, 'static/dist/index.mjs'))) {
  console.warn('DeerFlow office-preview extension not found at', extRoot, '- skipping browser integration test.');
  console.warn('Set DEERFLOW_DIR to a DeerFlow checkout containing examples/deerflow-extension-office-preview.');
  process.exit(0);
}

if (!fs.existsSync(path.join(here, 'dist/host.js'))) {
  execFileSync(process.execPath, [path.join(here, 'build.mjs')], { cwd: root, stdio: 'inherit' });
}

function loadPlaywright() {
  try { return createRequire(import.meta.url)('playwright'); } catch (e) {}
  try {
    const globalRoot = execFileSync('npm', ['root', '-g'], { encoding: 'utf8' }).trim();
    return createRequire(path.join(globalRoot, 'noop.js'))('playwright');
  } catch (e) {
    throw new Error('Playwright not found. Install playwright or set NODE_PATH to global node_modules.');
  }
}
const { chromium } = loadPlaywright();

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
  let file;
  if (pathname === '/') file = path.join(here, 'host.html');
  else if (pathname.startsWith('/examples/deerflow/')) file = path.join(root, pathname);
  else if (pathname.startsWith('/engines/')) file = path.join(root, pathname);
  else if (pathname.startsWith('/fixtures/')) file = path.join(root, 'samples', pathname.slice('/fixtures/'.length));
  else if (pathname.startsWith('/deerflow/')) file = path.join(extRoot, pathname.slice('/deerflow/'.length));
  if (!file || (!file.startsWith(root) && !file.startsWith(extRoot))) {
    res.writeHead(404); res.end('not found'); return;
  }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); res.end('not found'); return; }
    if (pathname === '/favicon.ico') { res.writeHead(204); res.end(); return; }
    res.writeHead(200, { 'Content-Type': mimes[path.extname(file)] || 'application/octet-stream' });
    res.end(data);
  });
});
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
const baseUrl = `http://127.0.0.1:${server.address().port}`;

const executablePath = process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH
  || ['/usr/bin/chromium', '/usr/bin/google-chrome'].find((p) => fs.existsSync(p));
const browser = await chromium.launch({
  headless: true,
  executablePath,
  args: ['--no-sandbox'],
});
const page = await browser.newPage();
const pageErrors = [];
page.on('pageerror', (e) => pageErrors.push(e.message));
page.on('console', (m) => { if (m.type() === 'error' && !/favicon/.test(m.text())) pageErrors.push('console: ' + m.text()); });

const outputsDir = path.join(here, 'output');
fs.mkdirSync(outputsDir, { recursive: true });

async function waitPreviewText(predicate, timeout = 20000) {
  const start = Date.now();
  while (Date.now() - start < timeout) {
    const texts = [];
    try {
      texts.push(await page.locator('#preview').innerText());
    } catch (e) {}
    for (const frame of page.frames()) {
      try {
        const t = await frame.evaluate(() => document.body?.innerText || '');
        if (t) texts.push(t);
      } catch (e) {}
    }
    const joined = texts.join('\n');
    if (predicate(joined)) return joined;
    await page.waitForTimeout(150);
  }
  throw new Error('Timed out waiting for DeerFlow preview content');
}

async function mountDeerflow(bytesB64, filename) {
  return page.evaluate(async ({ b64, filename }) => {
    const I = window.OoxmlIntegration;
    const bytes = I.b64ToBytes(b64);
    const container = document.getElementById('preview');
    const r = await I.mountDeerflowPreview(bytes, filename, container);
    return r;
  }, { b64: bytesB64, filename });
}

try {
  await page.goto(baseUrl + '/');
  await page.waitForFunction(() => !!window.OoxmlIntegration, null, { timeout: 30000 });

  /* ================= DOCX: DeerFlow preview -> Univer edit -> patch ================= */
  const docxOriginalB64 = await page.evaluate(async () => {
    const I = window.OoxmlIntegration;
    const bytes = await I.loadBytes('/fixtures/word_real.docx');
    return I.bytesToB64(bytes);
  });

  const docxMount = await mountDeerflow(docxOriginalB64, 'word_real.docx');
  assert(docxMount.contract.id === 'office', 'DeerFlow office-preview contract id');
  assert(docxMount.contract.extensions.includes('docx'), 'DeerFlow preview supports docx');
  assert(docxMount.errors.length === 0, 'DeerFlow docx preview mounted without errors');
  const docxPreviewText = await waitPreviewText((t) => t.includes('真实 Word 文档测试') && t.includes('分页之后的内容'));
  assert(docxPreviewText.includes('普通段落'), 'DeerFlow DOCX preview rendered body text');
  console.log('✓ DOCX 打开：DeerFlow office-preview 渲染成功');

  const docxOpen = await page.evaluate(async (b64) => {
    const I = window.OoxmlIntegration;
    const bytes = I.b64ToBytes(b64);
    return await I.openDocxInUniver(bytes, document.getElementById('editor'));
  }, docxOriginalB64);
  assert(docxOpen.stream.includes('真实 Word 文档测试'), 'Univer loaded DOCX text from HTML');
  assert(docxOpen.htmlLength > 100, 'DOCX HTML imported');

  const docxEdited = await page.evaluate(async () => {
    const I = window.OoxmlIntegration;
    const e1 = I.replaceDocxText('二级标题', '二级标题（Univer 编辑）');
    const e2 = I.replaceDocxText('以及蓝色', '以及Univer编辑的蓝色');
    const patched = await I.patchDocxFromSaved();
    return { e1, e2, patched };
  });
  assert(docxEdited.patched.bytes, 'DOCX patch produced output bytes');
  assert(docxEdited.patched.report.ok, 'DOCX patch report ok');
  assert(docxEdited.patched.report.changed === 2, 'DOCX patch changed 2 paragraphs, got ' + docxEdited.patched.report.changed);
  const docxOutPath = path.join(outputsDir, 'word_patched.docx');
  fs.writeFileSync(docxOutPath, Buffer.from(docxEdited.patched.bytes, 'base64'));
  console.log('✓ DOCX 编辑+回写：Univer 编辑 2 段，保真回写', docxEdited.patched.size, 'bytes');

  const docxReread = await page.evaluate(async (b64) => {
    const I = window.OoxmlIntegration;
    const bytes = I.b64ToBytes(b64);
    const parsed = await I.rereadDocx(b64);
    const preview = await I.mountDeerflowPreview(bytes, 'word_patched.docx', document.getElementById('preview'));
    const editor = await I.openDocxInUniver(bytes, document.getElementById('editor'));
    return { parsed, preview, editor };
  }, docxEdited.patched.bytes);
  assert(docxReread.parsed.text.includes('二级标题（Univer 编辑）'), 'DOCX re-read edited heading');
  assert(docxReread.parsed.text.includes('以及Univer编辑的蓝色'), 'DOCX re-read edited inline text');
  assert(docxReread.parsed.html.includes('<strong>加粗文字</strong>'), 'DOCX bold run preserved');
  assert(docxReread.parsed.html.includes('<em>和斜体</em>'), 'DOCX italic run preserved');
  assert(docxReread.parsed.html.includes('color:#1155CC'), 'DOCX color run preserved');
  assert(docxReread.parsed.html.includes('<h2>二级标题（Univer 编辑）</h2>'), 'DOCX heading format preserved');
  assert(docxReread.editor.stream.includes('二级标题（Univer 编辑）'), 'Univer re-opened patched DOCX');
  const docxPreviewAfter = await waitPreviewText((t) => t.includes('二级标题（Univer 编辑）') && t.includes('以及Univer编辑的蓝色'));
  assert(docxPreviewAfter.includes('加粗文字'), 'DeerFlow preview re-opened patched DOCX');
  console.log('✓ DOCX 重新打开：引擎重读 / Univer 重载 / DeerFlow 预览均校验通过');

  /* ================= PPTX: DeerFlow preview -> MiniPptx edit -> patch ================= */
  const pptxOriginalB64 = await page.evaluate(async () => {
    const I = window.OoxmlIntegration;
    const bytes = await I.loadBytes('/fixtures/pptx_real.pptx');
    return I.bytesToB64(bytes);
  });

  const pptxMount = await mountDeerflow(pptxOriginalB64, 'pptx_real.pptx');
  assert(pptxMount.contract.extensions.includes('pptx'), 'DeerFlow preview supports pptx');
  assert(pptxMount.errors.length === 0, 'DeerFlow pptx preview mounted without errors');
  const pptxPreviewText = await waitPreviewText((t) => t.includes('Quarterly Review'));
  assert(pptxPreviewText.includes('Quarterly Review'), 'DeerFlow PPTX preview rendered slide text');
  console.log('✓ PPTX 打开：DeerFlow office-preview 渲染成功');

  const pptxOpen = await page.evaluate(async (b64) => {
    const I = window.OoxmlIntegration;
    const bytes = I.b64ToBytes(b64);
    return await I.openPptxEditable(bytes, document.getElementById('editor'));
  }, pptxOriginalB64);
  assert(pptxOpen.stats.slides === 3 && pptxOpen.stats.tables === 1, 'MiniPptx parsed slides/table');

  const pptxEdited = await page.evaluate(async () => {
    const I = window.OoxmlIntegration;
    const t = await I.editPptxDom('Quarterly Review 2026');
    const c = await I.editPptxTableCell('Very High');
    const patched = await I.patchPptxFromDom();
    return { t, c, patched };
  });
  assert(pptxEdited.patched.bytes, 'PPTX patch produced output bytes');
  assert(pptxEdited.patched.report.ok, 'PPTX patch report ok');
  assert(pptxEdited.patched.report.changedParts.join(',') === 'ppt/slides/slide1.xml,ppt/slides/slide3.xml', 'PPTX only touched edited slides: ' + pptxEdited.patched.report.changedParts);
  const pptxOutPath = path.join(outputsDir, 'pptx_patched.pptx');
  fs.writeFileSync(pptxOutPath, Buffer.from(pptxEdited.patched.bytes, 'base64'));
  console.log('✓ PPTX 编辑+回写：标题与表格单元格编辑，仅重写 2 个 slide 部件');

  const pptxReread = await page.evaluate(async (b64) => {
    const I = window.OoxmlIntegration;
    const reread = await I.rereadPptx(b64);
    const bytes = I.b64ToBytes(b64);
    const preview = await I.mountDeerflowPreview(bytes, 'pptx_patched.pptx', document.getElementById('preview'));
    const editable = await I.openPptxEditable(bytes, document.getElementById('editor'));
    return { reread, preview, editable };
  }, pptxEdited.patched.bytes);
  assert(pptxReread.reread.title === 'Quarterly Review 2026', 'PPTX re-read edited title');
  assert(pptxReread.reread.tableCell === 'Very High', 'PPTX re-read edited table cell');
  assert(pptxReread.reread.runs?.[0]?.style?.bold === true && pptxReread.reread.runs[0].style.color === '#1F4E79', 'PPTX title style preserved');
  assert(pptxReread.editable.stats.slides === 3, 'MiniPptx re-parsed patched PPTX');
  const pptxPreviewAfter = await waitPreviewText((t) => t.includes('Quarterly Review 2026'));
  assert(pptxPreviewAfter.includes('Quarterly Review 2026'), 'DeerFlow preview re-opened patched PPTX');
  console.log('✓ PPTX 重新打开：引擎重读 / 可编辑视图 / DeerFlow 预览均校验通过');

  /* ================= XLSX: DeerFlow preview -> embed grid edit -> patch ================= */
  const xlsxOriginalB64 = await page.evaluate(async () => {
    const I = window.OoxmlIntegration;
    const bytes = await I.loadBytes('/fixtures/book_real.xlsx');
    return I.bytesToB64(bytes);
  });

  const xlsxMount = await mountDeerflow(xlsxOriginalB64, 'book_real.xlsx');
  assert(xlsxMount.contract.extensions.includes('xlsx'), 'DeerFlow preview supports xlsx');
  assert(xlsxMount.errors.length === 0, 'DeerFlow xlsx preview mounted without errors');
  const xlsxPreviewText = await waitPreviewText((t) => t.includes('销售明细') || t.includes('笔记本') || t.includes('产品'));
  assert(xlsxPreviewText.includes('笔记本') || xlsxPreviewText.includes('产品'), 'DeerFlow XLSX preview rendered sheet data');
  console.log('✓ XLSX 打开：DeerFlow office-preview 渲染成功');

  const xlsxOpen = await page.evaluate(async (b64) => {
    const I = window.OoxmlIntegration;
    const bytes = I.b64ToBytes(b64);
    return await I.openXlsxEditable(bytes, document.getElementById('editor'), 'book_real.xlsx');
  }, xlsxOriginalB64);
  assert(xlsxOpen.format === 'xlsx' && xlsxOpen.sheets === 2, 'embed XLSX grid opened 2 sheets');

  const xlsxEdited = await page.evaluate(async () => {
    const I = window.OoxmlIntegration;
    const cell = I.editXlsxCell(2, 6, 'DeerFlow 编辑款');
    const patched = await I.patchXlsxFromEmbed();
    return { cell, patched };
  });
  assert(xlsxEdited.patched.bytes, 'XLSX patch produced output bytes');
  assert(xlsxEdited.patched.report.ok, 'XLSX patch report ok');
  assert(xlsxEdited.patched.report.sheets.some((s) => s.name === '销售明细' && s.modified >= 1), 'XLSX patch modified 销售明细');
  const xlsxOutPath = path.join(outputsDir, 'xlsx_patched.xlsx');
  fs.writeFileSync(xlsxOutPath, Buffer.from(xlsxEdited.patched.bytes, 'base64'));
  console.log('✓ XLSX 编辑+回写：单元格 F2 编辑，保真回写', xlsxEdited.patched.size, 'bytes');

  const xlsxReread = await page.evaluate(async (b64) => {
    const I = window.OoxmlIntegration;
    const bytes = I.b64ToBytes(b64);
    const reread = await I.rereadXlsx(b64, 'F2');
    const preview = await I.mountDeerflowPreview(bytes, 'book_real_patched.xlsx', document.getElementById('preview'));
    const open = await I.openXlsxEditable(bytes, document.getElementById('editor'), 'book_real_patched.xlsx');
    const editorCell = document.querySelector('.ooxml-embed [data-xlsx-r="2"][data-xlsx-c="6"]')?.textContent;
    return { reread, preview, open, editorCell };
  }, xlsxEdited.patched.bytes);
  assert(xlsxReread.reread.value === 'DeerFlow 编辑款', 'XLSX re-read edited cell');
  assert(xlsxReread.reread.sheets.length === 2, 'XLSX re-read kept both sheets');
  assert(xlsxReread.editorCell === 'DeerFlow 编辑款', 'reopened embed grid shows edited cell');
  const xlsxPreviewAfter = await waitPreviewText((t) => t.includes('DeerFlow 编辑款'));
  assert(xlsxPreviewAfter.includes('DeerFlow 编辑款'), 'DeerFlow preview re-opened patched XLSX');
  console.log('✓ XLSX 重新打开：引擎重读 / 嵌入网格 / DeerFlow 预览均校验通过');

  /* ================= LibreOffice 打开校验（可选） ================= */
  if (fs.existsSync('/usr/bin/soffice') && fs.existsSync('/usr/bin/pdftotext')) {
    const loDir = fs.mkdtempSync(path.join(outputsDir, 'lo-'));
    for (const f of ['word_patched.docx', 'xlsx_patched.xlsx', 'pptx_patched.pptx']) {
      execFileSync('/usr/bin/soffice', ['--headless', '--convert-to', 'pdf', '--outdir', loDir, path.join(outputsDir, f)], { stdio: 'pipe', timeout: 120000 });
      const pdf = path.join(loDir, f.replace(/\.(docx|xlsx|pptx)$/, '.pdf'));
      assert(fs.existsSync(pdf), 'LibreOffice produced PDF for ' + f);
      const txt = execFileSync('/usr/bin/pdftotext', [pdf, '-'], { encoding: 'utf8' });
      if (f.endsWith('.pptx')) {
        assert(txt.includes('Quarterly Review 2026'), 'LibreOffice PPTX PDF contains edited title');
        assert(txt.includes('Very High'), 'LibreOffice PPTX PDF contains edited table cell');
      } else if (f.endsWith('.xlsx')) {
        assert(txt.includes('DeerFlow 编辑款'), 'LibreOffice XLSX PDF contains edited cell');
      } else {
        assert(txt.includes('Univer'), 'LibreOffice DOCX PDF contains edited content');
      }
    }
    fs.rmSync(loDir, { recursive: true, force: true });
    console.log('✓ LibreOffice 可打开并导出 PDF');
  }

  const unexpected = pageErrors.filter((e) => !/Failed to load resource/.test(e));
  assert(unexpected.length === 0, 'no page errors: ' + unexpected.join(' | '));
  console.log('浏览器集成测试全部通过 ✓');
} finally {
  await browser.close();
  server.close();
}
