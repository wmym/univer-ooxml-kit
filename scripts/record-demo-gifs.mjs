/**
 * Record reproducible demo GIFs with Playwright (headless Chromium) + ffmpeg.
 *
 *   node scripts/record-demo-gifs.mjs
 *   DEERFLOW_DIR=/path/to/deer-flow node scripts/record-demo-gifs.mjs
 *
 * Requires: ffmpeg/ffprobe, Playwright + Chromium, and (for the DeerFlow GIF)
 * a DeerFlow checkout containing examples/deerflow-extension-office-preview.
 * Outputs 960px-wide, 10fps GIFs into assets/.
 */
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync, spawnSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { JSDOM } from 'jsdom';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '..');
const assetsDir = path.join(root, 'assets');
const deerflowDir = path.resolve(root, process.env.DEERFLOW_DIR || '../univer-ooxml-kit-ref/deer-flow-main');
const extRoot = path.join(deerflowDir, 'examples/deerflow-extension-office-preview/deerflow_extension_office_preview');
const require = createRequire(import.meta.url);

const WIDTH = 960;
const HEIGHT = 700;
const FPS = 10;
const FRAME_MS = 1000 / FPS;
const MAX_COLORS = 128;
const ffmpeg = process.env.FFMPEG || (fs.existsSync('/usr/bin/ffmpeg') ? '/usr/bin/ffmpeg' : 'ffmpeg');
const ffprobe = process.env.FFPROBE || (fs.existsSync('/usr/bin/ffprobe') ? '/usr/bin/ffprobe' : 'ffprobe');

function assert(cond, msg) {
  if (!cond) throw new Error('ASSERT FAILED: ' + msg);
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function loadPlaywright() {
  try { return require('playwright'); } catch (e) {}
  try {
    const globalRoot = execFileSync('npm', ['root', '-g'], { encoding: 'utf8' }).trim();
    return createRequire(path.join(globalRoot, 'noop.js'))('playwright');
  } catch (e) {
    return null;
  }
}

function loadEngines() {
  const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
  globalThis.DOMParser = dom.window.DOMParser;
  globalThis.XMLSerializer = dom.window.XMLSerializer;
  globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
  globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');
  const core = require(path.join(root, 'engines/core.js'));
  globalThis.MiniDocCore = core;
  const xlsx = require(path.join(root, 'engines/xlsx.js'));
  const pptx = require(path.join(root, 'engines/pptx.js'));
  return { core, xlsx, pptx };
}

const { core, xlsx: MiniXlsx, pptx: MiniPptx } = loadEngines();

if (!fs.existsSync(path.join(root, 'examples/deerflow/dist/host.js'))) {
  execFileSync(process.execPath, [path.join(root, 'examples/deerflow/build.mjs')], { cwd: root, stdio: 'inherit' });
}
const hasDeerflow = fs.existsSync(path.join(extRoot, 'static/dist/index.mjs'));

const mimes = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.png': 'image/png',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

const server = http.createServer((req, res) => {
  const pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname);
  if (pathname === '/favicon.ico') { res.writeHead(204); res.end(); return; }
  let file;
  if (pathname === '/') file = path.join(root, 'examples/deerflow/host.html');
  else if (pathname.startsWith('/deerflow/')) file = path.join(extRoot, pathname.slice('/deerflow/'.length));
  else if (pathname.startsWith('/fixtures/')) file = path.join(root, 'samples', pathname.slice('/fixtures/'.length));
  else file = path.join(root, pathname);
  if (!file.startsWith(root) && !file.startsWith(extRoot)) {
    res.writeHead(403); res.end('forbidden'); return;
  }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); res.end('not found'); return; }
    res.writeHead(200, { 'Content-Type': mimes[path.extname(file)] || 'application/octet-stream' });
    res.end(data);
  });
});
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
const baseUrl = `http://127.0.0.1:${server.address().port}`;

const pw = loadPlaywright();
if (!pw) {
  server.close();
  console.error('Playwright not found. Install playwright or expose global node_modules.');
  process.exit(1);
}
const executablePath = process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH
  || ['/usr/bin/chromium', '/usr/bin/google-chrome'].find((p) => fs.existsSync(p));
const browser = await pw.chromium.launch({ headless: true, executablePath, args: ['--no-sandbox'] });
fs.mkdirSync(assetsDir, { recursive: true });

class FrameRecorder {
  constructor(page, name) {
    this.page = page;
    this.name = name;
    this.running = false;
    this.count = 0;
    this.dir = fs.mkdtempSync(path.join(os.tmpdir(), `ooxml-gif-${name}-`));
    this.promise = null;
  }
  start() {
    if (this.running) return;
    this.running = true;
    this.promise = this.loop();
  }
  async loop() {
    while (this.running) {
      const t = Date.now();
      const file = path.join(this.dir, `frame_${String(this.count).padStart(4, '0')}.jpg`);
      await this.page.screenshot({ path: file, type: 'jpeg', quality: 80 });
      this.count++;
      const wait = Math.max(0, FRAME_MS - (Date.now() - t));
      if (wait) await sleep(wait);
    }
  }
  async stop() {
    this.running = false;
    if (this.promise) await this.promise;
    return this.dir;
  }
}

async function installOverlay(page) {
  await page.evaluate(() => {
    if (document.getElementById('demo-caption')) return;
    const style = document.createElement('style');
    style.id = 'demo-overlay-style';
    style.textContent = `
      #demo-caption {
        position: fixed; left: 0; right: 0; bottom: 0; z-index: 2147483647;
        padding: 10px 18px; color: #fff; font: 500 13.5px/1.45 system-ui, -apple-system, "PingFang SC", "Microsoft YaHei", sans-serif;
        background: linear-gradient(90deg, rgba(20,24,38,.93), rgba(30,38,62,.88));
        border-top: 1px solid rgba(120,140,230,.55);
        box-shadow: 0 -4px 18px rgba(0,0,0,.18);
        pointer-events: none; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
      }
      #demo-cursor {
        position: fixed; left: 24px; top: 24px; width: 15px; height: 15px; border-radius: 50%;
        background: rgba(66,87,214,.88); border: 2px solid #fff; z-index: 2147483646;
        box-shadow: 0 2px 6px rgba(0,0,0,.35); pointer-events: none; opacity: 0;
        transform: translate(-50%, -50%); transition: left .18s ease, top .18s ease, opacity .12s ease;
      }
      #demo-cursor.pulse::after {
        content: ''; position: absolute; inset: -6px; border-radius: 50%;
        border: 2px solid rgba(66,87,214,.75); animation: demo-pulse .45s ease-out forwards;
      }
      @keyframes demo-pulse { from { transform: scale(.55); opacity: 1; } to { transform: scale(1.55); opacity: 0; } }
    `;
    document.head.appendChild(style);
    const caption = document.createElement('div');
    caption.id = 'demo-caption';
    document.body.appendChild(caption);
    const cursor = document.createElement('div');
    cursor.id = 'demo-cursor';
    document.body.appendChild(cursor);
  });
}

async function setCaption(page, text) {
  await page.evaluate((value) => {
    const el = document.getElementById('demo-caption');
    if (el) el.textContent = value;
  }, text);
}

async function movePointer(page, x, y) {
  await page.evaluate(({ px, py }) => {
    const c = document.getElementById('demo-cursor');
    if (!c) return;
    c.style.opacity = '1';
    c.style.left = px + 'px';
    c.style.top = py + 'px';
  }, { px: x, py: y });
  await sleep(230);
}

async function pulseCursor(page) {
  await page.evaluate(() => {
    const c = document.getElementById('demo-cursor');
    if (!c) return;
    c.classList.remove('pulse');
    void c.offsetWidth;
    c.classList.add('pulse');
  });
  await sleep(110);
}

async function pointerClick(page, target) {
  const loc = typeof target === 'string' ? page.locator(target).first() : target;
  await loc.scrollIntoViewIfNeeded().catch(() => {});
  await sleep(180);
  const box = await loc.boundingBox();
  if (!box) throw new Error('click target not visible: ' + (typeof target === 'string' ? target : String(target)));
  await movePointer(page, box.x + box.width / 2, box.y + box.height / 2);
  await pulseCursor(page);
  await loc.click();
}

async function typeText(page, text, delay = 42) {
  for (const ch of text) {
    await page.keyboard.insertText(ch);
    await sleep(delay);
  }
}

async function replaceText(page, selector, text) {
  const loc = page.locator(selector).first();
  await loc.scrollIntoViewIfNeeded().catch(() => {});
  await sleep(220);
  const box = await loc.boundingBox();
  if (!box) throw new Error('edit target not visible: ' + selector);
  await movePointer(page, box.x + Math.min(box.width / 2, 120), box.y + box.height / 2);
  await pulseCursor(page);
  await loc.click();
  await page.evaluate((sel) => {
    const el = document.querySelector(sel);
    if (!el) throw new Error('edit target missing: ' + sel);
    const range = document.createRange();
    range.selectNodeContents(el);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
  }, selector);
  await sleep(220);
  await typeText(page, text);
  await sleep(350);
}

async function waitPreviewText(page, predicate, timeout = 25000) {
  const start = Date.now();
  while (Date.now() - start < timeout) {
    const texts = [];
    try { texts.push(await page.locator('#preview').innerText()); } catch (e) {}
    for (const frame of page.frames()) {
      try {
        const t = await frame.evaluate(() => document.body?.innerText || '');
        if (t) texts.push(t);
      } catch (e) {}
    }
    const joined = texts.join('\n');
    if (predicate(joined)) return joined;
    await sleep(150);
  }
  throw new Error('Timed out waiting for DeerFlow preview content');
}

async function clickDownload(page, action) {
  const [download] = await Promise.all([page.waitForEvent('download'), action()]);
  return download;
}

function encodeGif(framesDir, outFile, colors = MAX_COLORS) {
  const vf = [
    `fps=${FPS}`,
    `scale=${WIDTH}:-1:flags=lanczos`,
    'split[s0][s1]',
  ].join(',')
    + `;[s0]palettegen=max_colors=${colors}:stats_mode=diff[p]`
    + ';[s1][p]paletteuse=dither=bayer:bayer_scale=3:diff_mode=rectangle';
  const res = spawnSync(ffmpeg, [
    '-y', '-loglevel', 'error',
    '-framerate', String(FPS),
    '-i', path.join(framesDir, 'frame_%04d.jpg'),
    '-vf', vf,
    '-loop', '0',
    outFile,
  ], { encoding: 'utf8' });
  if (res.status !== 0) throw new Error('ffmpeg failed: ' + (res.stderr || res.stdout));
}

function probeGif(file) {
  const res = spawnSync(ffprobe, [
    '-v', 'error', '-select_streams', 'v:0',
    '-show_entries', 'stream=width,height,r_frame_rate',
    '-show_entries', 'format=duration,size',
    '-of', 'json', file,
  ], { encoding: 'utf8' });
  if (res.status !== 0) throw new Error('ffprobe failed: ' + res.stderr);
  const info = JSON.parse(res.stdout);
  const stream = info.streams?.[0] || {};
  const [num, den] = String(stream.r_frame_rate || '0/1').split('/').map(Number);
  return {
    width: Number(stream.width),
    height: Number(stream.height),
    fps: den ? num / den : 0,
    duration: Number(info.format?.duration || 0),
    size: Number(info.format?.size || fs.statSync(file).size),
  };
}

const results = [];

async function recordGif(name, run) {
  const context = await browser.newContext({
    viewport: { width: WIDTH, height: HEIGHT },
    deviceScaleFactor: 1,
    acceptDownloads: true,
    locale: 'zh-CN',
  });
  const page = await context.newPage();
  page.setDefaultTimeout(30000);
  const pageErrors = [];
  page.on('pageerror', (e) => pageErrors.push(e.message));
  page.on('console', (m) => {
    if (m.type() === 'error' && !/favicon/.test(m.text())) pageErrors.push('console: ' + m.text());
  });
  const rec = new FrameRecorder(page, name);
  const downloadDir = fs.mkdtempSync(path.join(os.tmpdir(), `ooxml-gif-dl-${name}-`));
  let framesDir = null;
  try {
    await run(page, rec, downloadDir);
    await sleep(300);
    framesDir = await rec.stop();
    const outFile = path.join(assetsDir, `${name}.gif`);
    encodeGif(framesDir, outFile);
    let info = probeGif(outFile);
    if (info.size > 3 * 1024 * 1024) {
      encodeGif(framesDir, outFile, 96);
      info = probeGif(outFile);
    }
    assert(info.width >= 800 && info.width <= 1000, `${name}: GIF width ${info.width}px outside 800-1000px`);
    assert(info.fps >= 10 && info.fps <= 15, `${name}: GIF fps ${info.fps} outside 10-15fps`);
    const unexpected = pageErrors.filter((e) => !/Failed to load resource/.test(e));
    assert(unexpected.length === 0, `${name}: page errors: ${unexpected.join(' | ')}`);
    const summary = {
      name: `${name}.gif`,
      width: info.width,
      height: info.height,
      fps: Number(info.fps.toFixed(2)),
      duration: Number(info.duration.toFixed(2)),
      bytes: info.size,
    };
    results.push(summary);
    console.log(`✓ assets/${summary.name} — ${(summary.bytes / 1024 / 1024).toFixed(2)} MB, ${summary.width}×${summary.height}, ${summary.fps} fps, ${summary.duration}s`);
  } finally {
    if (rec.running) {
      try { await rec.stop(); } catch (e) {}
    }
    if (framesDir) fs.rmSync(framesDir, { recursive: true, force: true });
    else if (rec.dir && fs.existsSync(rec.dir)) fs.rmSync(rec.dir, { recursive: true, force: true });
    fs.rmSync(downloadDir, { recursive: true, force: true });
    await context.close();
  }
}

async function recordVanillaDocx() {
  await recordGif('docx-open-edit-save-reopen', async (page, rec, dl) => {
    await page.goto(baseUrl + '/examples/vanilla/embed.html');
    await page.waitForFunction(() => !!window.__vanilla, null, { timeout: 30000 });
    await installOverlay(page);
    await setCaption(page, '1 / 4 · 打开 DOCX：本地解析并渲染预览');
    rec.start();
    await sleep(650);

    await pointerClick(page, '[data-sample="word_real.docx"]');
    await page.waitForSelector('.ooxml-embed[data-format="docx"] .ooxml-embed-doc', { timeout: 20000 });
    const initial = await page.locator('.ooxml-embed-doc').innerText();
    assert(initial.includes('真实 Word 文档测试'), 'DOCX initial preview rendered');
    await sleep(1300);

    await setCaption(page, '2 / 4 · 直接编辑二级标题（contenteditable）');
    await replaceText(page, '.ooxml-embed-doc h2', '二级标题（嵌入编辑）');
    await page.waitForFunction(() => document.getElementById('events')?.textContent.includes('event change: docx'));
    await sleep(650);

    await setCaption(page, '3 / 4 · 保存回写：宿主的 save 回调收到保真字节');
    const download = await clickDownload(page, () => pointerClick(page, '#save'));
    assert(download.suggestedFilename() === 'word_real_patched.docx', 'DOCX patched download name');
    const savedPath = path.join(dl, 'word_real_patched.docx');
    await download.saveAs(savedPath);
    await page.waitForFunction(() => document.getElementById('events')?.textContent.includes('save hook: host persisted'));
    const parsed = await core.Docx.import(new Uint8Array(fs.readFileSync(savedPath)));
    assert(parsed.html.includes('二级标题（嵌入编辑）'), 'DOCX saved file contains edited heading');
    assert(parsed.html.includes('<strong>加粗文字</strong>') && parsed.html.includes('<em>和斜体</em>') && parsed.html.includes('color:#1155CC'), 'DOCX saved file preserved inline styles');
    await sleep(1100);

    await setCaption(page, '4 / 4 · 重新打开回写文件：编辑生效，样式保留');
    await page.locator('#file').setInputFiles(savedPath);
    await page.waitForFunction(() => document.getElementById('state')?.textContent.includes('word_real_patched.docx'));
    await page.waitForFunction(() => {
      const doc = document.querySelector('.ooxml-embed-doc');
      return !!doc && doc.innerText.includes('二级标题（嵌入编辑）');
    });
    const reopened = await page.evaluate(() => document.querySelector('.ooxml-embed-doc').innerHTML);
    assert(reopened.includes('<strong>加粗文字</strong>') && reopened.includes('<em>和斜体</em>') && reopened.includes('color:#1155CC'), 'DOCX reopened preview preserved styles');
    await sleep(1700);
  });
}

async function recordVanillaXlsx() {
  await recordGif('xlsx-edit-cell-save', async (page, rec, dl) => {
    await page.goto(baseUrl + '/examples/vanilla/embed.html');
    await page.waitForFunction(() => !!window.__vanilla, null, { timeout: 30000 });
    await installOverlay(page);
    await setCaption(page, '1 / 4 · 打开 XLSX：浏览工作表与单元格');
    rec.start();
    await sleep(650);

    await pointerClick(page, '[data-sample="book_real.xlsx"]');
    await page.waitForSelector('.ooxml-embed[data-format="xlsx"] .ooxml-embed-grid', { timeout: 20000 });
    const initialCell = await page.locator('.ooxml-embed [data-xlsx-r="2"][data-xlsx-c="6"]').innerText();
    assert(initialCell === '旗舰款', 'XLSX initial F2 value');
    await sleep(1300);

    await setCaption(page, '2 / 4 · 编辑 F2 单元格（销售明细）');
    await replaceText(page, '.ooxml-embed [data-xlsx-r="2"][data-xlsx-c="6"]', 'DeerFlow 编辑款');
    await page.waitForFunction(() => document.getElementById('events')?.textContent.includes('event change: xlsx'));
    await sleep(650);

    await setCaption(page, '3 / 4 · 保存回写：仅更新发生变化的单元格');
    const download = await clickDownload(page, () => pointerClick(page, '#save'));
    assert(download.suggestedFilename() === 'book_real_patched.xlsx', 'XLSX patched download name');
    const savedPath = path.join(dl, 'book_real_patched.xlsx');
    await download.saveAs(savedPath);
    await page.waitForFunction(() => document.getElementById('events')?.textContent.includes('save hook: host persisted'));
    const wb = await MiniXlsx.readXlsx(new Uint8Array(fs.readFileSync(savedPath)));
    const f2 = wb.sheets[0].cells.get('F2');
    assert(wb.sheets.length === 2 && f2 && String(f2.v) === 'DeerFlow 编辑款', 'XLSX saved file contains edited F2');
    await sleep(1100);

    await setCaption(page, '4 / 4 · 重新打开回写文件：单元格值与工作表保留');
    await page.locator('#file').setInputFiles(savedPath);
    await page.waitForFunction(() => document.getElementById('state')?.textContent.includes('book_real_patched.xlsx'));
    await page.waitForFunction(() => {
      const cell = document.querySelector('.ooxml-embed [data-xlsx-r="2"][data-xlsx-c="6"]');
      return !!cell && cell.textContent === 'DeerFlow 编辑款';
    });
    assert(await page.locator('.ooxml-embed-tab').count() === 2, 'XLSX reopened kept 2 sheets');
    await sleep(1700);
  });
}

async function recordVanillaPptx() {
  await recordGif('pptx-edit-title-table-save', async (page, rec, dl) => {
    await page.goto(baseUrl + '/examples/vanilla/embed.html');
    await page.waitForFunction(() => !!window.__vanilla, null, { timeout: 30000 });
    await installOverlay(page);
    await setCaption(page, '1 / 5 · 打开 PPTX：渲染 3 页可编辑幻灯片');
    rec.start();
    await sleep(650);

    await pointerClick(page, '[data-sample="pptx_real.pptx"]');
    await page.waitForSelector('.ooxml-embed[data-format="pptx"] [data-pptx-slide="0"] [data-pptx-edit="1"]', { timeout: 20000 });
    assert(await page.locator('.ooxml-embed .pptx-slide').count() === 3, 'PPTX rendered 3 slides');
    await sleep(1300);

    await setCaption(page, '2 / 5 · 编辑第 1 页标题');
    await replaceText(page, '.ooxml-embed [data-pptx-slide="0"] [data-pptx-edit="1"]', 'Quarterly Review 2026');
    await page.waitForFunction(() => document.getElementById('events')?.textContent.includes('event change: pptx'));
    await sleep(500);

    await setCaption(page, '3 / 5 · 编辑第 3 页表格单元格');
    await replaceText(page, '.ooxml-embed [data-pptx-slide="2"] [data-pptx-edit="1"][data-cell-r="1"][data-cell-c="1"]', 'Very High');
    await sleep(700);

    await setCaption(page, '4 / 5 · 保存回写：仅重写被修改的 slide 部件');
    await page.evaluate(() => window.scrollTo({ top: 0, behavior: 'smooth' }));
    await sleep(500);
    const download = await clickDownload(page, () => pointerClick(page, '#save'));
    assert(download.suggestedFilename() === 'pptx_real_patched.pptx', 'PPTX patched download name');
    const savedPath = path.join(dl, 'pptx_real_patched.pptx');
    await download.saveAs(savedPath);
    await page.waitForFunction(() => document.getElementById('events')?.textContent.includes('save hook: host persisted'));
    const model = await MiniPptx.readPptx(new Uint8Array(fs.readFileSync(savedPath)));
    const title = model.slides[0].shapes[0].paragraphs[0];
    const table = model.slides[2].shapes.find((s) => s.kind === 'table');
    assert(model.slides.length === 3, 'PPTX saved file kept 3 slides');
    assert(title.text === 'Quarterly Review 2026' && title.runs[0].style.bold === true && title.runs[0].style.color === '#1F4E79', 'PPTX saved title and style');
    assert(table.rows[1][1].paragraphs[0].text === 'Very High', 'PPTX saved table cell');
    await sleep(1050);

    await setCaption(page, '5 / 5 · 重新打开回写文件：标题与表格均生效');
    await page.locator('#file').setInputFiles(savedPath);
    await page.waitForFunction(() => document.getElementById('state')?.textContent.includes('pptx_real_patched.pptx'));
    await page.waitForFunction(() => {
      const node = document.querySelector('.ooxml-embed [data-pptx-slide="0"] [data-pptx-edit="1"]');
      return !!node && node.textContent === 'Quarterly Review 2026';
    });
    await sleep(1000);
    await page.evaluate(() => {
      const node = document.querySelector('.ooxml-embed [data-pptx-slide="2"] [data-pptx-edit="1"][data-cell-r="1"][data-cell-c="1"]');
      node?.scrollIntoView({ block: 'center', behavior: 'smooth' });
    });
    await sleep(1200);
  });
}

async function recordDeerflow() {
  await recordGif('deerflow-office-preview-edit-save', async (page, rec, dl) => {
    await page.goto(baseUrl + '/');
    await page.waitForFunction(() => !!window.OoxmlIntegration, null, { timeout: 30000 });
    await installOverlay(page);
    await setCaption(page, '1 / 4 · DeerFlow office-preview 只读预览（artifactPreviews 契约）');
    rec.start();
    await sleep(650);

    await pointerClick(page, 'button[data-format="docx"][data-action="open"]');
    await page.waitForFunction(() => window.OoxmlIntegration?.state?.currentFormat === 'docx' && !!window.OoxmlIntegration?.state?.fDocument);
    await waitPreviewText(page, (t) => t.includes('真实 Word 文档测试'));
    await page.waitForFunction(() => document.getElementById('uiStatus')?.textContent.includes('已加载 word_real.docx'));
    await sleep(1700);

    await setCaption(page, '2 / 4 · 右侧 Univer Docs 编辑文字，左侧保留 DeerFlow 只读预览');
    await pointerClick(page, 'button[data-format="docx"][data-action="edit"]');
    await page.waitForFunction(() => document.getElementById('uiStatus')?.textContent.includes('已编辑 2 段'));
    await sleep(1400);

    await setCaption(page, '3 / 4 · 保存回写：宿主保存接口收到保真字节并可下载');
    const download = await clickDownload(page, () => pointerClick(page, 'button[data-format="docx"][data-action="save"]'));
    assert(download.suggestedFilename() === 'word_patched.docx', 'DeerFlow DOCX download name');
    const savedPath = path.join(dl, 'word_patched.docx');
    await download.saveAs(savedPath);
    await page.waitForFunction(() => document.getElementById('uiStatus')?.textContent.includes('保存回写成功'));
    const parsed = await core.Docx.import(new Uint8Array(fs.readFileSync(savedPath)));
    assert(parsed.html.includes('二级标题（Univer 编辑）') && parsed.html.includes('以及Univer编辑的蓝色'), 'DeerFlow patched DOCX contains edits');
    assert(parsed.html.includes('<strong>加粗文字</strong>') && parsed.html.includes('<em>和斜体</em>') && parsed.html.includes('color:#1155CC'), 'DeerFlow patched DOCX preserved styles');
    await sleep(1300);

    await setCaption(page, '4 / 4 · 重新挂载 DeerFlow 预览 + 编辑器：校验写回生效、样式保留');
    await pointerClick(page, 'button[data-format="docx"][data-action="reopen"]');
    await page.waitForFunction(() => document.getElementById('uiStatus')?.textContent.includes('重新打开校验通过'));
    await waitPreviewText(page, (t) => t.includes('二级标题（Univer 编辑）'));
    const stateCheck = await page.evaluate(async () => {
      const I = window.OoxmlIntegration;
      const res = await I.rereadDocx(I.bytesToB64(I.state.docx.original));
      return { text: res.text, html: res.html };
    });
    assert(stateCheck.text.includes('二级标题（Univer 编辑）') && stateCheck.text.includes('以及Univer编辑的蓝色'), 'DeerFlow reopened DOCX edited text');
    assert(stateCheck.html.includes('<strong>加粗文字</strong>') && stateCheck.html.includes('color:#1155CC'), 'DeerFlow reopened DOCX styles');
    await sleep(1900);
  });
}

try {
  const filter = process.argv.slice(2);
  const wanted = (key) => filter.length === 0 || filter.includes(key);
  if (wanted('docx')) await recordVanillaDocx();
  if (wanted('xlsx')) await recordVanillaXlsx();
  if (wanted('pptx')) await recordVanillaPptx();
  if (wanted('deerflow')) {
    if (hasDeerflow) {
      await recordDeerflow();
    } else {
      console.warn('DeerFlow office-preview extension not found at', extRoot, '- skipping DeerFlow GIF.');
    }
  }
  const total = results.reduce((sum, r) => sum + r.bytes, 0);
  console.log(`\n录制完成：${results.length} 张 GIF，合计 ${(total / 1024 / 1024).toFixed(2)} MB`);
  for (const r of results) {
    console.log(`- assets/${r.name}: ${(r.bytes / 1024).toFixed(1)} KB, ${r.width}×${r.height}, ${r.fps} fps, ${r.duration}s`);
  }
} finally {
  await browser.close();
  server.close();
}
