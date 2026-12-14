/* demo.html 浏览器冒烟：加载 PPTX -> 编辑 -> 保真回写下载 -> 重新解析校验 */
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { JSDOM } from 'jsdom';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);

function assert(cond, msg) { if (!cond) throw new Error('ASSERT FAILED: ' + msg); }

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
  console.warn('Playwright not found; skipping demo browser smoke test.');
  process.exit(0);
}

const mimes = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8' };
const server = http.createServer((req, res) => {
  const pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname);
  if (pathname === '/favicon.ico') { res.writeHead(204); res.end(); return; }
  const file = path.join(root, pathname === '/' ? 'demo.html' : pathname.slice(1));
  if (!file.startsWith(root)) { res.writeHead(403); res.end(); return; }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); res.end(); return; }
    res.writeHead(200, { 'Content-Type': mimes[path.extname(file)] || 'application/octet-stream' });
    res.end(data);
  });
});
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const baseUrl = `http://127.0.0.1:${server.address().port}`;
const executablePath = process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH
  || ['/usr/bin/chromium', '/usr/bin/google-chrome'].find((p) => fs.existsSync(p));
const browser = await pw.chromium.launch({ headless: true, executablePath, args: ['--no-sandbox'] });
try {
  const page = await browser.newPage({ acceptDownloads: true });
  const errors = [];
  page.on('pageerror', (e) => errors.push(e.message));
  await page.goto(baseUrl + '/demo.html');
  await page.setInputFiles('#file', path.join(root, 'samples/pptx_real.pptx'));
  await page.waitForSelector('#pptxView .pptx-slide', { timeout: 20000 });
  assert(await page.locator('#pptxView .pptx-slide').count() === 3, 'demo rendered 3 slides');

  const title = page.locator('#pptxView [data-pptx-slide="0"] [data-pptx-edit="1"]').first();
  await title.fill('Quarterly Review Demo');
  const [download] = await Promise.all([page.waitForEvent('download'), page.click('#btnPatch')]);
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'ooxml-demo-'));
  const outPath = path.join(tmp, download.suggestedFilename());
  await download.saveAs(outPath);
  assert(download.suggestedFilename() === 'pptx_real_patched.pptx', 'patched filename');

  const dom = new JSDOM('<!doctype html><html></html>');
  globalThis.DOMParser = dom.window.DOMParser;
  globalThis.XMLSerializer = dom.window.XMLSerializer;
  const core = require('../engines/core.js');
  globalThis.MiniDocCore = core;
  const P = require('../engines/pptx.js');
  const model = await P.readPptx(new Uint8Array(fs.readFileSync(outPath)));
  assert(model.slides[0].shapes[0].paragraphs[0].text === 'Quarterly Review Demo', 'demo save patched title');
  assert(errors.length === 0, 'demo page errors: ' + errors.join('; '));
  console.log('demo.html PPTX 浏览器冒烟通过 ✓', fs.statSync(outPath).size, 'bytes');
  fs.rmSync(tmp, { recursive: true, force: true });
} finally {
  await browser.close();
  server.close();
}
