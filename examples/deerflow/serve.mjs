/**
 * Run the DeerFlow host example manually:
 *   DEERFLOW_DIR=/path/to/deer-flow node examples/deerflow/serve.mjs
 * Then open http://127.0.0.1:8787/
 */
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const deerflowDir = path.resolve(root, process.env.DEERFLOW_DIR || '../univer-ooxml-kit-ref/deer-flow-main');
const extRoot = path.join(deerflowDir, 'examples/deerflow-extension-office-preview/deerflow_extension_office_preview');
const port = Number(process.env.PORT || 8787);

if (!fs.existsSync(path.join(extRoot, 'static/dist/index.mjs'))) {
  console.error('DeerFlow office-preview extension not found at:', extRoot);
  console.error('Set DEERFLOW_DIR to a DeerFlow checkout containing examples/deerflow-extension-office-preview.');
  process.exit(1);
}

if (!fs.existsSync(path.join(here, 'dist/host.js'))) {
  execFileSync(process.execPath, [path.join(here, 'build.mjs')], { cwd: root, stdio: 'inherit' });
}

const mimes = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.png': 'image/png',
  '.gif': 'image/gif',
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

server.listen(port, '127.0.0.1', () => {
  console.log(`DeerFlow example host: http://127.0.0.1:${port}/`);
  console.log('DeerFlow extension:', extRoot);
});
