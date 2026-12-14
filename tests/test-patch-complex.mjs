/**
 * 复杂元素场景：超链接 / 域代码 / 页眉页脚
 * 期望：复杂段落被跳过并如实上报，页眉页脚原样保留，普通段落正常改
 */
import { JSDOM } from 'jsdom';
import fs from 'node:fs';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
import { fileURLToPath as __f } from 'node:url';
process.chdir(__f(new URL('../samples', import.meta.url)));
const dom = new JSDOM('<!doctype html><html><body></body></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');

const core = require('../engines/core.js');
globalThis.MiniDocCore = core;
const { patchDocx } = require('../engines/patch.js');

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const original = new Uint8Array(fs.readFileSync('complex.docx'));

const files = await core.Zip.read(original);
const doc = new DOMParser().parseFromString(
  new TextDecoder().decode(files['word/document.xml']), 'application/xml');
const body = doc.getElementsByTagNameNS(NS_W, 'body')[0];
const bodyP = [...body.getElementsByTagNameNS(NS_W, 'p')].filter((p) => {
  let n = p.parentNode;
  while (n && n !== body) { if (n.localName === 'tbl') return false; n = n.parentNode; }
  return true;
});
const texts = bodyP.map((p) => [...p.getElementsByTagNameNS(NS_W, 't')].map((t) => t.textContent).join(''));
console.log('原段落：'); texts.forEach((t, i) => console.log(`  [${i}] ${t || '(空)'}`));

const edited = [...texts];
// 试图改超链接那一段（应被跳过）
const iHl = texts.findIndex((t) => t.includes('超链接'));
if (iHl >= 0) edited[iHl] = '这段被改动了，但里面有超链接。';
// 改普通段落（应成功）
const iPlain = texts.findIndex((t) => t.includes('可以被安全修改'));
edited[iPlain] = '这段普通文字已经被成功修改。';

const { bytes, report } = await patchDocx(original, {
  body: { dataStream: edited.map((t) => t + '\r').join(''), textRuns: [], paragraphs: [] },
});
fs.writeFileSync('patched_complex.docx', Buffer.from(bytes));
console.log('\n=== report ===');
console.log(JSON.stringify(report, null, 2));