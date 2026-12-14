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
const { Docx } = require('../engines/core.js');

const u8 = new Uint8Array(fs.readFileSync('word_real.docx'));
const r = await Docx.import(u8);
console.log('=== 导入 Word 生成的文件 ===');
console.log(r.html.replace(/></g, '>\n<'));
console.log('\nwarnings:', r.warnings);
fs.writeFileSync('real-back.html', r.html, 'utf-8');
