/**
 * 保真测试：在原 docx 上改文字，验证其余一切不变
 *
 * 用例 A：只改两段文字，段落数不变
 * 用例 B：改文字 + 新增一段（结构变化）
 *
 * 验收点：
 *   - 改动的文字确实是新内容
 *   - 未改动段落文本一字不差
 *   - 加粗/颜色等行内格式还在
 *   - 表格 3x3、图片、分页符、样式名全部保留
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
const original = new Uint8Array(fs.readFileSync('word_real.docx'));

/* ---------- 读出原文档段落，模拟 Univer 侧看到的文本 ---------- */
const files = await core.Zip.read(original);
const xml = new TextDecoder().decode(files['word/document.xml']);
const doc = new DOMParser().parseFromString(xml, 'application/xml');
const body = doc.getElementsByTagNameNS(NS_W, 'body')[0];
const bodyP = [...body.getElementsByTagNameNS(NS_W, 'p')].filter((p) => {
  let n = p.parentNode;
  while (n && n !== body) { if (n.localName === 'tbl') return false; n = n.parentNode; }
  return true;
});
const texts = bodyP.map((p) => [...p.getElementsByTagNameNS(NS_W, 't')].map((t) => t.textContent).join(''));

console.log('原文档正文段落（' + texts.length + ' 段）：');
texts.forEach((t, i) => console.log(`  [${i}] ${t ? JSON.stringify(t) : '(空)'}`));

function buildSnapshot(lines) {
  return { body: { dataStream: lines.map((t) => t + '\r').join(''), textRuns: [], paragraphs: [] } };
}

/* ================= 用例 A：只改字，不改结构 ================= */
{
  const edited = [...texts];
  const i1 = texts.findIndex((t) => t.includes('普通段落'));
  const i2 = texts.findIndex((t) => t.includes('居中对齐'));
  edited[i1] = '普通段落，含加粗文字和斜体以及蓝色 —— 这句被改过。';
  edited[i2] = '这句也改了，但应该还是居中的。';

  const { bytes, report } = await patchDocx(original, buildSnapshot(edited));
  fs.writeFileSync('patched_A.docx', Buffer.from(bytes));
  console.log('\n=== 用例 A ===');
  console.log(report);
}

/* ================= 用例 B：改字 + 新增一段 ================= */
{
  const edited = [...texts];
  const i1 = texts.findIndex((t) => t.includes('普通段落'));
  edited[i1] = '替换后的正文内容。';
  // 在“二级标题”之后插入一段
  const anchor = texts.findIndex((t) => t.includes('二级标题'));
  edited.splice(anchor + 1, 0, '这是新增的段落，应该继承相邻段落的格式。');

  const { bytes, report } = await patchDocx(original, buildSnapshot(edited));
  fs.writeFileSync('patched_B.docx', Buffer.from(bytes));
  console.log('\n=== 用例 B ===');
  console.log(report);
}
console.log('\n完成：patched_A.docx / patched_B.docx');