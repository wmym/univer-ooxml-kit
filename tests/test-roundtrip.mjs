/**
 * 往返测试：HTML -> docx -> HTML
 * 1) 用核心导出 docx
 * 2) 交给 python-docx 验结构
 * 3) 再导回来，比对文本
 */
import { JSDOM } from 'jsdom';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
import { fileURLToPath as __f } from 'node:url';
process.chdir(__f(new URL('../samples', import.meta.url)));
const dom = new JSDOM('<!doctype html><html><body></body></html>', {
  url: 'http://localhost/',
  pretendToBeVisual: true,
});

globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.Node = dom.window.Node;
globalThis.Image = dom.window.Image;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');
globalThis.document = dom.window.document;

const { Docx } = require('../engines/core.js');

/* ---------- 构造测试文档 ---------- */
const sample = `
<h1>季度技术方案评审</h1>
<p>这是一段<strong>加粗</strong>、<em>斜体</em>、<u>下划线</u>和<span style="color:#C62828">红色文字</span>混排的正文，用来验证行内格式能否完整往返。</p>
<h2>一、背景</h2>
<p style="text-align:center">这行是居中的。</p>
<p style="text-align:right">这行靠右。</p>
<p style="margin-left:40px">这行有左缩进。</p>
<h3>二、要点</h3>
<ul>
  <li>无序列表第一项</li>
  <li>无序列表第二项</li>
  <li>第三项<ul><li>嵌套子项 A</li><li>嵌套子项 B</li></ul></li>
</ul>
<ol>
  <li>有序列表第一步</li>
  <li>有序列表第二步</li>
</ol>
<table>
  <tr><th>指标</th><th>数值</th><th>备注</th></tr>
  <tr><td>吞吐</td><td>60 Gbps</td><td>六口 10G 旁路</td></tr>
  <tr><td>延迟</td><td>P999 &lt; 1ms</td><td>长稳压测</td></tr>
</table>
<blockquote>这是引用段落，用来测试缩进样式。</blockquote>
<p>访问 <a href="https://example.com/doc">这份文档</a> 获取更多信息。</p>
<hr>
<p>分隔线之后的一句普通文本，包含特殊字符 &amp; &lt; &gt; 与中文标点。</p>
`;

const root = dom.window.document.createElement('div');
root.innerHTML = sample;

/* ---------- 导出 ---------- */
const { bytes, warnings } = await Docx.export(root, { title: '测试文档', author: 'mini-doc' });
fs.writeFileSync(path.join(process.cwd(), 'out.docx'), Buffer.from(bytes));
console.log('导出完成：out.docx', bytes.length, 'bytes');
if (warnings.length) console.log('warnings:', warnings);

/* ---------- 导回 ---------- */
const back = await Docx.import(bytes);
fs.writeFileSync(path.join(process.cwd(), 'back.html'), back.html, 'utf-8');
console.log('导入完成：back.html', back.html.length, 'chars');

/* ---------- 文本一致性检查 ---------- */
const norm = (s) =>
  s
    .replace(/<[^>]+>/g, '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&emsp;/g, '')
    .replace(/\s+/g, '')
    .trim();

const before = norm(sample);
const after = norm(back.html);
console.log('\n--- 文本比对 ---');
console.log('原文长度:', before.length, ' 回读长度:', after.length);
console.log('完全一致:', before === after);
if (before !== after) {
  // 找第一个差异位置
  let i = 0;
  while (i < Math.min(before.length, after.length) && before[i] === after[i]) i++;
  console.log('首个差异 @', i);
  console.log('原文:', before.slice(Math.max(0, i - 30), i + 40));
  console.log('回读:', after.slice(Math.max(0, i - 30), i + 40));
}

/* ---------- 结构抽查 ---------- */
const checks = [
  ['标题 h1', /<h1[^>]*>季度技术方案评审<\/h1>/.test(back.html)],
  ['标题 h2', /<h2[^>]*>一、背景<\/h2>/.test(back.html)],
  ['加粗', /<strong>加粗<\/strong>/.test(back.html)],
  ['斜体', /<em>斜体<\/em>/.test(back.html)],
  ['下划线', /<u>下划线<\/u>/.test(back.html)],
  ['颜色', /color:#C62828/i.test(back.html)],
  ['居中', /text-align:center/.test(back.html)],
  ['右对齐', /text-align:right/.test(back.html)],
  ['无序列表', /<ul>/.test(back.html)],
  ['有序列表', /<ol>/.test(back.html)],
  ['嵌套列表', (back.html.match(/<ul>/g) || []).length >= 2],
  ['表格', /<table>/.test(back.html)],
  ['表头 th', /<th>指标<\/th>/.test(back.html)],
  ['超链接', /href="https:\/\/example\.com\/doc"/.test(back.html)],
];
console.log('\n--- 结构抽查 ---');
let pass = 0;
for (const [name, ok] of checks) {
  console.log(`${ok ? '✓' : '✗'} ${name}`);
  if (ok) pass++;
}
console.log(`\n通过 ${pass}/${checks.length}`);