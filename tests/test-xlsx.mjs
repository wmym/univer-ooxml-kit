/**
 * xlsx 回写验收：
 *   读取 → 改值 / 加值 / 加公式 / 加样式 → 回写 → 校验
 * 重点看：共享字符串没被碰、合并单元格/条件格式/数据验证/图表/冻结窗格全部原样
 */
import { JSDOM } from 'jsdom';
import fs from 'node:fs';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
import { fileURLToPath as __f } from 'node:url';
process.chdir(__f(new URL('../samples', import.meta.url)));
const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;
globalThis.atob = (b) => Buffer.from(b, 'base64').toString('binary');
globalThis.btoa = (b) => Buffer.from(b, 'binary').toString('base64');

const core = require('../engines/core.js');
globalThis.MiniDocCore = core;
const X = require('../engines/xlsx.js');

const original = new Uint8Array(fs.readFileSync('book_real.xlsx'));
const book = await X.readXlsx(original);

console.log('=== 读取结果 ===');
for (const sh of book.sheets) {
  console.log(`[${sh.name}] ${sh.cells.size} 个单元格, dimension=${sh.dimension}`);
  const refs = [...sh.cells.keys()].sort((a, b) => {
    const A = X.refToRC(a), B = X.refToRC(b);
    return A.r - B.r || A.c - B.c;
  });
  for (const r of refs) {
    const c = sh.cells.get(r);
    console.log(`   ${r.padEnd(4)} v=${JSON.stringify(c.v)} t=${c.t} s=${c.s}${c.f ? ' f=' + c.f : ''}`);
  }
}
console.log('共享字符串:', book.sharedStrings.length, '条 |', '样式表:', JSON.stringify(book.styles));

/* ================= 构造修改后的快照 ================= */
const snapshot = { sheets: {} };
for (const sh of book.sheets) {
  const cellData = {};
  for (const [ref, cell] of sh.cells) {
    const rc = X.refToRC(ref);
    cellData[rc.r] = cellData[rc.r] || {};
    cellData[rc.r][rc.c] = {
      v: cell.v,
      ...(cell.f ? { f: cell.f } : {}),
      ...(cell.s ? { s: cell.s } : {}),
    };
  }
  snapshot.sheets[sh.sheetId] = { name: sh.name, cellData };
}

const s1 = snapshot.sheets['1'];
// 1) 改一个文本单元格（原本是共享字符串）
s1.cellData[2][6].v = '旗舰款（已改）';
// 2) 改一个数字
s1.cellData[3][4].v = 35;
// 3) 新增一个单元格（原文件没有 G 列内容）
s1.cellData[2][7] = { v: '新增列' };
// 4) 新增一行带公式
s1.cellData[8] = { 1: { v: '税后金额' }, 5: { f: 'E7*1.13' } };
// 5) 给一个已有单元格加样式（加粗 + 红字 + 黄底）
s1.cellData[4][1].s = { bl: 1, cl: { rgb: '#ff0000' }, bg: { rgb: '#ffff00' } };

const { bytes, report } = await X.patchXlsx(original, snapshot);
fs.writeFileSync('book_patched.xlsx', Buffer.from(bytes));
console.log('\n=== report ===');
console.log(JSON.stringify(report, null, 2));