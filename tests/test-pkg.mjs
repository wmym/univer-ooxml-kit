/**
 * 验证封装的对外形态：一个 service 同时管 docx / xlsx
 */
import { JSDOM } from 'jsdom';
import fs from 'node:fs';
import { fileURLToPath as __f } from 'node:url';
process.chdir(__f(new URL('../samples', import.meta.url)));
const dom = new JSDOM('<!doctype html><html></html>', { url: 'http://localhost/' });
globalThis.DOMParser = dom.window.DOMParser;
globalThis.XMLSerializer = dom.window.XMLSerializer;

const { createOoxmlExchange, installOoxml, UniverOoxmlPreset, detectFormat, VERSION, mountOoxmlEmbed } = await import('../ooxml-pro/src/index.js');

console.log('版本:', VERSION);
console.log('预设插件:', UniverOoxmlPreset.plugins.map(p => p.pluginName));
if (typeof mountOoxmlEmbed !== 'function') throw new Error('mountOoxmlEmbed export missing');

const ex = createOoxmlExchange();

/* ---------- 1. 格式嗅探 ---------- */
for (const f of ['word_real.docx', 'book_real.xlsx', 'pptx_real.pptx']) {
  const b = new Uint8Array(fs.readFileSync(f));
  console.log(`嗅探 ${f} →`, detectFormat(b));
}

/* ---------- 2. docx 走 service ---------- */
{
  const bytes = new Uint8Array(fs.readFileSync('word_real.docx'));
  const imp = await ex.importFile(bytes);
  console.log('\n[docx] 导入:', imp.type, '| HTML', imp.data.html.length, '字符 | 警告', imp.warnings.length);

  const snapshot = { body: { dataStream: '真实 Word 文档测试\r通过 service 改的正文。\r二级标题\r居中对齐的段落\r项目符号一\r项目符号二\r编号一\r编号二\r\r\r分页之后的内容。\r' } };
  const out = await ex.patchFile(bytes, snapshot);
  console.log('[docx] 回写:', out.report.message, '| ok=', out.report.ok, '|', out.bytes.length, 'bytes');
  fs.writeFileSync('pkg_docx.docx', Buffer.from(out.bytes));
}

/* ---------- 3. xlsx 走 service ---------- */
{
  const bytes = new Uint8Array(fs.readFileSync('book_real.xlsx'));
  const imp = await ex.importFile(bytes);
  console.log('\n[xlsx] 导入:', imp.type, '| 表数', imp.data.sheets.length, '| 单元格', imp.data.sheets.map(s => s.cells.length).join('/'));

  const snapshot = { sheets: {} };
  for (const sh of imp.data.sheets) {
    const cellData = {};
    for (const c of sh.cells) {
      const rc = globalThis.MiniXlsx.refToRC(c.ref);
      cellData[rc.r] = cellData[rc.r] || {};
      cellData[rc.r][rc.c] = { v: c.v, ...(c.f ? { f: c.f } : {}), ...(c.s ? { s: c.s } : {}) };
    }
    snapshot.sheets[sh.sheetId] = { name: sh.name, cellData };
  }
  snapshot.sheets['1'].cellData[2][6].v = '通过 service 改的';
  const out = await ex.patchFile(bytes, snapshot);
  console.log('[xlsx] 回写:', out.report.message, '| stylesAdded=', out.report.stylesAdded);
  fs.writeFileSync('pkg_xlsx.xlsx', Buffer.from(out.bytes));
}

/* ---------- 4. 从零新建 xlsx ---------- */
{
  const out = await ex.exportFile({
    sheets: {
      s1: { name: '新建表', cellData: { 1: { 1: { v: '姓名' }, 2: { v: '工号' } }, 2: { 1: { v: '张三' }, 2: { v: 1001 } } } },
    },
  }, 'xlsx');
  fs.writeFileSync('pkg_new.xlsx', Buffer.from(out.bytes));
  console.log('\n[新建 xlsx]', out.bytes.length, 'bytes');
}

/* ---------- 4.5 pptx 走 service ---------- */
{
  const bytes = new Uint8Array(fs.readFileSync('pptx_real.pptx'));
  const imp = await ex.importFile(bytes);
  console.log('\n[pptx] 导入:', imp.type, '| HTML', imp.data.html.length, '字符 | 页数', imp.data.stats.slides, '| 表格', imp.data.stats.tables);

  const snapshot = globalThis.MiniPptx.buildSnapshot(imp.data.model);
  snapshot.slides[0].shapes[0].paragraphs[0] = 'Service Edited Title';
  const out = await ex.patchFile(bytes, snapshot);
  console.log('[pptx] 回写:', out.report.message, '| ok=', out.report.ok, '|', out.bytes.length, 'bytes');
  fs.writeFileSync('pkg_pptx.pptx', Buffer.from(out.bytes));

  const reread = await ex.importPptx(out.bytes);
  console.log('[pptx] 重读标题:', reread.data.model.slides[0].shapes[0].paragraphs[0].text);
  let exportErr = '';
  try { await ex.exportFile({}, 'pptx'); } catch (e) { exportErr = e.message; }
  console.log('[pptx] exportFile 预期报错:', exportErr);
}

/* ---------- 5. 没有 Univer 时的降级 ---------- */
const ex2 = installOoxml(null, {});
console.log('installOoxml(null) 降级为独立实例:', ex2.constructor.name);
