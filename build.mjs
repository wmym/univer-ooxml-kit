/**
 * build.mjs — 把各模块内联成单文件 demo.html
 * 用法: node build.mjs
 */
import fs from 'node:fs';
import path from 'node:path';

const dir = path.dirname(new URL(import.meta.url).pathname);
const read = (f) => fs.readFileSync(path.join(dir, f), 'utf8');

const core = read('engines/core.js');
const patch = read('engines/patch.js');
const xlsx = read('engines/xlsx.js');
const pptx = read('engines/pptx.js');
// 浏览器普通 script 不认 ESM 语法，打包时去壳
const bridge = read('engines/univer-bridge.js')
  .replace(/^export\s+default\s+\{[^}]*\};?/m, 'globalThis.MiniDocBridge = { snapshotToHtml };')
  .replace(/^export\s+(?=(async\s+)?function|const|let|var|class)/gm, '');

const html = `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>OOXML 保真编辑 · docx + xlsx + pptx</title>
<style>
  *{box-sizing:border-box}
  body{margin:0;font:15px/1.7 -apple-system,"PingFang SC","Microsoft YaHei",sans-serif;color:#1a1a1a;background:#f5f5f7}
  header{padding:18px 28px;background:#fff;border-bottom:1px solid #e5e5ea;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
  h1{font-size:17px;margin:0;font-weight:600}
  .tag{font-size:12px;padding:2px 8px;border-radius:10px;background:#eef0ff;color:#4257d6}
  main{display:grid;grid-template-columns:360px 1fr;gap:16px;padding:20px 28px 60px;max-width:1600px;margin:0 auto}
  @media(max-width:980px){main{grid-template-columns:1fr}}
  .card{background:#fff;border:1px solid #e5e5ea;border-radius:10px;padding:18px}
  .card h2{font-size:13px;margin:0 0 12px;font-weight:600;color:#666;letter-spacing:.02em}
  #drop{border:2px dashed #c8c8d0;border-radius:10px;padding:28px 14px;text-align:center;color:#888;cursor:pointer;transition:.15s}
  #drop.over{border-color:#4257d6;background:#f2f4ff;color:#4257d6}
  .btns{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px}
  button{padding:8px 14px;border-radius:7px;border:1px solid #d5d5dd;background:#fff;font-size:13px;cursor:pointer;font-family:inherit}
  button:hover:not(:disabled){border-color:#4257d6;color:#4257d6}
  button.primary{background:#4257d6;color:#fff;border-color:#4257d6}
  button.primary:hover:not(:disabled){background:#3446b8;color:#fff}
  button:disabled{opacity:.42;cursor:not-allowed}
  #log{font:12px/1.6 ui-monospace,Menlo,monospace;background:#1d1f26;color:#b8c2d0;padding:12px;border-radius:8px;
       max-height:300px;overflow:auto;white-space:pre-wrap;margin-top:14px}
  .k{color:#7ee787}.w{color:#ffa657}.e{color:#ff7b72}.m{color:#8b949e}
  .hint{font-size:12.5px;color:#999;margin-top:10px;line-height:1.6}

  #docView{display:none}
  #editor{min-height:440px;max-height:64vh;overflow:auto;border:1px solid #eee;border-radius:8px;padding:24px 32px;
          font-family:"Times New Roman",SimSun,serif;font-size:16px;line-height:1.9;outline:none;background:#fff}
  #editor:focus{border-color:#4257d6;box-shadow:0 0 0 3px rgba(66,87,214,.08)}
  #editor h1{font-size:24px;border-bottom:2px solid #1155cc;padding-bottom:6px}
  #editor h2{font-size:19px;color:#1155cc}
  #editor table{border-collapse:collapse;width:100%}
  #editor td,#editor th{border:1px solid #999;padding:5px 9px}
  #editor img{max-width:100%}

  #sheetView{display:none}
  .tabs{display:flex;gap:4px;margin-bottom:10px;flex-wrap:wrap}
  .tab{padding:5px 14px;border-radius:6px 6px 0 0;border:1px solid #e0e0e6;border-bottom:none;background:#fafafc;
       font-size:13px;cursor:pointer;color:#666}
  .tab.on{background:#fff;color:#4257d6;font-weight:600;border-color:#4257d6}
  #gridWrap{overflow:auto;max-height:62vh;border:1px solid #e0e0e6;border-radius:0 8px 8px 8px;background:#fff}
  table.grid{border-collapse:collapse;font-size:13px;font-family:ui-monospace,Menlo,monospace}
  table.grid th{background:#f4f4f7;color:#888;font-weight:500;padding:3px 8px;border:1px solid #e8e8ee;
                position:sticky;top:0;z-index:2;font-size:11px}
  table.grid th.rowh{position:sticky;left:0;z-index:3;background:#f4f4f7;width:40px;text-align:center}
  table.grid td{border:1px solid #ececf2;padding:0;min-width:88px}
  table.grid td div{padding:4px 8px;outline:none;min-height:26px;white-space:pre}
  table.grid td div:focus{background:#f0f4ff;box-shadow:inset 0 0 0 2px #4257d6}
  table.grid td.num div{text-align:right}
  .empty{color:#ccc;font-style:italic;padding:40px;text-align:center}
  #pptxView{display:none}
  .pptx-toolbar{display:flex;gap:8px;align-items:center;margin-bottom:10px;font-size:12.5px;color:#888;flex-wrap:wrap}
  .pptx-toolbar button,.pptx-toolbar select{padding:5px 9px;border:1px solid #d5d5dd;border-radius:6px;background:#fff;font:inherit;font-size:12px;cursor:pointer;color:#333}
  .sheet-bar{display:flex;gap:8px;margin-bottom:8px;flex-wrap:wrap}
  .pptx-paragraph:focus{box-shadow:0 0 0 2px rgba(66,87,214,.35);border-radius:3px}
</style>
</head>
<body>
<header>
  <h1>OOXML 保真编辑</h1>
  <span class="tag">docx</span>
  <span class="tag">xlsx</span>
  <span class="tag">pptx</span>
  <span class="tag">零依赖 · 纯前端</span>
  <span class="tag">回写保原格式</span>
</header>

<main>
  <div class="card">
    <h2>1 · 选择文件</h2>
    <div id="drop">点击或拖入 .docx / .xlsx / .pptx<Br><span style="font-size:12px">不上传，全部本地处理</span></div>
    <input type="file" id="file" accept=".docx,.xlsx,.pptx" hidden>
    <div class="btns">
      <button id="btnPatch" disabled class="primary">保存到原文件（保真）</button>
      <button id="btnExport" disabled>另存为新文件</button>
    </div>
    <div class="hint" id="hint">改完点「保存到原文件」——页眉页脚、图表、合并单元格、样式索引都不会动。</div>
    <div id="log">等待载入文件…</div>
  </div>

  <div class="card">
    <h2>2 · 编辑区</h2>
    <div id="docView"><div id="editor" contenteditable="true"></div></div>
    <div id="sheetView">
      <div class="sheet-bar">
        <button id="btnAddSheet" type="button">+ 工作表</button>
        <button id="btnRenameSheet" type="button">重命名</button>
        <button id="btnDelSheet" type="button">删除当前表</button>
      </div>
      <div class="tabs" id="tabs"></div>
      <div id="gridWrap"></div>
    </div>
    <div id="pptxView">
      <div class="pptx-toolbar">
        <span>点击幻灯片文字编辑</span>
        <select id="pptxSlideSel"></select>
        <button type="button" data-pptx-action="duplicate-slide">复制页</button>
        <button type="button" data-pptx-action="blank-slide">新增空白页</button>
        <button type="button" data-pptx-action="delete-slide">删除页</button>
        <button type="button" data-pptx-action="move-slide-up">上移</button>
        <button type="button" data-pptx-action="move-slide-down">下移</button>
        <button type="button" data-pptx-action="add-textbox">+ 文本框</button>
        <button type="button" data-pptx-action="table-add-row">表格+行</button>
        <button type="button" data-pptx-action="table-del-row">表格-行</button>
        <button type="button" data-pptx-action="table-add-col">表格+列</button>
        <button type="button" data-pptx-action="table-del-col">表格-列</button>
      </div>
      <div id="pptxSlides"></div>
    </div>
    <div id="placeholder" class="empty">载入文件后这里会出现内容</div>
  </div>
</main>

<script>${core}</script>
<script>${bridge}</script>
<script>${patch}</script>
<script>${xlsx}</script>
<script>${pptx}</script>
<script>
var $ = function (id) { return document.getElementById(id); };
var drop = $('drop'), fileInput = $('file'), editor = $('editor');
var originalBytes = null, currentName = 'document', currentType = null;
var book = null, activeSheet = 0, pptxModel = null;

function log(html, cls) {
  var line = document.createElement('div');
  if (cls) line.className = cls;
  line.innerHTML = html;
  $('log').appendChild(line);
  $('log').scrollTop = $('log').scrollHeight;
}
function resetLog(first) {
  $('log').innerHTML = '';
  if (first) log(first);
}
function show(view) {
  $('docView').style.display = view === 'docx' ? 'block' : 'none';
  $('sheetView').style.display = view === 'xlsx' ? 'block' : 'none';
  $('pptxView').style.display = view === 'pptx' ? 'block' : 'none';
  $('placeholder').style.display = view ? 'none' : 'block';
}

async function loadFile(file) {
  var name = file.name.toLowerCase();
  if (!name.endsWith('.docx') && !name.endsWith('.xlsx') && !name.endsWith('.pptx')) { alert('请选择 .docx、.xlsx 或 .pptx'); return; }
  currentName = file.name.replace(/\\.(docx|xlsx|pptx)$/i, '');
  originalBytes = new Uint8Array(await file.arrayBuffer());
  resetLog('<span class="m">载入 ' + file.name + ' (' + (file.size / 1024).toFixed(1) + ' KB)</span>');

  try {
    if (name.endsWith('.docx')) {
      currentType = 'docx';
      var r = await MiniDocCore.Docx.import(originalBytes);
      editor.innerHTML = r.html || '<p></p>';
      show('docx');
      var s = r.stats || {};
      log('<span class="k">docx 解析成功</span> 段落 ' + (s.paragraphs != null ? s.paragraphs : '?') + ' · 图片 ' + (s.images || 0) + ' · 表格 ' + (s.tables || 0));
      (r.warnings || []).forEach(function (w) { log('<span class="w">⚠ ' + w + '</span>'); });
      $('hint').textContent = '改完点「保存到原文件」——正文段落与表格单元格都可直接编辑，页眉页脚、图片、样式索引都不会动。';
    } else if (name.endsWith('.pptx')) {
      currentType = 'pptx';
      pptxModel = await MiniPptx.readPptx(originalBytes);
      renderPptxDemo();
      show('pptx');
      var ps = pptxModel.stats || {};
      log('<span class="k">pptx 解析成功</span> 幻灯片 ' + ps.slides + ' · 文本框 ' + ps.shapes + ' · 表格 ' + ps.tables + ' · 段落 ' + ps.paragraphs);
      $('hint').textContent = '直接改幻灯片文字或使用上方工具复制/新增/删除/重排页面、增删文本框和表格行列。仅修改过的 slide XML 会被重写，母版/主题/图片/备注等部件原样保留。';
    } else {
      currentType = 'xlsx';
      book = await MiniXlsx.readXlsx(originalBytes);
      activeSheet = 0;
      renderTabs();
      renderGrid();
      show('xlsx');
      log('<span class="k">xlsx 解析成功</span> ' + book.sheets.length + ' 张表 · 共 ' +
          book.sheets.reduce(function (a, x) { return a + x.cells.size; }, 0) + ' 个单元格');
      $('hint').textContent = '直接改格子，支持上方工作表重命名/新增/删除；合并区域的空格子受保护，公式格建议只往空单元格加内容。';
    }
    $('btnPatch').disabled = false;
    $('btnExport').disabled = currentType !== 'docx';
  } catch (e) {
    log('<span class="e">解析失败: ' + e.message + '</span>');
    show(null);
  }
}

function renderTabs() {
  var tabs = $('tabs');
  tabs.innerHTML = '';
  book.sheets.forEach(function (sh, i) {
    if (sh.deleted) return;
    var b = document.createElement('div');
    b.className = 'tab' + (i === activeSheet ? ' on' : '');
    b.textContent = sh.name;
    b.onclick = function () { activeSheet = i; renderTabs(); renderGrid(); };
    tabs.appendChild(b);
  });
}

function renderPptxDemo() {
  var sel = $('pptxSlideSel');
  if (pptxModel && pptxModel.slides) {
    sel.innerHTML = pptxModel.slides.map(function (s, i) {
      var title = '';
      (s.shapes || []).forEach(function (sh) {
        if (!title && sh.paragraphs && sh.paragraphs[0] && sh.paragraphs[0].text) title = sh.paragraphs[0].text;
      });
      return '<option value="' + i + '">' + (i + 1) + '. ' + escapeHtml((title || '幻灯片 ' + (i + 1)).slice(0, 24)) + '</option>';
    }).join('');
  }
  $('pptxSlides').innerHTML = MiniPptx.renderPptxHtml(pptxModel, { editable: true, width: 760 });
}

function pptxActiveIndex() {
  var idx = parseInt($('pptxSlideSel').value, 10);
  if (!isFinite(idx) || idx < 0 || idx >= pptxModel.slides.length) idx = 0;
  return idx;
}

function pptxAction(action) {
  if (!pptxModel) return;
  try {
    MiniPptx.applyDomEdits(pptxModel, $('pptxView'));
    var idx = pptxActiveIndex();
    var slide = pptxModel.slides[idx];
    var tableOf = function (sl) {
      for (var i = 0; i < (sl.shapes || []).length; i++) if (sl.shapes[i].kind === 'table') return sl.shapes[i];
      throw new Error('当前页没有表格');
    };
    var nextSel = null;
    if (action === 'duplicate-slide') { MiniPptx.duplicateModelSlide(pptxModel, idx); nextSel = idx + 1; }
    else if (action === 'blank-slide') {
      pptxModel.slides.push({ newSlide: true, shapes: [], layoutPart: pptxModel.slides[0] && pptxModel.slides[0].layoutPart || null, index: pptxModel.slides.length });
      nextSel = pptxModel.slides.length - 1;
    }
    else if (action === 'delete-slide') { MiniPptx.deleteModelSlide(pptxModel, idx); nextSel = Math.max(0, Math.min(idx, pptxModel.slides.length - 1)); }
    else if (action === 'move-slide-up') { MiniPptx.moveModelSlide(pptxModel, idx, idx - 1); nextSel = Math.max(0, idx - 1); }
    else if (action === 'move-slide-down') { MiniPptx.moveModelSlide(pptxModel, idx, idx + 1); nextSel = Math.min(pptxModel.slides.length - 1, idx + 1); }
    else if (action === 'add-textbox') {
      var text = '新增文本框';
      slide.shapes.push({
        id: 'new-' + Date.now(), name: 'Text Box', kind: 'shape', editable: true,
        x: 914400, y: 3000000, cx: 3500000, cy: 600000,
        paragraphs: [{ text: text, runs: [{ text: text }], align: null, level: 0, bullet: false, complex: false }],
        new: true
      });
    }
    else if (action === 'table-add-row') MiniPptx.addTableRow(tableOf(slide));
    else if (action === 'table-del-row') MiniPptx.deleteTableRow(tableOf(slide));
    else if (action === 'table-add-col') MiniPptx.addTableColumn(tableOf(slide));
    else if (action === 'table-del-col') MiniPptx.deleteTableColumn(tableOf(slide));
    renderPptxDemo();
    if (nextSel != null) $('pptxSlideSel').value = String(nextSel);
    log('<span class="k">幻灯片操作</span> ' + action + ' · 当前 ' + pptxModel.slides.length + ' 页');
  } catch (e) {
    log('<span class="e">操作失败: ' + e.message + '</span>');
  }
}

function cellAt(sh, r, c) {
  var ref = MiniXlsx.rcToRef(r, c);
  return sh.cells.get(ref) || null;
}

function renderGrid() {
  var sh = book.sheets[activeSheet];
  if (!sh || sh.deleted) return;
  var maxR = 0, maxC = 0;
  sh.cells.forEach(function (cell, ref) {
    var rc = MiniXlsx.refToRC(ref);
    if (rc.r > maxR) maxR = rc.r;
    if (rc.c > maxC) maxC = rc.c;
  });
  maxR = Math.min(Math.max(maxR, 12) + 2, 60);
  maxC = Math.min(Math.max(maxC, 6) + 1, 16);

  var html = '<table class="grid"><thead><tr><th class="rowh"></th>';
  for (var c = 1; c <= maxC; c++) html += '<th>' + MiniXlsx.numToCol(c) + '</th>';
  html += '</tr></thead><tbody>';
  for (var r = 1; r <= maxR; r++) {
    html += '<tr><th class="rowh">' + r + '</th>';
    for (var cc = 1; cc <= maxC; cc++) {
      var cell = cellAt(sh, r, cc);
      var v = cell && cell.v != null ? cell.v : '';
      var isNum = typeof v === 'number';
      html += '<td class="' + (isNum ? 'num' : '') + '" data-r="' + r + '" data-c="' + cc + '">' +
              '<div contenteditable="true" spellcheck="false">' + escapeHtml(String(v)) + '</div></td>';
    }
    html += '</tr>';
  }
  html += '</tbody></table>';
  $('gridWrap').innerHTML = html;
}

function escapeHtml(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function buildXlsxSnapshot() {
  var sh = book.sheets[activeSheet];
  var cellData = {};
  var tds = $('gridWrap').querySelectorAll('td[data-r]');
  for (var i = 0; i < tds.length; i++) {
    var td = tds[i];
    var r = parseInt(td.getAttribute('data-r'), 10);
    var c = parseInt(td.getAttribute('data-c'), 10);
    var raw = td.firstChild.textContent;
    var orig = cellAt(sh, r, c);
    var text = raw.replace(/\\u00a0/g, ' ').trim();

    cellData[r] = cellData[r] || {};
    if (text === '') {
      if (orig) cellData[r][c] = null;   // 原本有值、现在清空 → 显式删除
      continue;
    }
    var cell = {};
    if (orig && orig.f) {
      cell.f = orig.f;                    // 公式格保持原公式
      if (text !== String(orig.v)) cell.v = text;
    } else if (/^-?\\d+(\\.\\d+)?$/.test(text)) {
      cell.v = Number(text);
    } else {
      cell.v = text;
    }
    if (orig && orig.s) cell.s = orig.s;
    cellData[r][c] = cell;
  }

  var out = { sheets: {} };
  book.sheets.forEach(function (s, idx) {
    if (s.deleted) { out.sheets[s.sheetId] = { name: s.name, deleted: true }; return; }
    var merges = s.merges && s.merges.length ? { merges: s.merges } : {};
    if (idx === activeSheet) {
      var entry = Object.assign({ name: s.name, cellData: cellData }, merges);
      if (s.isNew) entry.new = true;
      out.sheets[s.sheetId] = entry;
      return;
    }
    var cd = {};
    s.cells.forEach(function (cl, ref) {
      var rc = MiniXlsx.refToRC(ref);
      cd[rc.r] = cd[rc.r] || {};
      cd[rc.r][rc.c] = { v: cl.v };
      if (cl.f) cd[rc.r][rc.c].f = cl.f;
      if (cl.s) cd[rc.r][rc.c].s = cl.s;
    });
    var entry2 = Object.assign({ name: s.name, cellData: cd }, merges);
    if (s.isNew) entry2.new = true;
    out.sheets[s.sheetId] = entry2;
  });
  return out;
}

function buildPptxSnapshot() {
  MiniPptx.applyDomEdits(pptxModel, $('pptxView'));
  return MiniPptx.buildSnapshot(pptxModel);
}

function buildDocSnapshot() {
  var blocks = [];
  var walk = function (el) {
    for (var i = 0; i < el.children.length; i++) {
      var node = el.children[i], tag = node.tagName;
      if (tag === 'TABLE') { blocks.push(''); continue; }
      if (tag === 'IMG' || tag === 'HR' || tag === 'FIGURE') continue;
      if (tag === 'UL' || tag === 'OL') { walk(node); continue; }
      blocks.push((node.innerText || '').replace(/\\u00a0/g, ' '));
    }
  };
  walk(editor);
  var tables = [];
  var tbls = editor.querySelectorAll('table');
  for (var ti = 0; ti < tbls.length; ti++) {
    var rows = [];
    var trs = [];
    for (var tc0 = 0; tc0 < tbls[ti].children.length; tc0++) {
      var tchild = tbls[ti].children[tc0];
      if (tchild.tagName === 'TR') trs.push(tchild);
      else if (tchild.tagName === 'THEAD' || tchild.tagName === 'TBODY' || tchild.tagName === 'TFOOT') {
        for (var tc1 = 0; tc1 < tchild.children.length; tc1++) {
          if (tchild.children[tc1].tagName === 'TR') trs.push(tchild.children[tc1]);
        }
      }
    }
    for (var ri = 0; ri < trs.length; ri++) {
      var cells = [];
      var tcs = trs[ri].children;
      for (var ci = 0; ci < tcs.length; ci++) {
        if (tcs[ci].tagName !== 'TD' && tcs[ci].tagName !== 'TH') continue;
        var paras = [''];
        (function walkCell(n) {
          if (n.nodeType === 3) { paras[paras.length - 1] += (n.nodeValue || '').replace(/\\u00a0/g, ' '); return; }
          if (n.nodeType !== 1) return;
          if (n.tagName === 'BR') { paras.push(''); return; }
          for (var k = 0; k < n.childNodes.length; k++) walkCell(n.childNodes[k]);
        })(tcs[ci]);
        cells.push({ paragraphs: paras });
      }
      rows.push({ cells: cells });
    }
    tables.push({ rows: rows });
  }
  return { body: { dataStream: blocks.map(function (t) { return t + '\\r'; }).join(''), textRuns: [], paragraphs: [] }, tables: tables };
}

function download(bytes, name) {
  var mime = currentType === 'xlsx'
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : (currentType === 'pptx'
      ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  var blob = new Blob([bytes], { type: mime });
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000);
}

$('btnPatch').addEventListener('click', async function () {
  if (!originalBytes) return;
  resetLog('<span class="m">开始回写…</span>');
  try {
    var snapshot = currentType === 'xlsx' ? buildXlsxSnapshot()
      : (currentType === 'pptx' ? buildPptxSnapshot() : buildDocSnapshot());
    var res = currentType === 'xlsx'
      ? await MiniXlsx.patchXlsx(originalBytes, snapshot)
      : (currentType === 'pptx'
        ? await MiniPptx.patchPptx(originalBytes, snapshot)
        : await MiniDocPatch.patchDocx(originalBytes, snapshot));

    if (!res.bytes) { log('<span class="w">没有检测到改动</span>'); return; }
    if (res.report && res.report.ok === false) {
      log('<span class="e">回写中止：' + res.report.message + '</span>');
      return;
    }

    if (currentType === 'pptx') {
      var pr = res.report;
      log('<span class="k">回写完成</span> 改动 ' + pr.slidesTouched + ' 页 · 文本段修改 ' + pr.paragraphsChanged + ' · 新增 ' + pr.paragraphsInserted + ' · 删除 ' + pr.paragraphsDeleted);
      log('<span class="m">重写部件: ' + (pr.changedParts.join(', ') || '无') + '</span>');
      (pr.skipped || []).forEach(function (s) { log('<span class="w">⚠ 跳过 ' + (s.shapeId || '') + '：' + (s.reason || '') + '</span>'); });
    } else if (currentType === 'xlsx') {
      res.report.sheets.forEach(function (s) {
        if (s.modified || s.added || s.deleted)
          log('<span class="k">' + s.name + '</span> 改 ' + s.modified + ' 增 ' + s.added + ' 删 ' + s.deleted);
      });
      if (res.report.stylesAdded) log('<span class="m">新增样式 ' + res.report.stylesAdded + ' 条</span>');
      if (res.report.formulasTouched) log('<span class="m">' + res.report.formulasTouched + ' 处公式已置重算标记</span>');
    } else {
      var r = res.report;
      log('<span class="k">回写完成</span> 改动 ' + r.changed + ' 段 · 新增 ' + r.inserted + ' · 删除 ' + r.deleted);
      log('<span class="m">段落对齐率 ' + (r.matchRate * 100).toFixed(0) + '%</span>');
      (r.skipped || []).forEach(function (s) { log('<span class="w">⚠ 第 ' + s.index + ' 段跳过：' + (s.reason || '') + '</span>'); });
    }
    download(res.bytes, currentName + '_patched.' + currentType);
    log('<span class="k">已下载 ' + currentName + '_patched.' + currentType + '</span>');
  } catch (e) {
    log('<span class="e">回写失败: ' + e.message + '</span>');
  }
});

$('btnExport').addEventListener('click', async function () {
  resetLog('<span class="m">开始生成…</span>');
  try {
    if (currentType === 'docx') {
      var r = await MiniDocCore.Docx.export(editor);
      (r.warnings || []).forEach(function (w) { log('<span class="w">⚠ ' + w + '</span>'); });
      download(r.bytes, currentName + '_new.docx');
    } else {
      var bytes = await MiniXlsx.buildXlsx(buildXlsxSnapshot());
      download(bytes, currentName + '_new.xlsx');
    }
    log('<span class="k">生成完成</span>');
  } catch (e) {
    log('<span class="e">生成失败: ' + e.message + '</span>');
  }
});

drop.addEventListener('click', function () { fileInput.click(); });
fileInput.addEventListener('change', function (e) { if (e.target.files[0]) loadFile(e.target.files[0]); });
['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
drop.addEventListener('drop', function (e) { if (e.dataTransfer.files[0]) loadFile(e.dataTransfer.files[0]); });

$('pptxView').querySelectorAll('[data-pptx-action]').forEach(function (btn) {
  btn.addEventListener('click', function () { pptxAction(btn.getAttribute('data-pptx-action')); });
});

$('btnAddSheet').addEventListener('click', function () {
  if (!book) return;
  var names = {};
  book.sheets.forEach(function (s) { names[s.name] = true; });
  var n = book.sheets.length + 1;
  var name = 'Sheet' + n;
  while (names[name]) name = 'Sheet' + (++n);
  var id = 'new_' + Date.now() + '_' + n;
  book.sheets.push({ sheetId: id, name: name, cells: new Map(), merges: [], isNew: true });
  activeSheet = book.sheets.length - 1;
  renderTabs(); renderGrid();
  log('<span class="k">新增工作表</span> ' + name);
});

$('btnRenameSheet').addEventListener('click', function () {
  if (!book) return;
  var sh = book.sheets[activeSheet];
  if (!sh) return;
  var next = typeof prompt === 'function' ? prompt('工作表名称', sh.name) : null;
  if (!next || !next.trim() || next.trim() === sh.name) return;
  sh.name = next.trim();
  renderTabs(); renderGrid();
  log('<span class="k">重命名工作表</span> ' + sh.name);
});

$('btnDelSheet').addEventListener('click', function () {
  if (!book) return;
  var alive = book.sheets.filter(function (s) { return !s.deleted; }).length;
  if (alive <= 1) { log('<span class="w">至少保留一张工作表</span>'); return; }
  var sh = book.sheets[activeSheet];
  if (!sh) return;
  sh.deleted = true;
  var nextIdx = book.sheets.findIndex(function (s) { return !s.deleted; });
  activeSheet = nextIdx < 0 ? 0 : nextIdx;
  renderTabs(); renderGrid();
  log('<span class="k">删除工作表</span> ' + sh.name);
});
</script>
</body>
</html>
`;

fs.writeFileSync(path.join(dir, 'demo.html'), html);
console.log('demo.html 已生成，大小', (html.length / 1024).toFixed(1), 'KB');