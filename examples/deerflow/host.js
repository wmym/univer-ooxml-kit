import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverDocsCorePreset, convertClipboardHtmlToDocumentData } from '@univerjs/preset-docs-core';
import enUS from '@univerjs/preset-docs-core/locales/en-US';
import '@univerjs/preset-docs-core/lib/index.css';
import { mountOoxmlEmbed } from '../../ooxml-pro/src/index.js';

const P = globalThis.MiniPptx;
const Core = globalThis.MiniDocCore;
const Patch = globalThis.MiniDocPatch;
const $ = (sel, root = document) => root.querySelector(sel);

const state = {
  docx: null,
  univer: null,
  univerAPI: null,
  fDocument: null,
  preview: null,
  previewAbort: null,
  pptx: null,
  xlsx: null,
  currentFormat: null,
};

function b64ToBytes(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
function bytesToB64(bytes) {
  let s = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    s += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(s);
}

async function loadBytes(url) {
  const res = await fetch(url);
  if (!res.ok) throw new Error('fetch failed: ' + url + ' ' + res.status);
  return new Uint8Array(await res.arrayBuffer());
}

function disposePreview() {
  if (state.previewAbort) state.previewAbort.abort();
  if (state.preview) { try { state.preview.dispose(); } catch (e) {} }
  state.preview = null;
  state.previewAbort = null;
}

function disposeUniver() {
  if (state.univer) { try { state.univer.dispose(); } catch (e) {} }
  state.univer = null;
  state.univerAPI = null;
  state.fDocument = null;
}

function disposeXlsxViewer() {
  if (state.xlsx?.viewer) { try { state.xlsx.viewer.destroy(); } catch (e) {} }
  state.xlsx = null;
}

/** Mount DeerFlow's official office-preview extension via its artifactPreviews contract. */
async function mountDeerflowPreview(bytes, filename, container) {
  disposePreview();
  const previewBase = '/deerflow/static/dist/';
  const mod = await import(previewBase + 'index.mjs');
  const ext = (mod.default?.artifactPreviews || []).find((p) => p.id === 'office');
  if (!ext) throw new Error('DeerFlow office-preview artifactPreviews contract not found');
  const controller = new AbortController();
  state.previewAbort = controller;
  const errors = [];
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  const context = {
    filename,
    locale: 'en-US',
    signal: controller.signal,
    readFile: async () => buffer.slice(0),
    onError: (e) => errors.push(String(e || 'preview error')),
    getReadingState: () => undefined,
    saveReadingState: () => {},
  };
  state.preview = ext.mount(container, context);
  return { contract: { id: ext.id, extensions: ext.extensions }, errors };
}

async function previewText(container) {
  await new Promise((r) => setTimeout(r, 200));
  const iframes = [...container.querySelectorAll('iframe')];
  if (iframes.length) {
    const texts = [];
    for (const f of iframes) {
      try { texts.push(f.contentDocument?.body?.innerText || ''); } catch (e) {}
    }
    if (texts.some((t) => t.trim())) return texts.join('\n');
  }
  return container.innerText || '';
}

async function openDocxInUniver(bytes, container) {
  const imported = await Core.Docx.import(bytes);
  disposeXlsxViewer();
  disposeUniver();
  container.innerHTML = '';
  const host = document.createElement('div');
  host.style.cssText = 'width:100%;height:520px;';
  container.appendChild(host);
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(enUS) },
    presets: [UniverDocsCorePreset({ container: host, header: false, footer: false, toolbar: false })],
  });
  state.univer = univer;
  state.univerAPI = univerAPI;
  const converted = convertHtml(imported.html);
  const data = { id: 'doc-1', title: 'doc-1', ...converted };
  const fDocument = univerAPI.createDocument(data);
  state.fDocument = fDocument;
  state.docx = { original: bytes, html: imported.html, imported };
  await new Promise((r) => setTimeout(r, 150));
  return {
    htmlLength: imported.html.length,
    stats: imported.stats,
    stream: fDocument.getBody().dataStream,
    paragraphs: fDocument.getParagraphs().map((p) => p.getText()),
  };
}

function convertHtml(html) {
  return convertClipboardHtmlToDocumentData(html, 'doc-1');
}

function replaceDocxText(search, replacement) {
  const fDocument = state.fDocument;
  if (!fDocument) throw new Error('Univer document not open');
  const stream = fDocument.getBody().dataStream;
  const offset = stream.indexOf(search);
  if (offset < 0) throw new Error('text not found: ' + search);
  const ok = fDocument.getTextRange(offset, offset + search.length).setText(replacement);
  if (!ok) throw new Error('Univer setText failed');
  return { offset, ok, stream: fDocument.getBody().dataStream };
}

function saveDocxPatch() {
  if (!state.docx || !state.fDocument) throw new Error('DOCX not open in Univer');
  const saved = state.fDocument.save();
  return { saved, original: state.docx.original };
}

/** Map Univer's IDocumentData stream to the body paragraphs patchDocx expects. */
function univerDocxSnapshot(saved) {
  let stream = saved?.body?.dataStream ?? '';
  // Univer stores table cells inline in dataStream; patchDocx only aligns body
  // paragraphs (table XML is preserved untouched), so drop the table block.
  stream = stream.replace(/\u001a[\s\S]*?\u000f/g, '');
  // Univer terminates the final paragraph with an extra sentinel LF.
  if (stream.endsWith('\r\n')) stream = stream.slice(0, -1);
  return { ...saved, body: { ...(saved?.body || {}), dataStream: stream } };
}

async function patchDocxFromSaved() {
  const { saved, original } = saveDocxPatch();
  const snapshot = univerDocxSnapshot(saved);
  const { bytes, report } = await Patch.patchDocx(original, snapshot);
  state.docx.lastPatched = bytes;
  return {
    bytes: bytes ? bytesToB64(bytes) : null,
    size: bytes ? bytes.length : 0,
    report,
    stream: snapshot.body.dataStream,
  };
}

async function openPptxEditable(bytes, container) {
  disposeXlsxViewer();
  disposeUniver();
  const model = await P.readPptx(bytes);
  container.innerHTML = P.renderPptxHtml(model, { editable: true, width: 760 });
  state.pptx = { original: bytes, model, container };
  return { stats: model.stats, slides: model.slides.map((s) => ({ index: s.index, parts: s.part, shapes: s.shapes.length })) };
}

async function openXlsxEditable(bytes, container, filename = 'book_real.xlsx') {
  disposeUniver();
  disposeXlsxViewer();
  container.innerHTML = '';
  const viewer = await mountOoxmlEmbed(container, { filename, bytes, editable: true });
  state.xlsx = { original: bytes, viewer, container, filename };
  const snap = viewer.getSnapshot();
  return {
    format: viewer.format,
    filename: viewer.filename,
    sheets: Object.keys(snap.sheets || {}).length,
  };
}

function editXlsxCell(r, c, text) {
  if (!state.xlsx) throw new Error('XLSX not open');
  const node = document.querySelector(`.ooxml-embed [data-xlsx-r="${r}"][data-xlsx-c="${c}"]`);
  if (!node) throw new Error('editable XLSX cell not found');
  node.textContent = text;
  node.dispatchEvent(new Event('input', { bubbles: true }));
  return { r, c, text: node.textContent };
}

async function patchXlsxFromEmbed() {
  if (!state.xlsx) throw new Error('XLSX not open');
  const res = await state.xlsx.viewer.save();
  state.xlsx.lastPatched = res.bytes || null;
  return {
    bytes: res.bytes ? bytesToB64(res.bytes) : null,
    size: res.bytes ? res.bytes.length : 0,
    report: res.report,
    changed: res.changed,
  };
}

async function rereadXlsx(b64, ref) {
  const bytes = b64 ? b64ToBytes(b64) : state.xlsx?.lastPatched;
  if (!bytes) throw new Error('no patched XLSX bytes');
  const wb = await globalThis.MiniXlsx.readXlsx(bytes);
  let value = null;
  if (ref) {
    for (const sh of wb.sheets) {
      const cell = sh.cells.get(ref);
      if (cell) { value = cell.v; break; }
    }
  }
  return {
    sheets: wb.sheets.map((s) => ({ name: s.name, cells: s.cells.size })),
    value,
  };
}

async function editPptxDom(editFn) {
  if (!state.pptx) throw new Error('PPTX not open');
  const { model, container } = state.pptx;
  const node = container.querySelector('[data-pptx-slide="0"] [data-pptx-edit="1"]');
  if (!node) throw new Error('editable PPTX node not found');
  // simulate real contenteditable editing
  node.focus();
  node.textContent = editFn || 'Quarterly Review 2026';
  node.dispatchEvent(new Event('input', { bubbles: true }));
  P.applyDomEdits(model, container);
  return { text: node.textContent };
}

async function editPptxTableCell(newText) {
  if (!state.pptx) throw new Error('PPTX not open');
  const { model, container } = state.pptx;
  const node = container.querySelector('[data-pptx-slide="2"] [data-pptx-edit="1"][data-cell-r="1"][data-cell-c="1"]');
  if (!node) throw new Error('editable PPTX table cell not found');
  node.focus();
  node.textContent = newText;
  node.dispatchEvent(new Event('input', { bubbles: true }));
  P.applyDomEdits(model, container);
  return { text: node.textContent };
}

async function patchPptxFromDom() {
  if (!state.pptx) throw new Error('PPTX not open');
  const { original, model, container } = state.pptx;
  P.applyDomEdits(model, container);
  const snapshot = P.buildSnapshot(model);
  const { bytes, report } = await P.patchPptx(original, snapshot);
  state.pptx.lastPatched = bytes;
  return {
    bytes: bytes ? bytesToB64(bytes) : null,
    size: bytes ? bytes.length : 0,
    report,
  };
}

async function rereadPptx(b64) {
  const bytes = b64 ? b64ToBytes(b64) : state.pptx?.lastPatched;
  if (!bytes) throw new Error('no patched PPTX bytes');
  const model = await P.readPptx(bytes);
  const table = model.slides[2]?.shapes?.find((s) => s.kind === 'table');
  return {
    title: model.slides[0]?.shapes?.[0]?.paragraphs?.[0]?.text,
    tableCell: table?.rows?.[1]?.[1]?.paragraphs?.[0]?.text,
    stats: model.stats,
    runs: model.slides[0]?.shapes?.[0]?.paragraphs?.[0]?.runs?.map((r) => ({ text: r.text, style: r.style })),
  };
}

async function rereadDocx(b64) {
  const bytes = b64 ? b64ToBytes(b64) : state.docx?.lastPatched;
  if (!bytes) throw new Error('no patched DOCX bytes');
  const imported = await Core.Docx.import(bytes);
  const div = document.createElement('div');
  div.innerHTML = imported.html;
  return { html: imported.html, text: div.textContent, stats: imported.stats };
}

async function syncDocxPatched() {
  if (!state.docx?.lastPatched) throw new Error('no patched DOCX bytes');
  state.docx.original = state.docx.lastPatched;
  return state.docx.original.length;
}

async function runUniverFromHtml(html) {
  if (!state.univer) {
    const host = document.createElement('div');
    host.style.cssText = 'width:100%;height:520px;';
    document.body.appendChild(host);
    const { univer, univerAPI } = createUniver({
      locale: LocaleType.EN_US,
      locales: { [LocaleType.EN_US]: mergeLocales(enUS) },
      presets: [UniverDocsCorePreset({ container: host, header: false, footer: false, toolbar: false })],
    });
    state.univer = univer;
    state.univerAPI = univerAPI;
  }
  if (state.univerAPI.getActiveDocument()) {
    try { state.univerAPI.disposeUnit(state.fDocument.id); } catch (e) {}
  }
  const converted = convertHtml(html);
  const fDocument = state.univerAPI.createDocument({ id: 'doc-reopen', title: 'doc-reopen', ...converted });
  state.fDocument = fDocument;
  await new Promise((r) => setTimeout(r, 100));
  return { stream: fDocument.getBody().dataStream, paragraphs: fDocument.getParagraphs().map((p) => p.getText()) };
}

function downloadBytes(bytes, filename) {
  const mime = filename.endsWith('.xlsx')
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : filename.endsWith('.pptx')
      ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

function setStatus(message) {
  const status = $('#status');
  if (status) status.textContent = message;
  const uiStatus = $('#uiStatus');
  if (uiStatus) uiStatus.textContent = message;
}

const sampleFiles = {
  docx: 'word_real.docx',
  xlsx: 'book_real.xlsx',
  pptx: 'pptx_real.pptx',
};

async function uiOpenSample(format) {
  const filename = sampleFiles[format];
  if (!filename) throw new Error('未知示例格式: ' + format);
  const bytes = await loadBytes('/fixtures/' + filename);
  const previewEl = $('#preview');
  const editorEl = $('#editor');
  const mount = await mountDeerflowPreview(bytes, filename, previewEl);
  if (format === 'docx') await openDocxInUniver(bytes, editorEl);
  else if (format === 'xlsx') await openXlsxEditable(bytes, editorEl, filename);
  else await openPptxEditable(bytes, editorEl);
  state.currentFormat = format;
  setStatus(`已加载 ${filename} · DeerFlow office-preview[${mount.contract.extensions.join('/')}] + OOXML Fidelity Kit editor`);
  return mount;
}

async function uiEditDocxDemo() {
  if (state.currentFormat !== 'docx' || !state.fDocument) throw new Error('请先打开 DOCX 示例');
  replaceDocxText('二级标题', '二级标题（Univer 编辑）');
  replaceDocxText('以及蓝色', '以及Univer编辑的蓝色');
  setStatus('Univer Docs 已编辑 2 段：二级标题 / 蓝色文字');
  return { stream: state.fDocument.getBody().dataStream };
}

async function uiEditXlsxDemo() {
  if (state.currentFormat !== 'xlsx' || !state.xlsx) throw new Error('请先打开 XLSX 示例');
  editXlsxCell(2, 6, 'DeerFlow 编辑款');
  setStatus('XLSX 已编辑单元格 F2（销售明细）');
  return { cell: 'F2', value: 'DeerFlow 编辑款' };
}

async function uiEditPptxDemo() {
  if (state.currentFormat !== 'pptx' || !state.pptx) throw new Error('请先打开 PPTX 示例');
  await editPptxDom('Quarterly Review 2026');
  await editPptxTableCell('Very High');
  setStatus('PPTX 已编辑标题与表格单元格（第 1 / 3 页）');
  return { title: 'Quarterly Review 2026', cell: 'Very High' };
}

async function uiSaveCurrent() {
  const fmt = state.currentFormat;
  if (!fmt || !state[fmt]) throw new Error('请先打开示例文件');
  let res;
  if (fmt === 'docx') {
    res = await patchDocxFromSaved();
    if (res.bytes) downloadBytes(b64ToBytes(res.bytes), 'word_patched.docx');
  } else if (fmt === 'xlsx') {
    res = await patchXlsxFromEmbed();
    if (res.bytes) downloadBytes(b64ToBytes(res.bytes), 'book_real_patched.xlsx');
  } else {
    res = await patchPptxFromDom();
    if (res.bytes) downloadBytes(b64ToBytes(res.bytes), 'pptx_patched.pptx');
  }
  if (!res.bytes) throw new Error('没有检测到改动');
  if (res.report && res.report.ok === false) throw new Error(res.report.message || '回写失败');
  const parts = res.report?.changedParts?.length ? ` · 重写 ${res.report.changedParts.join(', ')}` : '';
  setStatus(`保存回写成功：宿主保存接口已收到 ${res.size} bytes${parts}`);
  return res;
}

async function uiReopenCurrent() {
  const fmt = state.currentFormat;
  if (!fmt || !state[fmt]?.lastPatched) throw new Error('请先保存回写');
  const bytes = state[fmt].lastPatched;
  const b64 = bytesToB64(bytes);
  const filename = fmt === 'docx' ? 'word_patched.docx' : fmt === 'xlsx' ? 'book_real_patched.xlsx' : 'pptx_patched.pptx';
  await mountDeerflowPreview(bytes, filename, $('#preview'));
  let verified = false;
  if (fmt === 'docx') {
    const parsed = await rereadDocx(b64);
    await openDocxInUniver(bytes, $('#editor'));
    verified = parsed.text.includes('二级标题（Univer 编辑）')
      && parsed.text.includes('以及Univer编辑的蓝色')
      && parsed.html.includes('<strong>加粗文字</strong>')
      && parsed.html.includes('<em>和斜体</em>')
      && parsed.html.includes('color:#1155CC');
  } else if (fmt === 'xlsx') {
    const parsed = await rereadXlsx(b64, 'F2');
    await openXlsxEditable(bytes, $('#editor'), filename);
    verified = parsed.sheets.length === 2 && parsed.value === 'DeerFlow 编辑款';
  } else {
    const parsed = await rereadPptx(b64);
    await openPptxEditable(bytes, $('#editor'));
    verified = parsed.stats.slides === 3 && parsed.title === 'Quarterly Review 2026' && parsed.tableCell === 'Very High';
  }
  setStatus(verified
    ? `重新打开校验通过：${filename} 编辑生效，保真回写保留样式/其余部件`
    : `已重新打开 ${filename}（DeerFlow 预览 + 编辑器重载）`);
  return { verified, filename };
}

function wireUi() {
  const buttons = document.querySelectorAll('button[data-action]');
  for (const btn of buttons) {
    btn.addEventListener('click', async () => {
      const action = btn.getAttribute('data-action');
      const format = btn.getAttribute('data-format');
      try {
        if (action === 'open') await uiOpenSample(format);
        else if (action === 'edit') {
          if (state.currentFormat !== format) throw new Error('请先打开 ' + format.toUpperCase() + ' 示例');
          if (format === 'docx') await uiEditDocxDemo();
          else if (format === 'xlsx') await uiEditXlsxDemo();
          else await uiEditPptxDemo();
        } else if (action === 'save') {
          if (state.currentFormat !== format) throw new Error('请先打开 ' + format.toUpperCase() + ' 示例');
          await uiSaveCurrent();
        } else if (action === 'reopen') {
          if (state.currentFormat !== format) throw new Error('请先打开 ' + format.toUpperCase() + ' 示例');
          await uiReopenCurrent();
        }
      } catch (error) {
        setStatus('错误：' + (error.message || error));
      }
    });
  }
}

window.OoxmlIntegration = {
  loadBytes,
  b64ToBytes,
  bytesToB64,
  mountDeerflowPreview,
  disposePreview,
  previewText,
  openDocxInUniver,
  replaceDocxText,
  patchDocxFromSaved,
  openPptxEditable,
  editPptxDom,
  editPptxTableCell,
  patchPptxFromDom,
  rereadPptx,
  rereadDocx,
  syncDocxPatched,
  univerDocxSnapshot,
  openXlsxEditable,
  editXlsxCell,
  patchXlsxFromEmbed,
  rereadXlsx,
  openSample: uiOpenSample,
  editDocxDemo: uiEditDocxDemo,
  editXlsxDemo: uiEditXlsxDemo,
  editPptxDemo: uiEditPptxDemo,
  saveCurrent: uiSaveCurrent,
  reopenCurrent: uiReopenCurrent,
  state,
};

wireUi();
