import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverDocsCorePreset, convertClipboardHtmlToDocumentData } from '@univerjs/preset-docs-core';
import enUS from '@univerjs/preset-docs-core/locales/en-US';
import '@univerjs/preset-docs-core/lib/index.css';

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
  if (state.univer) { try { state.univer.dispose(); } catch (e) {} }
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
  const model = await P.readPptx(bytes);
  container.innerHTML = P.renderPptxHtml(model, { editable: true, width: 760 });
  state.pptx = { original: bytes, model, container };
  return { stats: model.stats, slides: model.slides.map((s) => ({ index: s.index, parts: s.part, shapes: s.shapes.length })) };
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
  state,
};
