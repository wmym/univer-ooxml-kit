/**
 * embed.js — zero-framework DOM embed layer.
 *
 * mountOoxmlEmbed(container, options) renders a local preview/editor for
 * docx / xlsx / pptx and writes edits back through the fidelity engines.
 * No Univer, React or DeerFlow dependency is required.
 */

import { createOoxmlExchange, detectFormat } from './service.js';

const STYLE_ID = 'ooxml-embed-style';
const STYLES = `
.ooxml-embed{font:14px/1.6 system-ui,-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;color:#1a1a1a;background:#fff;border:1px solid #e5e5ea;border-radius:8px;overflow:auto}
.ooxml-embed-doc{padding:20px 26px;font-family:"Times New Roman",SimSun,serif;font-size:16px;line-height:1.85;outline:none;min-height:120px}
.ooxml-embed-doc[contenteditable="true"]:focus{box-shadow:inset 0 0 0 2px rgba(66,87,214,.18)}
.ooxml-embed-doc h1{font-size:24px;border-bottom:2px solid #1155cc;padding-bottom:6px}
.ooxml-embed-doc h2{font-size:19px;color:#1155cc}
.ooxml-embed-doc table{border-collapse:collapse;width:100%}
.ooxml-embed-doc td,.ooxml-embed-doc th{border:1px solid #999;padding:5px 9px}
.ooxml-embed-doc img{max-width:100%}
.ooxml-embed-tabs{display:flex;gap:4px;padding:8px 8px 0;flex-wrap:wrap;background:#fafafc}
.ooxml-embed-tab{padding:5px 14px;border:1px solid #e0e0e6;border-bottom:none;border-radius:6px 6px 0 0;background:#fafafc;color:#666;font-size:13px;cursor:pointer}
.ooxml-embed-tab.on{background:#fff;color:#4257d6;font-weight:600;border-color:#4257d6}
.ooxml-embed-grid-wrap{overflow:auto;max-height:70vh;border-top:1px solid #e0e0e6;background:#fff}
.ooxml-embed-grid{border-collapse:collapse;font-size:13px;font-family:ui-monospace,Menlo,monospace}
.ooxml-embed-grid th{background:#f4f4f7;color:#888;font-weight:500;padding:3px 8px;border:1px solid #e8e8ee;position:sticky;top:0;z-index:2;font-size:11px}
.ooxml-embed-grid th.rowh{position:sticky;left:0;z-index:3;background:#f4f4f7;width:40px;text-align:center}
.ooxml-embed-grid td{border:1px solid #ececf2;padding:0;min-width:88px}
.ooxml-embed-grid td > div{padding:4px 8px;outline:none;min-height:26px;white-space:pre}
.ooxml-embed-grid td > div[contenteditable="true"]:focus{background:#f0f4ff;box-shadow:inset 0 0 0 2px #4257d6}
.ooxml-embed-grid td.num > div{text-align:right}
.ooxml-embed-pptx{padding:14px;background:#f5f5f7}
.ooxml-embed-bar{display:flex;gap:6px;flex-wrap:wrap;align-items:center;padding:8px;background:#fafafc;border-top:1px solid #e0e0e6;font-size:12px}
.ooxml-embed-bar button,.ooxml-embed-bar select{padding:4px 9px;border:1px solid #d5d5dd;border-radius:6px;background:#fff;font:inherit;font-size:12px;cursor:pointer}
.ooxml-embed-bar button:hover:not(:disabled){border-color:#4257d6;color:#4257d6}
`;

function ensureStyles() {
  if (typeof document === 'undefined' || document.getElementById(STYLE_ID)) return;
  const style = document.createElement('style');
  style.id = STYLE_ID;
  style.textContent = STYLES;
  document.head.appendChild(style);
}

function assertElement(container) {
  const el = typeof container === 'string' ? document.querySelector(container) : container;
  if (!el || el.nodeType !== 1) throw new Error('[ooxml] mountOoxmlEmbed requires a container element');
  return el;
}

function toUint8Array(value) {
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  throw new TypeError('[ooxml] bytes must be Uint8Array, ArrayBuffer or ArrayBufferView');
}

function escapeHtml(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function extensionFor(format) {
  return format === 'docx' ? 'docx' : format === 'xlsx' ? 'xlsx' : 'pptx';
}

function patchedFilename(filename, format) {
  const ext = extensionFor(format);
  const re = new RegExp(`\\.(${ext}|docx|xlsx|pptx)$`, 'i');
  if (re.test(filename)) return filename.replace(re, `_patched.${ext}`);
  return `${filename}_patched.${ext}`;
}

function filenameFromUrl(url, baseURI) {
  try {
    const pathname = new URL(url, baseURI).pathname;
    return decodeURIComponent(pathname.split('/').pop() || 'document');
  } catch (e) {
    return String(url).split('/').pop() || 'document';
  }
}

async function normalizeInput(input, options) {
  const merged = input && typeof input === 'object' ? input : { source: input };
  let filename = merged.filename || options.filename || '';
  let data = merged.bytes ?? merged.file ?? merged.source ?? options.bytes ?? options.file ?? options.source;
  if (data == null) throw new Error('[ooxml] no file bytes or source provided');

  if (typeof Blob !== 'undefined' && data instanceof Blob) {
    if (!filename && typeof data.name === 'string') filename = data.name;
    data = new Uint8Array(await data.arrayBuffer());
  } else if (typeof data === 'string') {
    if (!filename) filename = filenameFromUrl(data, typeof document !== 'undefined' ? document.baseURI : undefined);
    const res = await fetch(data);
    if (!res.ok) throw new Error(`[ooxml] fetch failed: ${data} (${res.status})`);
    data = new Uint8Array(await res.arrayBuffer());
  } else {
    data = toUint8Array(data);
  }

  if (!filename) filename = `document.${extensionFor(detectFormat(data) || 'docx')}`;
  const format = detectFormat(data);
  if (!format) throw new Error('[ooxml] unsupported file format (expected docx / xlsx / pptx)');
  return { filename, bytes: data, format };
}

function docTextOf(el) {
  let out = '';
  const visit = (node) => {
    if (node.nodeType === 3) { out += node.nodeValue || ''; return; }
    if (node.nodeType !== 1) return;
    const tag = node.tagName;
    if (tag === 'UL' || tag === 'OL' || tag === 'TABLE' || tag === 'SCRIPT' || tag === 'STYLE') return;
    if (tag === 'BR') { out += '\n'; return; }
    for (const child of node.childNodes) visit(child);
  };
  for (const child of el.childNodes) visit(child);
  return out.replace(/\u00a0/g, ' ').replace(/\n+$/g, '');
}

function cellParagraphsOf(cell) {
  const paras = [''];
  const visit = (node) => {
    if (node.nodeType === 3) {
      paras[paras.length - 1] += (node.nodeValue || '').replace(/\u00a0/g, ' ');
      return;
    }
    if (node.nodeType !== 1) return;
    if (node.tagName === 'BR') { paras.push(''); return; }
    for (const child of node.childNodes) visit(child);
  };
  for (const child of cell.childNodes) visit(child);
  return paras;
}

function buildDocxTables(editorEl) {
  const tables = [];
  for (const table of editorEl.querySelectorAll('table')) {
    const rows = [];
    const trs = [];
    for (const child of table.children) {
      if (child.tagName === 'TR') trs.push(child);
      else if (child.tagName === 'THEAD' || child.tagName === 'TBODY' || child.tagName === 'TFOOT') {
        for (const row of child.children) if (row.tagName === 'TR') trs.push(row);
      }
    }
    for (const tr of trs) {
      const cells = [];
      for (const cell of [...tr.children]) {
        if (cell.tagName !== 'TD' && cell.tagName !== 'TH') continue;
        cells.push({ paragraphs: cellParagraphsOf(cell) });
      }
      rows.push({ cells });
    }
    tables.push({ rows });
  }
  return tables;
}

function buildDocxSnapshot(editorEl) {
  const blocks = [];
  const walkList = (list) => {
    for (const child of list.children) {
      if (child.tagName !== 'LI') continue;
      blocks.push(docTextOf(child));
      for (const sub of child.children) {
        if (sub.tagName === 'UL' || sub.tagName === 'OL') walkList(sub);
      }
    }
  };
  for (const child of editorEl.children) {
    const tag = child.tagName;
    if (tag === 'TABLE' || tag === 'IMG' || tag === 'HR' || tag === 'FIGURE') continue;
    if (tag === 'UL' || tag === 'OL') { walkList(child); continue; }
    blocks.push(docTextOf(child));
  }
  return {
    body: {
      dataStream: blocks.map((text) => text + '\r').join(''),
      textRuns: [],
      paragraphs: [],
    },
    tables: buildDocxTables(editorEl),
  };
}

function xlsxSnapshotFromImport(sheets) {
  const out = { sheets: {} };
  for (const sh of sheets) {
    const cellData = {};
    for (const cell of sh.cells) {
      const rc = globalThis.MiniXlsx.refToRC(cell.ref);
      if (!rc) continue;
      cellData[rc.r] = cellData[rc.r] || {};
      const next = { v: cell.v };
      if (cell.f) next.f = cell.f;
      if (cell.s) next.s = cell.s;
      cellData[rc.r][rc.c] = next;
    }
    const sheet = { name: sh.name, cellData };
    if (Array.isArray(sh.merges)) sheet.merges = sh.merges.slice();
    out.sheets[sh.sheetId] = sheet;
  }
  return out;
}

function readCellValue(sheetSnap, r, c) {
  const cell = sheetSnap.cellData[r] && sheetSnap.cellData[r][c];
  if (!cell || cell.deleted) return '';
  return cell.v == null ? '' : String(cell.v);
}

function writeCellValue(sheetSnap, r, c, text) {
  sheetSnap.cellData[r] = sheetSnap.cellData[r] || {};
  const prev = sheetSnap.cellData[r][c] || null;
  if (text === '') {
    if (prev) sheetSnap.cellData[r][c] = null;
    else delete sheetSnap.cellData[r][c];
    return;
  }
  const cell = {};
  if (prev && prev.f) {
    cell.f = prev.f;
    if (text !== String(prev.v)) cell.v = text;
  } else if (/^-?\d+(\.\d+)?$/.test(text)) {
    cell.v = Number(text);
  } else {
    cell.v = text;
  }
  if (prev && prev.s) cell.s = prev.s;
  sheetSnap.cellData[r][c] = cell;
}

/**
 * Mount a self-contained preview/editor into a DOM container.
 *
 * @param {Element|string} container
 * @param {object} options
 * @param {string} [options.filename]
 * @param {Uint8Array|ArrayBuffer} [options.bytes]
 * @param {string|Blob|File} [options.source] URL or Blob/File
 * @param {boolean} [options.editable=true]
 * @param {number} [options.width=760] PPTX render width in CSS px
 * @param {(payload: object) => any} [options.save] persistence hook
 * @param {(detail: object) => void} [options.onOpen]
 * @param {(detail: object) => void} [options.onChange]
 * @param {(detail: object) => void} [options.onSave]
 * @param {(detail: object) => void} [options.onError]
 */
export async function mountOoxmlEmbed(container, options = {}) {
  ensureStyles();
  const host = assertElement(container);
  const service = createOoxmlExchange();
  const listeners = { open: new Set(), change: new Set(), save: new Set(), error: new Set() };
  const state = {
    filename: '',
    format: null,
    originalBytes: null,
    editable: options.editable !== false,
    stats: null,
    docEditor: null,
    xlsx: null,
    pptx: null,
    destroyed: false,
  };

  host.innerHTML = '';
  const root = document.createElement('div');
  root.className = 'ooxml-embed';
  root.setAttribute('data-ooxml-embed', '');
  host.appendChild(root);

  function emit(type, detail) {
    const listenersSet = listeners[type];
    if (listenersSet) {
      for (const fn of [...listenersSet]) {
        try { fn(detail); } catch (e) { console.error('[ooxml] listener failed', e); }
      }
    }
    const cb = options[`on${type[0].toUpperCase()}${type.slice(1)}`];
    if (typeof cb === 'function') {
      try { cb(detail); } catch (e) { console.error('[ooxml] callback failed', e); }
    }
    if (typeof CustomEvent !== 'undefined') {
      root.dispatchEvent(new CustomEvent(`ooxml:${type}`, { detail, bubbles: true, composed: true }));
    }
  }

  function onInput(event) {
    if (!state.editable || !state.format) return;
    if (state.format === 'xlsx') {
      const cellEl = event.target && event.target.closest ? event.target.closest('[data-xlsx-r][data-xlsx-c]') : null;
      if (!cellEl) return;
      const r = Number(cellEl.getAttribute('data-xlsx-r'));
      const c = Number(cellEl.getAttribute('data-xlsx-c'));
      const sheetId = cellEl.getAttribute('data-xlsx-sheet');
      const sheetSnap = state.xlsx && state.xlsx.snapshot.sheets[sheetId];
      if (!sheetSnap || !r || !c) return;
      const text = String(cellEl.textContent || '').replace(/\u00a0/g, ' ').trim();
      writeCellValue(sheetSnap, r, c, text);
    }
    emit('change', { format: state.format, filename: state.filename });
  }
  root.addEventListener('input', onInput);

  function renderDocx(html) {
    const editor = document.createElement('div');
    editor.className = 'ooxml-embed-doc';
    editor.setAttribute('contenteditable', state.editable ? 'true' : 'false');
    editor.setAttribute('spellcheck', 'false');
    editor.innerHTML = html || '<p><br></p>';
    root.appendChild(editor);
    state.docEditor = editor;
  }

  function renderXlsx() {
    const { snapshot, book, activeSheet } = state.xlsx;
    const sheet = book.sheets[activeSheet];
    const sheetSnap = snapshot.sheets[sheet.sheetId];
    const tabs = document.createElement('div');
    tabs.className = 'ooxml-embed-tabs';
    book.sheets.forEach((sh, idx) => {
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = 'ooxml-embed-tab' + (idx === activeSheet ? ' on' : '');
      tab.textContent = sh.name;
      tab.addEventListener('click', () => {
        state.xlsx.activeSheet = idx;
        root.innerHTML = '';
        renderXlsx();
      });
      tabs.appendChild(tab);
    });
    const wrap = document.createElement('div');
    wrap.className = 'ooxml-embed-grid-wrap';
    let maxR = 0;
    let maxC = 0;
    for (const [rStr, cols] of Object.entries(sheetSnap.cellData)) {
      const r = Number(rStr);
      if (!Number.isFinite(r)) continue;
      for (const cStr of Object.keys(cols || {})) {
        const c = Number(cStr);
        if (!Number.isFinite(c)) continue;
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    }
    maxR = Math.min(Math.max(maxR, 12) + 2, 60);
    maxC = Math.min(Math.max(maxC, 6) + 1, 16);
    let html = '<table class="ooxml-embed-grid"><thead><tr><th class="rowh"></th>';
    for (let c = 1; c <= maxC; c++) html += `<th>${globalThis.MiniXlsx.numToCol(c)}</th>`;
    html += '</tr></thead><tbody>';
    for (let r = 1; r <= maxR; r++) {
      html += `<tr><th class="rowh">${r}</th>`;
      for (let c = 1; c <= maxC; c++) {
        const value = readCellValue(sheetSnap, r, c);
        const isNum = value !== '' && /^-?\d+(\.\d+)?$/.test(value);
        const editableAttr = state.editable ? ' contenteditable="true"' : '';
        html += `<td class="${isNum ? 'num' : ''}"><div data-xlsx-r="${r}" data-xlsx-c="${c}" data-xlsx-sheet="${escapeHtml(sheet.sheetId)}"${editableAttr} spellcheck="false">${escapeHtml(value)}</div></td>`;
      }
      html += '</tr>';
    }
    html += '</tbody></table>';
    wrap.innerHTML = html;
    root.appendChild(tabs);
    if (state.editable) {
      const bar = document.createElement('div');
      bar.className = 'ooxml-embed-bar';
      const rerender = () => { root.innerHTML = ''; renderXlsx(); };
      const addBtn = document.createElement('button');
      addBtn.type = 'button';
      addBtn.textContent = '+ 工作表';
      addBtn.setAttribute('data-xlsx-action', 'add-sheet');
      addBtn.addEventListener('click', () => {
        let n = book.sheets.length + 1;
        const names = new Set(book.sheets.map((s) => s.name));
        let name = `Sheet${n}`;
        while (names.has(name)) name = `Sheet${++n}`;
        const key = `new_${Date.now()}_${n}`;
        snapshot.sheets[key] = { name, new: true, cellData: {}, merges: [] };
        book.sheets.push({ sheetId: key, name, cells: new Map(), merges: [] });
        state.xlsx.activeSheet = book.sheets.length - 1;
        rerender();
        emit('change', { format: state.format, filename: state.filename });
      });
      const renameBtn = document.createElement('button');
      renameBtn.type = 'button';
      renameBtn.textContent = '重命名';
      renameBtn.setAttribute('data-xlsx-action', 'rename-sheet');
      renameBtn.addEventListener('click', () => {
        const current = book.sheets[activeSheet];
        const next = typeof prompt === 'function' ? prompt('工作表名称', current.name) : null;
        if (!next || !next.trim() || next.trim() === current.name) return;
        current.name = next.trim();
        if (sheetSnap) sheetSnap.name = current.name;
        rerender();
        emit('change', { format: state.format, filename: state.filename });
      });
      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.textContent = '删除当前表';
      delBtn.setAttribute('data-xlsx-action', 'delete-sheet');
      delBtn.addEventListener('click', () => {
        if (book.sheets.length <= 1) return;
        const current = book.sheets[activeSheet];
        if (sheetSnap) sheetSnap.deleted = true;
        book.sheets.splice(activeSheet, 1);
        state.xlsx.activeSheet = Math.max(0, Math.min(activeSheet, book.sheets.length - 1));
        rerender();
        emit('change', { format: state.format, filename: state.filename });
      });
      bar.append(addBtn, renameBtn, delBtn);
      root.appendChild(bar);
    }
    root.appendChild(wrap);
  }

  function renderPptx() {
    const wrap = document.createElement('div');
    wrap.className = 'ooxml-embed-pptx';
    const bar = document.createElement('div');
    bar.className = 'ooxml-embed-bar';
    const slideSel = document.createElement('select');
    slideSel.setAttribute('data-pptx-slide-select', '');
    const body = document.createElement('div');
    root.appendChild(wrap);
    wrap.appendChild(body);
    if (state.editable) wrap.appendChild(bar);
    state.pptx.container = wrap;
    state.pptx.body = body;
    state.pptx.slideSel = slideSel;

    const getSlideIdx = () => {
      const idx = Number(slideSel.value);
      const slides = state.pptx.model.slides;
      return Number.isFinite(idx) && idx >= 0 && idx < slides.length ? idx : 0;
    };
    const syncEdits = () => {
      const M = globalThis.MiniPptx;
      M.applyDomEdits(state.pptx.model, wrap);
      return M;
    };
    const rerender = () => {
      const model = state.pptx.model;
      slideSel.innerHTML = model.slides.map((s, i) => {
        const title = (s.shapes || []).map((sh) => sh.paragraphs?.[0]?.text).find(Boolean) || `幻灯片 ${i + 1}`;
        return `<option value="${i}">${i + 1}. ${escapeHtml(title.slice(0, 24))}</option>`;
      }).join('');
      slideSel.value = String(Math.min(state.pptx.activeSlide || 0, Math.max(0, model.slides.length - 1)));
      body.innerHTML = globalThis.MiniPptx.renderPptxHtml(model, {
        editable: state.editable,
        width: options.width || 760,
      });
    };
    const applyAction = (fn) => {
      if (!state.editable) return;
      try {
        const M = syncEdits();
        state.pptx.activeSlide = getSlideIdx();
        fn(M, state.pptx.model, state.pptx.activeSlide);
        rerender();
        emit('change', { format: state.format, filename: state.filename });
      } catch (e) {
        emit('error', { error: e, format: state.format, filename: state.filename });
      }
    };
    state.pptx.rerender = rerender;
    if (state.editable) {
      slideSel.addEventListener('change', () => {
        state.pptx.activeSlide = getSlideIdx();
      });
      const mkBtn = (label, action, fn) => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.textContent = label;
        btn.setAttribute('data-pptx-action', action);
        btn.addEventListener('click', () => applyAction(fn));
        return btn;
      };
      const firstTable = (slide) => (slide.shapes || []).find((sh) => sh.kind === 'table');
      const addTextShape = (slide) => {
        const text = '新增文本框';
        slide.shapes.push({
          id: `new-${Date.now()}`,
          name: 'Text Box',
          kind: 'shape',
          editable: true,
          x: 914400, y: 3000000, cx: 3500000, cy: 600000,
          paragraphs: [{ text, runs: [{ text }], align: null, level: 0, bullet: false, complex: false }],
          new: true,
        });
      };
      bar.append(
        slideSel,
        mkBtn('复制页', 'duplicate-slide', (M, model, idx) => M.duplicateModelSlide(model, idx)),
        mkBtn('新增空白页', 'blank-slide', (M, model) => {
          model.slides.push({ newSlide: true, shapes: [], layoutPart: model.slides[0]?.layoutPart || null, index: model.slides.length });
        }),
        mkBtn('删除页', 'delete-slide', (M, model, idx) => M.deleteModelSlide(model, idx)),
        mkBtn('上移', 'move-slide-up', (M, model, idx) => M.moveModelSlide(model, idx, idx - 1)),
        mkBtn('下移', 'move-slide-down', (M, model, idx) => M.moveModelSlide(model, idx, idx + 1)),
        mkBtn('+ 文本框', 'add-textbox', (M, model, idx) => addTextShape(model.slides[idx])),
        mkBtn('表格+行', 'table-add-row', (M, model, idx) => M.addTableRow(firstTable(model.slides[idx]))),
        mkBtn('表格-行', 'table-del-row', (M, model, idx) => M.deleteTableRow(firstTable(model.slides[idx]))),
        mkBtn('表格+列', 'table-add-col', (M, model, idx) => M.addTableColumn(firstTable(model.slides[idx]))),
        mkBtn('表格-列', 'table-del-col', (M, model, idx) => M.deleteTableColumn(firstTable(model.slides[idx])))
      );
    }
    rerender();
  }

  function getSnapshot() {
    if (!state.format) throw new Error('[ooxml] no document is open');
    if (state.format === 'docx') return buildDocxSnapshot(state.docEditor);
    if (state.format === 'xlsx') return state.xlsx.snapshot;
    globalThis.MiniPptx.applyDomEdits(state.pptx.model, state.pptx.container);
    return globalThis.MiniPptx.buildSnapshot(state.pptx.model);
  }

  async function open(input) {
    if (state.destroyed) throw new Error('[ooxml] viewer has been destroyed');
    try {
      const initial = input === undefined;
      const norm = await normalizeInput(initial ? {} : input, initial ? options : {});
      const imported = await service.importFile(norm.bytes, norm.format);
      state.filename = norm.filename;
      state.format = norm.format;
      state.originalBytes = norm.bytes;
      state.stats = imported.data.stats || null;
      state.docEditor = null;
      state.xlsx = null;
      state.pptx = null;
      root.innerHTML = '';
      root.setAttribute('data-format', norm.format);

      if (norm.format === 'docx') {
        renderDocx(imported.data.html);
      } else if (norm.format === 'xlsx') {
        const sheets = imported.data.sheets || [];
        state.xlsx = {
          book: { sheets },
          snapshot: xlsxSnapshotFromImport(sheets),
          activeSheet: 0,
        };
        renderXlsx();
      } else {
        state.pptx = { model: imported.data.model, container: null };
        renderPptx();
      }

      const detail = {
        format: state.format,
        filename: state.filename,
        stats: state.stats,
        editable: state.editable,
      };
      emit('open', detail);
      return detail;
    } catch (error) {
      emit('error', { error, format: state.format, filename: state.filename });
      throw error;
    }
  }

  async function save() {
    if (state.destroyed) throw new Error('[ooxml] viewer has been destroyed');
    if (!state.format) throw new Error('[ooxml] no document is open');
    try {
      const snapshot = getSnapshot();
      const res = await service.patchFile(state.originalBytes, snapshot, state.format);
      const ok = !res.report || res.report.ok !== false;
      const bytes = res.bytes || null;
      const suggestedFilename = patchedFilename(state.filename, state.format);
      const result = {
        ok,
        changed: !!bytes && ok,
        format: state.format,
        filename: state.filename,
        suggestedFilename,
        bytes,
        report: res.report || null,
        saved: null,
      };
      if (result.changed && typeof options.save === 'function') {
        result.saved = await options.save({
          bytes,
          filename: state.filename,
          suggestedFilename,
          format: state.format,
          report: res.report,
          originalBytes: state.originalBytes,
        });
      }
      emit('save', result);
      return result;
    } catch (error) {
      emit('error', { error, format: state.format, filename: state.filename });
      throw error;
    }
  }

  function on(type, listener) {
    const set = listeners[type];
    if (!set) throw new Error(`[ooxml] unknown event: ${type}`);
    if (typeof listener !== 'function') throw new TypeError('[ooxml] listener must be a function');
    set.add(listener);
    return () => set.delete(listener);
  }

  function off(type, listener) {
    const set = listeners[type];
    if (set) set.delete(listener);
  }

  function destroy() {
    if (state.destroyed) return;
    state.destroyed = true;
    root.removeEventListener('input', onInput);
    for (const set of Object.values(listeners)) set.clear();
    root.remove();
    state.docEditor = null;
    state.xlsx = null;
    state.pptx = null;
    state.originalBytes = null;
  }

  const viewer = {
    open,
    save,
    getSnapshot,
    on,
    off,
    destroy,
    container: host,
    get root() { return root; },
    get format() { return state.format; },
    get filename() { return state.filename; },
    get editable() { return state.editable; },
    get originalBytes() { return state.originalBytes; },
  };

  if (options.bytes != null || options.source != null || options.file != null) {
    await open();
  }

  return viewer;
}
