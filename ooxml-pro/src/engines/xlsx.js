/**
 * xlsx.js — xlsx 地址级回写引擎
 *
 * 核心思路：xlsx 是稀疏地址网格，单元格有天然主键（A1）。
 * 所以回写不需要任何对齐算法，就是一次 Map merge：
 *   有 → 改；没有 → 插；原文件有但快照没 → 删。
 *
 * 保真关键：
 *   1. 字符串一律写 inlineStr，绝不碰 sharedStrings.xml（索引是全表共享的，改错一个全表串位）
 *   2. 样式只改 s 属性指向的索引，styles.xml 里原有条目一个不删
 *   3. 合并单元格按 snapshot.merges 更新；条件格式 / 数据验证 / 图表 / 图片锚点 / 透视表
 *      在 sheetData 之外，天然免疫
 *   4. 写公式就删缓存值 + 置 fullCalcOnLoad，让 Excel 一打开就重算
 *   5. 支持工作表新增/重命名/删除、合并单元格更新、基础样式与数字格式追加
 *
 * 不支持：行列插入删除。xlsx 没有「行」这个实体，插一行等于后面所有 row 的 r 全 +1
 *        外加所有公式引用重写，成本极高且极易错。检测到就拒绝，让上层降级。
 */

(function () {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const XML_NS = 'http://www.w3.org/XML/1998/namespace';

  function getZip() {
    if (globalThis.MiniDocCore && globalThis.MiniDocCore.Zip) return globalThis.MiniDocCore.Zip;
    try { return require('./core.js').Zip; } catch (e) { throw new Error('xlsx.js 依赖 core.js 的 Zip 实现'); }
  }

  /* ================= 地址工具 ================= */
  function colToNum(letters) {
    let n = 0;
    for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n; // A=1
  }
  function numToCol(n) {
    let s = '';
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; }
    return s;
  }
  function refToRC(ref) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    if (!m) return null;
    return { c: colToNum(m[1]), r: parseInt(m[2], 10) };
  }
  function rcToRef(r, c) { return numToCol(c) + r; }

  /* ================= DOM 小工具 ================= */
  function els(parent, localName) {
    return parent ? [...parent.getElementsByTagNameNS(NS, localName)] : [];
  }
  function el1(parent, localName) {
    const list = els(parent, localName);
    return list.length ? list[0] : null;
  }
  function kids(el) {
    return el ? [...el.children] : [];
  }
  function mk(doc, name) { return doc.createElementNS(NS, name); }
  function mkT(doc, text) {
    const t = mk(doc, 't');
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.textContent = text;
    return t;
  }

  /* ================= 读取 ================= */
  async function readXlsx(bytes) {
    const Zip = getZip();
    const files = await Zip.read(bytes);
    const dec = new TextDecoder('utf-8');
    const parse = (name) => {
      if (!files[name]) return null;
      return new DOMParser().parseFromString(dec.decode(files[name]), 'application/xml');
    };

    const wbDoc = parse('xl/workbook.xml');
    if (!wbDoc) throw new Error('不是有效的 xlsx：缺少 xl/workbook.xml');
    const relDoc = parse('xl/_rels/workbook.xml.rels');

    const relMap = new Map();
    if (relDoc) {
      for (const r of [...relDoc.getElementsByTagNameNS(NS_PR, 'Relationship')]) {
        relMap.set(r.getAttribute('Id'), r.getAttribute('Target'));
      }
    }

    const sheetNodes = els(wbDoc, 'sheet');
    const sheets = sheetNodes.map((s, i) => {
      const rid = s.getAttributeNS(NS_R, 'id') || s.getAttribute('r:id');
      let target = relMap.get(rid) || `worksheets/sheet${i + 1}.xml`;
      target = target.replace(/^\//, '').replace(/^xl\//, '');
      return {
        name: s.getAttribute('name'),
        sheetId: s.getAttribute('sheetId'),
        state: s.getAttribute('state') || 'visible',
        path: 'xl/' + target,
      };
    });

    // 共享字符串
    const sstDoc = parse('xl/sharedStrings.xml');
    const sharedStrings = [];
    if (sstDoc) {
      for (const si of els(sstDoc, 'si')) {
        let txt = '';
        for (const t of els(si, 't')) txt += t.textContent;
        sharedStrings.push(txt);
      }
    }

    // 样式（只读索引，用于展示）
    const styles = readStyles(parse('xl/styles.xml'));

    for (const sh of sheets) {
      const doc = parse(sh.path);
      sh.cells = new Map();
      if (!doc) continue;
      const sheetData = el1(doc, 'sheetData');
      if (sheetData) {
        for (const row of els(sheetData, 'row')) {
          for (const c of kids(row)) {
            if (c.localName !== 'c') continue;
            const ref = c.getAttribute('r');
            if (!ref) continue;
            sh.cells.set(ref, decodeCell(c, sharedStrings));
          }
        }
      }
      const dim = el1(doc, 'dimension');
      sh.dimension = dim ? dim.getAttribute('ref') : null;
      sh.rows = els(sheetData, 'row').length;
      sh.merges = els(doc, 'mergeCell').map((m) => m.getAttribute('ref')).filter(Boolean);
    }

    return { sheets, sharedStrings, styles, _files: files };
  }

  function decodeCell(c, sharedStrings) {
    const t = c.getAttribute('t') || 'n';
    const s = c.getAttribute('s');
    const f = el1(c, 'f');
    const v = el1(c, 'v');
    const is = el1(c, 'is');
    let val = null;

    if (t === 's' && v) val = sharedStrings[parseInt(v.textContent, 10)] ?? '';
    else if (t === 'inlineStr' && is) {
      val = els(is, 't').map((x) => x.textContent).join('');
    } else if (t === 'b' && v) val = v.textContent === '1';
    else if (t === 'str' && v) val = v.textContent;
    else if (t === 'e' && v) val = v.textContent;
    else if (v) {
      const num = Number(v.textContent);
      val = Number.isNaN(num) ? v.textContent : num;
    }
    return {
      v: val,
      t,
      s: s != null ? parseInt(s, 10) : 0,
      f: f ? f.textContent : null,
      raw: c.outerHTML,
    };
  }

  function readStyles(doc) {
    const out = { fonts: 0, fills: 0, borders: 0, cellXfs: 0, numFmts: 0, hasDoc: !!doc };
    if (!doc) return out;
    const count = (n) => {
      const el = el1(doc, n);
      return el ? parseInt(el.getAttribute('count') || '0', 10) || kids(el).length : 0;
    };
    out.fonts = count('fonts');
    out.fills = count('fills');
    out.borders = count('borders');
    out.cellXfs = count('cellXfs');
    out.numFmts = count('numFmts');
    return out;
  }

  /* ================= 样式簿：按需新建 xf ================= */
  /**
   * 把 Univer 的样式对象映射成 xlsx 的 cellXf 索引。
   * 已有等价条目就复用，没有就 append —— 原有条目一律不动。
   */
  function createStyleBook(stylesDoc) {
    if (!stylesDoc) return { resolve: () => 0, added: 0, numFmtsAdded: 0, doc: null };

    const ensured = {};
    const ensureContainer = (name, afterNames) => {
      let el = el1(stylesDoc, name);
      if (el) return el;
      el = mk(stylesDoc, name);
      el.setAttribute('count', '0');
      // 按 schema 顺序插入
      const order = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles'];
      const idx = order.indexOf(name);
      let ref = null;
      for (let i = idx + 1; i < order.length; i++) {
        const nxt = el1(stylesDoc, order[i]);
        if (nxt) { ref = nxt; break; }
      }
      if (ref && ref.parentNode) ref.parentNode.insertBefore(el, ref);
      else stylesDoc.documentElement.appendChild(el);
      return el;
    };

    const fontsEl = ensureContainer('fonts');
    const fillsEl = ensureContainer('fills');
    const bordersEl = ensureContainer('borders');
    const cellXfsEl = ensureContainer('cellXfs');

    // 至少要有一条基础条目，否则 Excel 打不开
    if (!kids(fontsEl).length) {
      const f = mk(stylesDoc, 'font'); f.appendChild(mk(stylesDoc, 'sz')).setAttribute('val', '11');
      f.appendChild(mk(stylesDoc, 'name')).setAttribute('val', 'Calibri');
      fontsEl.appendChild(f);
    }
    if (kids(fillsEl).length < 2) {
      const f1 = mk(stylesDoc, 'fill');
      f1.appendChild(mk(stylesDoc, 'patternFill')).setAttribute('patternType', 'none');
      const f2 = mk(stylesDoc, 'fill');
      const pf = mk(stylesDoc, 'patternFill'); pf.setAttribute('patternType', 'gray125');
      f2.appendChild(pf);
      fillsEl.appendChild(f1); fillsEl.appendChild(f2);
    }
    if (!kids(bordersEl).length) {
      bordersEl.appendChild(mk(stylesDoc, 'border'));
    }
    if (!kids(cellXfsEl).length) {
      const xf = mk(stylesDoc, 'xf');
      xf.setAttribute('numFmtId', '0'); xf.setAttribute('fontId', '0');
      xf.setAttribute('fillId', '0'); xf.setAttribute('borderId', '0');
      xf.setAttribute('xfId', '0');
      cellXfsEl.appendChild(xf);
    }

    const sync = (el) => el.setAttribute('count', String(kids(el).length));
    const key = (el) => {
      // 归一化：去掉属性顺序差异，只比较语义
      return [...el.attributes].map((a) => a.name + '=' + a.value).sort().join('|')
        + '#' + el.innerHTML;
    };

    const findOrAdd = (container, el) => {
      const k = key(el);
      const list = kids(container);
      for (let i = 0; i < list.length; i++) if (key(list[i]) === k) return i;
      container.appendChild(el);
      sync(container);
      return kids(container).length - 1;
    };

    const alignMapH = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify' };
    const alignMapV = { 1: 'top', 2: 'center', 3: 'bottom' };

    let numFmtsAdded = 0;

    function resolveNumFmtId(nf, baseNumFmtId) {
      if (nf == null) return String(baseNumFmtId || '0');
      if (typeof nf === 'number' || /^\d+$/.test(String(nf).trim())) return String(parseInt(nf, 10)) || '0';
      const code = String(nf);
      const numFmtsEl = ensureContainer('numFmts');
      for (const item of kids(numFmtsEl)) {
        if (item.getAttribute('formatCode') === code) return item.getAttribute('numFmtId');
      }
      let maxId = 163;
      for (const item of kids(numFmtsEl)) {
        const n = parseInt(item.getAttribute('numFmtId') || '0', 10);
        if (Number.isFinite(n) && n > maxId) maxId = n;
      }
      const id = String(maxId + 1);
      const nfEl = mk(stylesDoc, 'numFmt');
      nfEl.setAttribute('numFmtId', id);
      nfEl.setAttribute('formatCode', code);
      numFmtsEl.appendChild(nfEl);
      sync(numFmtsEl);
      numFmtsAdded++;
      return id;
    }

    function resolve(style, baseXfIndex) {
      if (style == null) return baseXfIndex ?? 0;
      if (typeof style === 'number') return style;
      if (typeof style !== 'object') return baseXfIndex ?? 0;

      const k = JSON.stringify(style);
      if (ensured[k] != null) return ensured[k];

      const baseIdx = baseXfIndex != null ? baseXfIndex : 0;
      const baseXf = kids(cellXfsEl)[baseIdx] || kids(cellXfsEl)[0];
      const baseFontId = parseInt(baseXf?.getAttribute('fontId') || '0', 10);
      const baseFillId = parseInt(baseXf?.getAttribute('fillId') || '0', 10);
      const baseBorderId = parseInt(baseXf?.getAttribute('borderId') || '0', 10);
      const baseNumFmtId = baseXf?.getAttribute('numFmtId') || '0';
      const nfInput = style.nf !== undefined ? style.nf : (style.numFmt !== undefined ? style.numFmt : style.numberFormat);
      const numFmtId = nfInput !== undefined ? resolveNumFmtId(nfInput, baseNumFmtId) : baseNumFmtId;
      const numFmtChanged = nfInput !== undefined && String(numFmtId) !== String(baseNumFmtId || '0');

      /* ---- 字体 ---- */
      let fontId = baseFontId;
      const fontDirty = ['bl', 'it', 'ul', 'st', 'cl', 'fs', 'ff'].some((p) => style[p] != null);
      if (fontDirty) {
        const basedFont = kids(fontsEl)[baseFontId];
        const font = mk(stylesDoc, 'font');
        const addIf = (name, val) => {
          const e = mk(stylesDoc, name);
          if (val !== true) e.setAttribute('val', String(val));
          font.appendChild(e);
          return e;
        };
        if (style.bl) addIf('b');
        if (style.it) addIf('i');
        if (style.st || style.strike) addIf('strike');
        if (style.ul || style.underline) addIf('u');
        if (style.fs != null) addIf('sz', style.fs);
        if (style.ff) addIf('name', style.ff);
        const color = style.cl || style.color;
        if (color) {
          const col = mk(stylesDoc, 'color');
          col.setAttribute('rgb', argb(color));
          font.appendChild(col);
        }
        // 没有显式字号/字体时沿用基础字体，避免 Excel 用默认值覆盖
        if (style.fs == null && style.ff == null && basedFont) {
          for (const c of kids(basedFont)) {
            if (c.localName === 'sz' || c.localName === 'name' || c.localName === 'family' || c.localName === 'scheme') {
              font.appendChild(c.cloneNode(true));
            }
          }
        }
        fontId = findOrAdd(fontsEl, font);
      }

      /* ---- 填充 ---- */
      let fillId = baseFillId;
      const bg = style.bg || style.bgColor;
      if (bg) {
        const fill = mk(stylesDoc, 'fill');
        const pf = mk(stylesDoc, 'patternFill');
        pf.setAttribute('patternType', 'solid');
        const fg = mk(stylesDoc, 'fgColor'); fg.setAttribute('rgb', argb(bg)); pf.appendChild(fg);
        const bgc = mk(stylesDoc, 'bgColor'); bgc.setAttribute('indexed', '64'); pf.appendChild(bgc);
        fill.appendChild(pf);
        fillId = findOrAdd(fillsEl, fill);
      }

      /* ---- 对齐与自动换行 ---- */
      let hasAlign = false;
      let alignAttrs = null;
      if (style.ht != null || style.vt != null || style.tb != null) {
        hasAlign = true;
        alignAttrs = {};
        const h = typeof style.ht === 'number' ? alignMapH[style.ht] : style.ht;
        const v = typeof style.vt === 'number' ? alignMapV[style.vt] : style.vt;
        if (h) alignAttrs.horizontal = h;
        if (v) alignAttrs.vertical = v;
        const wrap = style.tb === 3 || style.tb === 'WRAP' || style.tb === 2;
        if (wrap) alignAttrs.wrapText = '1';
      }

      // 找完全一致的 xf
      const list = kids(cellXfsEl);
      for (let i = 0; i < list.length; i++) {
        const xf = list[i];
        if (parseInt(xf.getAttribute('fontId') || '0', 10) !== fontId) continue;
        if (parseInt(xf.getAttribute('fillId') || '0', 10) !== fillId) continue;
        if (parseInt(xf.getAttribute('numFmtId') || '0', 10) !== parseInt(numFmtId || '0', 10)) continue;
        const al = el1(xf, 'alignment');
        if (hasAlign) {
          if (!al) continue;
          const ok = Object.entries(alignAttrs).every(([k2, v2]) => al.getAttribute(k2) === v2);
          if (!ok) continue;
        } else if (al) continue;
        ensured[k] = i;
        return i;
      }

      const xf = mk(stylesDoc, 'xf');
      xf.setAttribute('numFmtId', String(numFmtId || '0'));
      xf.setAttribute('fontId', String(fontId));
      xf.setAttribute('fillId', String(fillId));
      xf.setAttribute('borderId', String(baseBorderId));
      xf.setAttribute('xfId', '0');
      if (fontDirty) xf.setAttribute('applyFont', '1');
      if (bg) xf.setAttribute('applyFill', '1');
      if (numFmtChanged) xf.setAttribute('applyNumberFormat', '1');
      if (hasAlign) {
        xf.setAttribute('applyAlignment', '1');
        const al = mk(stylesDoc, 'alignment');
        for (const [k2, v2] of Object.entries(alignAttrs)) al.setAttribute(k2, v2);
        xf.appendChild(al);
      }
      cellXfsEl.appendChild(xf);
      sync(cellXfsEl);
      const idx = kids(cellXfsEl).length - 1;
      ensured[k] = idx;
      return idx;
    }

    function argb(color) {
      if (typeof color === 'string') {
        let h = color.replace('#', '').trim();
        if (h.length === 3) h = h.split('').map((x) => x + x).join('');
        if (h.length === 6) return 'FF' + h.toUpperCase();
        if (h.length === 8) return h.toUpperCase();
      }
      if (color && typeof color === 'object' && color.rgb) return argb(color.rgb);
      return 'FF000000';
    }

    const origCount = kids(cellXfsEl).length;
    return {
      resolve,
      doc: stylesDoc,
      get added() { return kids(cellXfsEl).length - origCount; },
      get numFmtsAdded() { return numFmtsAdded; },
    };
  }

  /* ================= 写回 ================= */
  function escXml(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function relsPathOfPart(part) {
    const i = part.lastIndexOf('/');
    if (i < 0) return `_rels/${part}.rels`;
    return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
  }

  function normalizeMergeRef(raw) {
    const ref = String(raw || '').trim().toUpperCase();
    if (!ref) return null;
    if (ref.includes(':')) {
      const [a, b] = ref.split(':');
      const A = refToRC(a), B = refToRC(b);
      if (!A || !B) return null;
      const r1 = Math.min(A.r, B.r), r2 = Math.max(A.r, B.r);
      const c1 = Math.min(A.c, B.c), c2 = Math.max(A.c, B.c);
      if (r1 === r2 && c1 === c2) return rcToRef(r1, c1);
      return `${rcToRef(r1, c1)}:${rcToRef(r2, c2)}`;
    }
    const A = refToRC(ref);
    return A ? rcToRef(A.r, A.c) : null;
  }

  function applyMerges(doc, merges) {
    const refs = [];
    const seen = new Set();
    for (const raw of merges || []) {
      const norm = normalizeMergeRef(raw);
      if (!norm || seen.has(norm)) continue;
      seen.add(norm);
      refs.push(norm);
    }
    let mergeEl = el1(doc, 'mergeCells');
    const existing = mergeEl
      ? kids(mergeEl).filter((x) => x.localName === 'mergeCell').map((x) => x.getAttribute('ref')).filter(Boolean)
      : [];
    if (existing.length === refs.length && existing.every((r, i) => r === refs[i])) return false;
    if (!refs.length) {
      if (mergeEl && mergeEl.parentNode) {
        mergeEl.parentNode.removeChild(mergeEl);
        return true;
      }
      return false;
    }
    if (!mergeEl) {
      mergeEl = mk(doc, 'mergeCells');
      const sd = el1(doc, 'sheetData');
      if (sd && sd.parentNode) sd.parentNode.insertBefore(mergeEl, sd.nextSibling);
      else doc.documentElement.appendChild(mergeEl);
    }
    for (const c of [...kids(mergeEl)]) if (c.localName === 'mergeCell') mergeEl.removeChild(c);
    for (const ref of refs) {
      const m = mk(doc, 'mergeCell');
      m.setAttribute('ref', ref);
      mergeEl.appendChild(m);
    }
    mergeEl.setAttribute('count', String(refs.length));
    return true;
  }

  function buildWorksheetDoc(snap, styleBook, report) {
    const doc = new DOMParser().parseFromString(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS}" xmlns:r="${NS_R}"><sheetData/></worksheet>`,
      'application/xml'
    );
    const sheetData = el1(doc, 'sheetData');
    const cellData = snap.cellData || snap.data || {};
    const wanted = [];
    for (const [rStr, cols] of Object.entries(cellData)) {
      const r = parseInt(rStr, 10);
      if (!Number.isFinite(r)) continue;
      for (const [cStr, cell] of Object.entries(cols || {})) {
        const c = parseInt(cStr, 10);
        if (!Number.isFinite(c) || !cell) continue;
        const v = cell.v;
        const f = cell.f;
        if ((v == null || v === '') && !f) continue;
        wanted.push({ r, c, cell });
      }
    }
    wanted.sort((a, b) => a.r - b.r || a.c - b.c);
    for (const { r, c, cell } of wanted) {
      const rowEl = ensureRow(doc, sheetData, r);
      const cEl = mk(doc, 'c');
      cEl.setAttribute('r', rcToRef(r, c));
      const style = cell.s ?? cell.style ?? null;
      const xf = style != null ? styleBook.resolve(style, 0) : 0;
      cEl.setAttribute('s', String(xf));
      const formula = cell.f || null;
      if (formula) report.formulasTouched++;
      writeCell(doc, cEl, cell.v, formula, styleBook, style, 0, false);
      insertCellInRow(rowEl, cEl, c);
    }
    recomputeDimension(doc, sheetData);
    if (Array.isArray(snap.merges)) applyMerges(doc, snap.merges);
    return doc;
  }

  function ensureCTDoc(files, dec, state) {
    if (state.doc) return state.doc;
    if (!files['[Content_Types].xml']) return null;
    state.doc = new DOMParser().parseFromString(dec.decode(files['[Content_Types].xml']), 'application/xml');
    return state.doc;
  }

  function ctAddOverride(state, files, dec, partPath, contentType) {
    const doc = ensureCTDoc(files, dec, state);
    if (!doc) return;
    const abs = '/' + partPath.replace(/^\/+/, '');
    for (const el of [...doc.documentElement.children]) {
      if (el.localName === 'Override' && el.getAttribute('PartName') === abs) return;
    }
    const frag = new DOMParser().parseFromString(
      `<Override xmlns="http://schemas.openxmlformats.org/package/2006/content-types" PartName="${escXml(abs)}" ContentType="${escXml(contentType)}"/>`,
      'application/xml'
    );
    doc.documentElement.appendChild(doc.importNode(frag.documentElement, true));
    state.dirty = true;
  }

  function ctRemoveOverride(state, files, dec, partPath) {
    if (!files['[Content_Types].xml']) return;
    const doc = ensureCTDoc(files, dec, state);
    if (!doc) return;
    const abs = '/' + partPath.replace(/^\/+/, '');
    for (const el of [...doc.documentElement.children]) {
      if (el.localName === 'Override' && el.getAttribute('PartName') === abs) {
        doc.documentElement.removeChild(el);
        state.dirty = true;
      }
    }
  }

  function sanitizeSheetName(raw) {
    let name = String(raw == null ? '' : raw).replace(/[\[\]:*?\/\\]/g, '_').trim();
    if (!name) name = 'Sheet';
    if (name.length > 31) name = name.slice(0, 31);
    return name;
  }

  async function patchXlsx(originalBytes, workbook, opts = {}) {
    const Zip = getZip();
    const files = await Zip.read(originalBytes);
    const dec = new TextDecoder('utf-8');
    const enc = new TextEncoder();
    const report = {
      ok: true,
      sheets: [],
      stylesAdded: 0,
      numFmtsAdded: 0,
      formulasTouched: 0,
      sheetsAdded: 0,
      sheetsDeleted: 0,
      sheetsRenamed: 0,
      mergesUpdated: 0,
      changedParts: [],
      skipped: [],
      message: '',
    };
    const markChangedPart = (name) => {
      if (!report.changedParts.includes(name)) report.changedParts.push(name);
    };

    const parse = (name) => files[name]
      ? new DOMParser().parseFromString(dec.decode(files[name]), 'application/xml')
      : null;

    const wbDoc = parse('xl/workbook.xml');
    if (!wbDoc) throw new Error('不是有效的 xlsx');
    const wbRelsPath = 'xl/_rels/workbook.xml.rels';
    let relDoc = parse(wbRelsPath);
    if (!relDoc) {
      relDoc = new DOMParser().parseFromString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PR}"></Relationships>`, 'application/xml');
    }
    const relMap = new Map();
    for (const r of [...relDoc.getElementsByTagNameNS(NS_PR, 'Relationship')]) {
      relMap.set(r.getAttribute('Id'), r.getAttribute('Target'));
    }

    const sstDoc = parse('xl/sharedStrings.xml');
    const sharedStrings = [];
    if (sstDoc) for (const si of els(sstDoc, 'si')) {
      sharedStrings.push(els(si, 't').map((t) => t.textContent).join(''));
    }

    const stylesDoc = parse('xl/styles.xml');
    const styleBook = createStyleBook(stylesDoc);

    const sheetsEl = el1(wbDoc, 'sheets');
    const sheetNodes = sheetsEl ? kids(sheetsEl).filter((x) => x.localName === 'sheet') : [...els(wbDoc, 'sheet')];
    let maxSheetId = 0;
    const existingSheets = sheetNodes.map((node, i) => {
      const sheetId = parseInt(node.getAttribute('sheetId') || String(i + 1), 10) || (i + 1);
      if (sheetId > maxSheetId) maxSheetId = sheetId;
      const rid = node.getAttributeNS(NS_R, 'id') || node.getAttribute('r:id');
      let target = relMap.get(rid) || `worksheets/sheet${i + 1}.xml`;
      let norm = target.replace(/^\//, '');
      if (norm.startsWith('xl/')) norm = norm.slice(3);
      return {
        node,
        name: node.getAttribute('name') || '',
        sheetId: String(sheetId),
        state: node.getAttribute('state') || 'visible',
        rid,
        path: 'xl/' + norm,
      };
    });

    const snapSheets = workbook.sheets || {};
    const snapEntries = Object.entries(snapSheets).map(([key, sh]) => ({ key, ...(sh || {}) }));
    const usedSnap = new Set();
    const deletedExisting = new Set();
    for (const s of snapEntries) {
      if (!s.deleted) continue;
      const ex = existingSheets.find((e) => String(s.key) === String(e.sheetId)
        || (s.sheetId != null && String(s.sheetId) === String(e.sheetId))
        || (s.name && s.name === e.name));
      if (ex) {
        deletedExisting.add(ex);
        usedSnap.add(s);
      }
    }
    const existingMatch = new Map();
    for (const ex of existingSheets) {
      if (deletedExisting.has(ex)) continue;
      let snap = snapEntries.find((s) => !s.deleted && !usedSnap.has(s)
        && (String(s.key) === String(ex.sheetId) || (s.sheetId != null && String(s.sheetId) === String(ex.sheetId))));
      if (!snap) {
        snap = snapEntries.find((s) => !s.deleted && !usedSnap.has(s) && s.name && s.name === ex.name);
      }
      if (snap) {
        usedSnap.add(snap);
        existingMatch.set(ex, snap);
      }
    }
    const newSheetEntries = snapEntries.filter((s) => !s.deleted && !usedSnap.has(s) && (s.new === true || s.name));

    const finalSheetCount = existingSheets.length - deletedExisting.size + newSheetEntries.length;
    if (finalSheetCount < 1) {
      report.ok = false;
      report.message = '至少保留一个工作表';
      return { bytes: null, report };
    }

    const allSheetNames = existingSheets.filter((e) => !deletedExisting.has(e)).map((e) => e.name);
    const uniqueSheetName = (raw, autoSuffix) => {
      let base = sanitizeSheetName(raw);
      if (!allSheetNames.some((n) => n.toLowerCase() === base.toLowerCase())) {
        allSheetNames.push(base);
        return base;
      }
      if (!autoSuffix) return null;
      for (let i = 2; i < 1000; i++) {
        const suffix = ` (${i})`;
        const candidate = base.slice(0, 31 - suffix.length) + suffix;
        if (!allSheetNames.some((n) => n.toLowerCase() === candidate.toLowerCase())) {
          allSheetNames.push(candidate);
          return candidate;
        }
      }
      return null;
    };

    let wbDirty = false;
    let relDirty = false;
    const ctState = { doc: null, dirty: false };
    const modifiedDocs = new Map();
    const newFileData = new Map();
    const deletedFiles = new Set();

    /* ---- 现有工作表：改名 / 单元格 / 合并区域 ---- */
    const maxRowBySheet = new Map();
    for (const ex of existingSheets) {
      if (deletedExisting.has(ex)) {
        report.sheets.push({ name: ex.name, sheetId: ex.sheetId, modified: 0, added: 0, deleted: 1, skipped: 0, deletedSheet: true });
        continue;
      }
      const snap = existingMatch.get(ex) || null;
      const st = {
        name: ex.name,
        sheetId: ex.sheetId,
        modified: 0,
        added: 0,
        deleted: 0,
        skipped: 0,
        renamed: false,
        mergesUpdated: false,
      };
      let sheetChanged = false;

      if (snap && snap.name && snap.name !== ex.name) {
        const wantedName = sanitizeSheetName(snap.name);
        const duplicate = allSheetNames.some((n) => n !== ex.name && n.toLowerCase() === wantedName.toLowerCase());
        if (wantedName && !duplicate && wantedName.length <= 31) {
          ex.node.setAttribute('name', wantedName);
          const oldName = ex.name;
          ex.name = wantedName;
          const idx = allSheetNames.indexOf(oldName);
          if (idx >= 0) allSheetNames[idx] = wantedName;
          st.name = wantedName;
          st.renamed = true;
          report.sheetsRenamed++;
          wbDirty = true;
        } else {
          st.skipped++;
          report.skipped.push({ sheet: ex.name, reason: '工作表名称无效或重复: ' + snap.name });
        }
      }

      if (snap) {
        const doc = parse(ex.path);
        if (doc) {
          if (snap.merges !== undefined) {
            if (applyMerges(doc, Array.isArray(snap.merges) ? snap.merges : [])) {
              st.mergesUpdated = true;
              report.mergesUpdated++;
              sheetChanged = true;
            }
          }
          let sheetData = el1(doc, 'sheetData');
          if (!sheetData) {
            sheetData = mk(doc, 'sheetData');
            const mergeEl = el1(doc, 'mergeCells');
            if (mergeEl && mergeEl.parentNode) mergeEl.parentNode.insertBefore(sheetData, mergeEl);
            else doc.documentElement.appendChild(sheetData);
          }

          // 合并区域内的空格子是占位用的，删了会破坏合并结构
          const mergedRanges = [];
          for (const mc of els(doc, 'mergeCell')) {
            const ref = mc.getAttribute('ref') || '';
            const [a, b] = ref.split(':');
            const A = refToRC(a), B = refToRC(b || a);
            if (A && B) mergedRanges.push({ r1: A.r, c1: A.c, r2: B.r, c2: B.c });
          }
          const inMerged = (r, c) => mergedRanges.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
          const cellData = snap.cellData || snap.data || {};
          const existing = new Map();

          for (const row of [...kids(sheetData)]) {
            if (row.localName !== 'row') continue;
            for (const c of kids(row)) {
              if (c.localName !== 'c') continue;
              const ref = c.getAttribute('r');
              if (ref) existing.set(ref, { c, row });
            }
          }

          const wanted = new Map();
          for (const [rStr, cols] of Object.entries(cellData)) {
            const r = parseInt(rStr, 10);
            if (!Number.isFinite(r)) continue;
            for (const [cStr, cell] of Object.entries(cols || {})) {
              const c = parseInt(cStr, 10);
              if (!Number.isFinite(c)) continue;
              if (!cell) continue;
              const v = cell.v;
              const f = cell.f;
              if ((v == null || v === '') && !f) continue;
              wanted.set(rcToRef(r, c), { cell, r, c });
            }
          }

          // 修改 / 新增
          for (const [ref, w] of wanted) {
            const old = existing.get(ref);
            const target = w.cell;
            const val = target.v;
            const formula = target.f || null;
            const style = target.s ?? target.style ?? null;

            if (old) {
              const prev = decodeCell(old.c, sharedStrings);
              const valProvided = val !== undefined && val !== null;
              const sameVal = valProvided ? (prev.v === val) : true;
              const sameF = (prev.f || null) === formula;
              const wantXf = style == null ? null : styleBook.resolve(style, prev.s);
              const sameStyle = wantXf == null || wantXf === prev.s;
              if (sameVal && sameF && sameStyle) continue;

              writeCell(doc, old.c, val, formula, styleBook, style, prev.s, !valProvided);
              if (wantXf != null) old.c.setAttribute('s', String(wantXf));
              st.modified++;
              if (formula) report.formulasTouched++;
              sheetChanged = true;
            } else {
              const rowEl = ensureRow(doc, sheetData, w.r);
              const cEl = mk(doc, 'c');
              cEl.setAttribute('r', ref);
              const baseXf = inheritXf(existing, ref, w.r, w.c);
              const xf = style != null ? styleBook.resolve(style, baseXf) : baseXf;
              cEl.setAttribute('s', String(xf));
              writeCell(doc, cEl, val, formula, styleBook, style, baseXf, true);
              insertCellInRow(rowEl, cEl, w.c);
              existing.set(ref, { c: cEl, row: rowEl });
              st.added++;
              if (formula) report.formulasTouched++;
              sheetChanged = true;
            }
          }

          // 删除：只认显式标记（cell === null 或 { deleted: true }）
          for (const [ref, old] of existing) {
            if (wanted.has(ref)) continue;
            const rc = refToRC(ref);
            if (!rc) continue;
            const rowData = cellData[rc.r];
            if (!rowData || !(rc.c in rowData)) continue;
            const cell = rowData[rc.c];
            const explicitDelete = cell === null || (cell && cell.deleted === true);
            if (!explicitDelete) continue;
            if (inMerged(rc.r, rc.c)) { st.skipped++; continue; }
            old.row.removeChild(old.c);
            if (!kids(old.row).length) old.row.parentNode.removeChild(old.row);
            existing.delete(ref);
            st.deleted++;
            sheetChanged = true;
          }

          if (st.modified || st.added || st.deleted || sheetChanged) {
            recomputeDimension(doc, sheetData);
            modifiedDocs.set(ex.path, doc);
          }
        }
      }
      report.sheets.push(st);
    }

    /* ---- 删除工作表 ---- */
    for (const ex of deletedExisting) {
      if (!ex.node.parentNode) continue;
      ex.node.parentNode.removeChild(ex.node);
      if (ex.rid) {
        for (const r of [...relDoc.getElementsByTagNameNS(NS_PR, 'Relationship')]) {
          if (r.getAttribute('Id') === ex.rid) {
            r.parentNode.removeChild(r);
            relDirty = true;
          }
        }
      }
      deletedFiles.add(ex.path);
      deletedFiles.add(relsPathOfPart(ex.path));
      ctRemoveOverride(ctState, files, dec, ex.path);
      report.sheetsDeleted++;
      wbDirty = true;
    }

    /* ---- 新增工作表 ---- */
    let maxSheetFileNum = 0;
    for (const name of Object.keys(files)) {
      const m = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(name);
      if (m) maxSheetFileNum = Math.max(maxSheetFileNum, Number(m[1]));
    }
    const CT_WORKSHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
    for (const s of newSheetEntries) {
      const name = uniqueSheetName(s.name || 'Sheet', true);
      if (!name) continue;
      maxSheetId += 1;
      maxSheetFileNum += 1;
      const sheetPath = `xl/worksheets/sheet${maxSheetFileNum}.xml`;
      const sheetId = String(maxSheetId);
      let maxRid = 0;
      for (const r of [...relDoc.getElementsByTagNameNS(NS_PR, 'Relationship')]) {
        const m = /^rId(\d+)$/.exec(r.getAttribute('Id') || '');
        if (m) maxRid = Math.max(maxRid, Number(m[1]));
      }
      const rid = `rId${maxRid + 1}`;

      const sheetDoc = buildWorksheetDoc(s, styleBook, report);
      newFileData.set(sheetPath, enc.encode(new XMLSerializer().serializeToString(sheetDoc)));

      if (!sheetsEl) {
        const created = mk(wbDoc, 'sheets');
        const firstSheet = el1(wbDoc, 'sheets');
        if (firstSheet) firstSheet.parentNode.insertBefore(created, firstSheet);
        else wbDoc.documentElement.appendChild(created);
      }
      const sheetsContainer = el1(wbDoc, 'sheets') || sheetsEl;
      const frag = new DOMParser().parseFromString(
        `<sheet xmlns="${NS}" xmlns:r="${NS_R}" name="${escXml(name)}" sheetId="${sheetId}" state="${escXml(s.state || 'visible')}" r:id="${rid}"/>`,
        'application/xml'
      );
      sheetsContainer.appendChild(wbDoc.importNode(frag.documentElement, true));

      const relFrag = new DOMParser().parseFromString(
        `<Relationship xmlns="${NS_PR}" Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${maxSheetFileNum}.xml"/>`,
        'application/xml'
      );
      relDoc.documentElement.appendChild(relDoc.importNode(relFrag.documentElement, true));

      ctAddOverride(ctState, files, dec, sheetPath, CT_WORKSHEET);
      report.sheets.push({ name, sheetId, modified: 0, added: 1, deleted: 0, skipped: 0, newSheet: true });
      report.sheetsAdded++;
      wbDirty = true;
      relDirty = true;
    }

    /* ---- workbook（重算标记 / 名称 / 表列表）---- */
    if (report.formulasTouched) {
      let calcPr = el1(wbDoc, 'calcPr');
      if (!calcPr) {
        calcPr = wbDoc.createElementNS(NS, 'calcPr');
        const before = el1(wbDoc, 'definedNames');
        if (before && before.parentNode) before.parentNode.insertBefore(calcPr, before.nextSibling);
        else wbDoc.documentElement.appendChild(calcPr);
      }
      calcPr.setAttribute('fullCalcOnLoad', '1');
      wbDirty = true;
    }
    if (deletedExisting.size) {
      const views = [...els(wbDoc, 'workbookView')];
      for (const v of views) {
        const active = parseInt(v.getAttribute('activeTab') || '0', 10);
        if (Number.isFinite(active) && active >= finalSheetCount) v.setAttribute('activeTab', '0');
      }
    }

    report.stylesAdded = styleBook.added;
    report.numFmtsAdded = styleBook.numFmtsAdded;

    const changedPartsMap = new Map();
    if (wbDirty) {
      changedPartsMap.set('xl/workbook.xml', enc.encode(new XMLSerializer().serializeToString(wbDoc)));
      markChangedPart('xl/workbook.xml');
    }
    if (relDirty) {
      changedPartsMap.set(wbRelsPath, enc.encode(new XMLSerializer().serializeToString(relDoc)));
      markChangedPart(wbRelsPath);
    }
    if (ctState.dirty && ctState.doc) {
      changedPartsMap.set('[Content_Types].xml', enc.encode(new XMLSerializer().serializeToString(ctState.doc)));
      markChangedPart('[Content_Types].xml');
    }
    if (stylesDoc && (styleBook.added > 0 || styleBook.numFmtsAdded > 0)) {
      changedPartsMap.set('xl/styles.xml', enc.encode(new XMLSerializer().serializeToString(stylesDoc)));
      markChangedPart('xl/styles.xml');
    }
    for (const [path, doc] of modifiedDocs) {
      changedPartsMap.set(path, enc.encode(new XMLSerializer().serializeToString(doc)));
      markChangedPart(path);
    }
    for (const [path, data] of newFileData) {
      changedPartsMap.set(path, data);
      markChangedPart(path);
    }

    if (!changedPartsMap.size) {
      report.message = '无变化';
      return { bytes: null, report };
    }

    const out = [];
    const emitted = new Set();
    for (const name of Object.keys(files)) {
      if (deletedFiles.has(name)) continue;
      emitted.add(name);
      out.push({ name, data: changedPartsMap.has(name) ? changedPartsMap.get(name) : files[name] });
    }
    for (const [name, data] of changedPartsMap) {
      if (emitted.has(name)) continue;
      out.push({ name, data });
    }

    const bytes = await Zip.write(out);
    const summary = report.sheets
      .filter((s) => s.modified || s.added || s.deleted || s.renamed || s.mergesUpdated)
      .map((s) => {
        const parts = [];
        if (s.renamed) parts.push('改名');
        if (s.modified || s.added || s.deleted) parts.push(`改 ${s.modified} 增 ${s.added} 删 ${s.deleted}`);
        if (s.mergesUpdated) parts.push('合并区已更新');
        return `${s.name}: ${parts.join(' ')}`;
      })
      .join('；');
    report.message = summary || '无变化';
    return { bytes, report };
  }

  /* ---------- 单元格写入 ---------- */
  function writeCell(doc, cEl, val, formula, styleBook, style, baseXf, keepCached) {
    const oldV = el1(cEl, 'v');
    // 清掉原有内容节点，保留属性
    for (const c of [...cEl.children]) cEl.removeChild(c);
    cEl.removeAttribute('t');
    cEl.removeAttribute('cm');
    cEl.removeAttribute('vm');

    const isNum = typeof val === 'number' && Number.isFinite(val);
    const isBool = typeof val === 'boolean';

    if (formula) {
      const fEl = mk(doc, 'f');
      fEl.textContent = String(formula).replace(/^=/, '');
      cEl.appendChild(fEl);
      if (typeof val === 'string' && val !== '') {
        cEl.setAttribute('t', 'str');
        const v = mk(doc, 'v'); v.textContent = val; cEl.appendChild(v);
      } else if (isNum) {
        const v = mk(doc, 'v'); v.textContent = String(val); cEl.appendChild(v);
      }
      // 没传值就把原缓存值放回去，避免 Excel 未重算前显示空白
      else if (keepCached && oldV) {
        cEl.appendChild(oldV.cloneNode(true));
      }
      return;
    }

    if (isBool) {
      cEl.setAttribute('t', 'b');
      const v = mk(doc, 'v'); v.textContent = val ? '1' : '0'; cEl.appendChild(v);
      return;
    }
    if (isNum) {
      const v = mk(doc, 'v'); v.textContent = String(val); cEl.appendChild(v);
      return;
    }
    // 字符串：一律 inlineStr，绝不碰 sharedStrings
    cEl.setAttribute('t', 'inlineStr');
    const is = mk(doc, 'is');
    is.appendChild(mkT(doc, val == null ? '' : String(val)));
    cEl.appendChild(is);
  }

  /* ---------- 行与单元格定位 ---------- */
  function ensureRow(doc, sheetData, r) {
    const rows = [...kids(sheetData)].filter((x) => x.localName === 'row');
    for (const row of rows) {
      if (parseInt(row.getAttribute('r'), 10) === r) return row;
    }
    const row = mk(doc, 'row');
    row.setAttribute('r', String(r));
    // 按 r 升序插入
    let ref = null;
    for (const x of rows) {
      if (parseInt(x.getAttribute('r'), 10) > r) { ref = x; break; }
    }
    if (ref) sheetData.insertBefore(row, ref);
    else sheetData.appendChild(row);
    return row;
  }

  function insertCellInRow(row, cEl, colNum) {
    let ref = null;
    for (const x of kids(row)) {
      if (x.localName !== 'c') continue;
      const rc = refToRC(x.getAttribute('r') || '');
      if (rc && rc.c > colNum) { ref = x; break; }
    }
    if (ref) row.insertBefore(cEl, ref);
    else row.appendChild(cEl);
  }

  function inheritXf(existing, ref, r, c) {
    // 同列上方最近一个有样式的单元格
    for (let rr = r - 1; rr >= 1 && rr > r - 200; rr--) {
      const up = existing.get(rcToRef(rr, c));
      if (up) {
        const s = up.c.getAttribute('s');
        if (s) return parseInt(s, 10);
      }
    }
    // 同行左侧
    for (let cc = c - 1; cc >= 1 && cc > c - 50; cc--) {
      const left = existing.get(rcToRef(r, cc));
      if (left) {
        const s = left.c.getAttribute('s');
        if (s) return parseInt(s, 10);
      }
    }
    return 0;
  }

  function recomputeDimension(doc, sheetData) {
    let minR = Infinity, minC = Infinity, maxR = 0, maxC = 0;
    for (const row of kids(sheetData)) {
      if (row.localName !== 'row') continue;
      for (const c of kids(row)) {
        if (c.localName !== 'c') continue;
        const rc = refToRC(c.getAttribute('r') || '');
        if (!rc) continue;
        if (rc.r < minR) minR = rc.r;
        if (rc.c < minC) minC = rc.c;
        if (rc.r > maxR) maxR = rc.r;
        if (rc.c > maxC) maxC = rc.c;
      }
    }
    let dim = el1(doc, 'dimension');
    if (!Number.isFinite(minR)) {
      if (dim) dim.setAttribute('ref', 'A1');
      return;
    }
    if (!dim) {
      dim = mk(doc, 'dimension');
      doc.documentElement.insertBefore(dim, sheetData);
    }
    dim.setAttribute('ref', minR === maxR && minC === maxC
      ? rcToRef(minR, minC)
      : `${rcToRef(minR, minC)}:${rcToRef(maxR, maxC)}`);
  }

  /* ================= 从零建 xlsx（新建文档用） ================= */
  async function buildXlsx(workbook) {
    const Zip = getZip();
    const enc = new TextEncoder();
    const sheets = Object.values(workbook.sheets || {});
    if (!sheets.length) throw new Error('至少需要一个工作表');

    const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    const parts = [];

    const sheetEntries = [];
    const relEntries = [];
    sheets.forEach((sh, i) => {
      const name = sh.name || `Sheet${i + 1}`;
      const cellData = sh.cellData || {};
      const rows = [];
      const rowKeys = Object.keys(cellData).map(Number).filter(Number.isFinite).sort((a, b) => a - b);
      for (const r of rowKeys) {
        const cells = [];
        const cols = Object.keys(cellData[r] || {}).map(Number).filter(Number.isFinite).sort((a, b) => a - b);
        for (const c of cols) {
          const cell = cellData[r][c];
          if (!cell || ((cell.v == null || cell.v === '') && !cell.f)) continue;
          const ref = rcToRef(r, c);
          if (cell.f) {
            cells.push(`<c r="${ref}"><f>${esc(String(cell.f).replace(/^=/, ''))}</f></c>`);
          } else if (typeof cell.v === 'number') {
            cells.push(`<c r="${ref}"><v>${cell.v}</v></c>`);
          } else if (typeof cell.v === 'boolean') {
            cells.push(`<c r="${ref}" t="b"><v>${cell.v ? 1 : 0}</v></c>`);
          } else {
            cells.push(`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(cell.v)}</t></is></c>`);
          }
        }
        if (cells.length) rows.push(`<row r="${r}">${cells.join('')}</row>`);
      }
      const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS}" xmlns:r="${NS_R}"><sheetData>${rows.join('')}</sheetData></worksheet>`;
      parts.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: enc.encode(xml) });
      sheetEntries.push(`<sheet name="${esc(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`);
      relEntries.push(`<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`);
    });

    const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
    parts.push({
      name: '[Content_Types].xml', data: enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>
${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.worksheet+xml"/>`).join('')}
<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>
</Types>`),
    });

    parts.push({
      name: '_rels/.rels', data: enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PR}">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`),
    });

    parts.push({
      name: 'xl/workbook.xml', data: enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${NS}" xmlns:r="${NS_R}"><sheets>${sheetEntries.join('')}</sheets><calcPr fullCalcOnLoad="1"/></workbook>`),
    });

    parts.push({
      name: 'xl/_rels/workbook.xml.rels', data: enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_PR}">${relEntries.join('')}
<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`),
    });

    parts.push({
      name: 'xl/styles.xml', data: enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS}">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`),
    });

    return await Zip.write(parts);
  }

  const api = { readXlsx, patchXlsx, buildXlsx, colToNum, numToCol, refToRC, rcToRef };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (typeof globalThis !== 'undefined') globalThis.MiniXlsx = api;
})();