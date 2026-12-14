/**
 * core.js — docx 双向交换内核（零依赖）
 *
 * 提供：
 *   Zip.read(uint8)      -> {name: uint8}
 *   Zip.write(entries)   -> uint8
 *   Docx.export(rootEl)  -> {bytes, warnings}
 *   Docx.import(bytes)   -> {html, warnings}
 *
 * 同时跑在浏览器与 Node(jsdom) 下：
 *   - 浏览器：直接用全局 DOMParser / XMLSerializer
 *   - Node：调用方在使用前把 jsdom 的 DOMParser 挂到 globalThis
 */

/* ============================================================
 * 1. CRC32
 * ============================================================ */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/* ============================================================
 * 2. ZIP 读写（走原生 CompressionStream / DecompressionStream）
 * ============================================================ */
async function inflateRaw(bytes) {
  const ds = new DecompressionStream('deflate-raw');
  const stream = new Blob([bytes]).stream().pipeThrough(ds);
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

async function deflateRaw(bytes) {
  const cs = new CompressionStream('deflate-raw');
  const stream = new Blob([bytes]).stream().pipeThrough(cs);
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

const Zip = {
  /** 解析 zip 包，返回 { 文件名: Uint8Array } */
  async read(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    // 从尾部找 EOCD（0x06054b50）
    let eocd = -1;
    const floor = Math.max(0, u8.length - 65557);
    for (let i = u8.length - 22; i >= floor; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('不是有效的 zip/docx 文件（找不到目录结束记录）');

    const count = dv.getUint16(eocd + 10, true);
    let off = dv.getUint32(eocd + 16, true);
    const out = {};
    const dec = new TextDecoder('utf-8');

    for (let i = 0; i < count; i++) {
      if (dv.getUint32(off, true) !== 0x02014b50) break;
      const method = dv.getUint16(off + 10, true);
      const csize = dv.getUint32(off + 20, true);
      const nameLen = dv.getUint16(off + 28, true);
      const extraLen = dv.getUint16(off + 30, true);
      const commentLen = dv.getUint16(off + 32, true);
      const lho = dv.getUint32(off + 42, true);
      const name = dec.decode(u8.subarray(off + 46, off + 46 + nameLen));

      const lnameLen = dv.getUint16(lho + 26, true);
      const lextraLen = dv.getUint16(lho + 28, true);
      const dataStart = lho + 30 + lnameLen + lextraLen;
      const raw = u8.subarray(dataStart, dataStart + csize);

      out[name] = method === 0 ? raw : await inflateRaw(raw);
      off += 46 + nameLen + extraLen + commentLen;
    }
    return out;
  },

  /** entries: [{name, data:Uint8Array}] -> Uint8Array */
  async write(entries) {
    const enc = new TextEncoder();
    const parts = [];
    const central = [];
    let offset = 0;

    for (const f of entries) {
      const nameBytes = enc.encode(f.name);
      const crc = crc32(f.data);

      let method = 8;
      let comp;
      try {
        comp = await deflateRaw(f.data);
        // 压缩没收益就存储
        if (comp.length >= f.data.length) { method = 0; comp = f.data; }
      } catch {
        method = 0;
        comp = f.data;
      }

      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true);
      ldv.setUint16(4, 20, true);
      ldv.setUint16(6, 0x0800, true);       // flag: UTF-8 文件名
      ldv.setUint16(8, method, true);
      ldv.setUint16(10, 0, true);
      ldv.setUint16(12, 0x21, true);        // 2020-01-01 之类的固定时间戳
      ldv.setUint32(14, crc, true);
      ldv.setUint32(18, comp.length, true);
      ldv.setUint32(22, f.data.length, true);
      ldv.setUint16(26, nameBytes.length, true);
      ldv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      parts.push(lh, comp);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true);
      cdv.setUint16(10, method, true);
      cdv.setUint16(12, 0, true);
      cdv.setUint16(14, 0x21, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, comp.length, true);
      cdv.setUint32(24, f.data.length, true);
      cdv.setUint16(28, nameBytes.length, true);
      cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      central.push(ch);

      offset += lh.length + comp.length;
    }

    const centralSize = central.reduce((a, b) => a + b.length, 0);
    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true);
    edv.setUint16(8, entries.length, true);
    edv.setUint16(10, entries.length, true);
    edv.setUint32(12, centralSize, true);
    edv.setUint32(16, offset, true);

    const all = [...parts, ...central, eocd];
    const total = all.reduce((a, b) => a + b.length, 0);
    const out = new Uint8Array(total);
    let p = 0;
    for (const c of all) { out.set(c, p); p += c.length; }
    return out;
  },
};

/* ============================================================
 * 3. 命名空间与 XML 小工具
 * ============================================================ */
const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const esc = (s) =>
  String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

/** 取直接子元素中 localName 匹配的第一个 */
function child(el, name) {
  if (!el) return null;
  for (const c of el.children) if (c.localName === name) return c;
  return null;
}

/** 取直接子元素全部 */
function kids(el, name) {
  const out = [];
  if (!el) return out;
  for (const c of el.children) if (c.localName === name) out.push(c);
  return out;
}

/** 取 w: 属性（不分命名空间前缀，按 localName 找） */
function wattr(el, name) {
  if (!el) return null;
  for (const a of el.attributes) if (a.localName === name) return a.value;
  return null;
}

/** 取 w:val */
const wval = (el) => wattr(el, 'val');

/* ============================================================
 * 4. 度量换算
 * ============================================================ */
const EMU_PER_PX = 9525;            // 96dpi
const TWIP_PER_PT = 20;             // 1pt = 20 twips
const PT_PER_HALFPOINT = 0.5;

/* ============================================================
 * 5. 导出：HTML DOM -> docx
 * ============================================================ */
const Docx = {};

Docx.export = async function exportDocx(root, opts = {}) {
  const warnings = [];
  const images = [];        // {rId, target, bytes, ext}
  const hyperlinks = [];    // {rId, url}
  let rIdCursor = 10;
  let imgSeq = 0;
  let docPrId = 1;
  let bookmarkId = 100;

  const newRelId = () => `rId${rIdCursor++}`;

  /* ---- 先把所有图片的尺寸解析出来（异步） ---- */
  const imgMeta = new Map();
  for (const img of root.querySelectorAll('img')) {
    const src = img.getAttribute('src') || '';
    if (!src.startsWith('data:')) {
      warnings.push('跳过外链图片（未下载）：' + src.slice(0, 60));
      continue;
    }
    const m = /^data:image\/([a-zA-Z0-9+.-]+);base64,(.*)$/s.exec(src);
    if (!m) { warnings.push('无法识别的图片格式'); continue; }
    let ext = m[1].toLowerCase();
    if (ext === 'svg+xml') { warnings.push('跳过 SVG 图片（docx 需位图）'); continue; }
    if (ext === 'jpg') ext = 'jpeg';

    const bin = atob(m[2]);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);

    let w = 480, h = 360;
    const dw = parseFloat(img.getAttribute('width')) || 0;
    const dh = parseFloat(img.getAttribute('height')) || 0;
    if (dw && dh) { w = dw; h = dh; }
    else {
      try {
        const sz = await imageSize(src);
        if (sz) { w = sz.w; h = sz.h; }
      } catch { /* 保持默认 */ }
    }
    // 限制最大宽度 15cm ≈ 567pt
    const maxW = 560;
    if (w > maxW) { h = Math.round((h * maxW) / w); w = maxW; }

    imgMeta.set(img, { ext, bytes, w, h });
  }

  /* ---- 行内：把 DOM 节点翻成 w:r ---- */
  function runsOf(node, fmt) {
    let out = '';
    for (const n of node.childNodes) {
      if (n.nodeType === 3) {
        const t = n.nodeValue;
        if (!t) continue;
        // 文本里的换行折叠成空格（HTML 语义），保留 xml:space
        out += runEmit(t.replace(/\s+/g, ' '), fmt);
        continue;
      }
      if (n.nodeType !== 1) continue;
      const tag = n.tagName.toUpperCase();

      if (tag === 'BR') { out += runEmit(null, fmt, '<w:br/>'); continue; }

      if (tag === 'IMG') {
        const meta = imgMeta.get(n);
        if (!meta) continue;
        imgSeq += 1;
        const rel = newRelId();
        images.push({ rId: rel, target: `media/image${imgSeq}.${meta.ext}`, bytes: meta.bytes });
        out += drawingEmit(rel, meta, docPrId++);
        continue;
      }

      if (tag === 'A') {
        const href = n.getAttribute('href') || '';
        const rel = newRelId();
        hyperlinks.push({ rId: rel, url: href });
        out += `<w:hyperlink r:id="${rel}" w:history="1">` +
          `${runsOf(n, { ...fmt, link: true })}</w:hyperlink>`;
        continue;
      }

      const f = { ...fmt };
      if (tag === 'STRONG' || tag === 'B') f.b = true;
      if (tag === 'EM' || tag === 'I') f.i = true;
      if (tag === 'U') f.u = true;
      if (tag === 'S' || tag === 'DEL' || tag === 'STRIKE') f.strike = true;
      if (tag === 'SUP') f.vert = 'superscript';
      if (tag === 'SUB') f.vert = 'subscript';
      if (tag === 'CODE' || tag === 'TT') f.mono = true;

      if (n.style) {
        if (n.style.color) f.color = cssColorToHex(n.style.color);
        if (n.style.backgroundColor && n.style.backgroundColor !== 'transparent')
          f.shd = cssColorToHex(n.style.backgroundColor);
        if (n.style.fontSize) f.size = ptFromCss(n.style.fontSize);
        if (n.style.fontFamily) f.font = n.style.fontFamily.split(',')[0].replace(/["']/g, '').trim();
        if (n.style.fontWeight) {
          const fw = n.style.fontWeight;
          if (fw === 'bold' || parseInt(fw, 10) >= 600) f.b = true;
        }
        const st = n.style.textDecoration || '';
        if (st.includes('underline')) f.u = true;
        if (st.includes('line-through')) f.strike = true;
        if (st.includes('italic') || n.style.fontStyle === 'italic') f.i = true;
      }
      // 兼容旧式 <font>
      if (tag === 'FONT') {
        const c = n.getAttribute('color');
        if (c) f.color = cssColorToHex(c);
        const sz = n.getAttribute('size');
        if (sz) f.size = ({ 1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36 })[sz] || 12;
        const face = n.getAttribute('face');
        if (face) f.font = face;
      }

      out += runsOf(n, f);
    }
    return out;
  }

  function runEmit(text, fmt, raw = '') {
    let rPr = '';
    if (fmt.b) rPr += '<w:b/>';
    if (fmt.i) rPr += '<w:i/>';
    if (fmt.u) rPr += '<w:u w:val="single"/>';
    if (fmt.strike) rPr += '<w:strike/>';
    if (fmt.vert) rPr += `<w:vertAlign w:val="${fmt.vert}"/>`;
    if (fmt.link) rPr += '<w:rStyle w:val="Hyperlink"/>';
    if (fmt.color) rPr += `<w:color w:val="${fmt.color}"/>`;
    if (fmt.shd) rPr += `<w:shd w:val="clear" w:color="auto" w:fill="${fmt.shd}"/>`;
    if (fmt.size) rPr += `<w:sz w:val="${Math.round(fmt.size * 2)}"/><w:szCs w:val="${Math.round(fmt.size * 2)}"/>`;
    if (fmt.font) rPr += `<w:rFonts w:ascii="${esc(fmt.font)}" w:eastAsia="${esc(fmt.font)}" w:hAnsi="${esc(fmt.font)}"/>`;
    if (fmt.mono && !fmt.font) rPr += '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>';

    const rp = rPr ? `<w:rPr>${rPr}</w:rPr>` : '';
    if (raw) return `<w:r>${rp}${raw}</w:r>`;
    if (text === null || text === '') return '';
    return `<w:r>${rp}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
  }

  function drawingEmit(rel, meta, id) {
    const cx = Math.round(meta.w * EMU_PER_PX);
    const cy = Math.round(meta.h * EMU_PER_PX);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
      `<a:graphic><a:graphicData uri="${NS_PIC}"><pic:pic>` +
      `<pic:nvPicPr><pic:cNvPr id="${id}" name="image${id}.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  /* ---- 段落属性 ---- */
  function pPr(styleId, alignVal, indentTwips, firstLineTwips, numPrXml) {
    let x = '';
    if (styleId) x += `<w:pStyle w:val="${styleId}"/>`;
    if (numPrXml) x += numPrXml;
    if (indentTwips) x += `<w:ind w:left="${indentTwips}"${firstLineTwips ? ` w:firstLine="${firstLineTwips}"` : ''}/>`;
    else if (firstLineTwips) x += `<w:ind w:firstLine="${firstLineTwips}"/>`;
    if (alignVal) x += `<w:jc w:val="${alignVal}"/>`;
    // 段后距回收一点点，视觉上更接近 HTML
    x += '<w:spacing w:after="120" w:line="300" w:lineRule="auto"/>';
    return x ? `<w:pPr>${x}</w:pPr>` : '';
  }

  function alignOf(el) {
    const ta = el.style && el.style.textAlign;
    if (ta === 'center') return 'center';
    if (ta === 'right') return 'right';
    if (ta === 'justify') return 'both';
    return null;
  }

  function indentOf(el) {
    const ml = el.style && el.style.marginLeft;
    if (!ml) return 0;
    const px = parseFloat(ml);
    return isNaN(px) ? 0 : Math.round(px * 15); // 1px ≈ 15 twips(96dpi)
  }

  const HEADING_STYLE = { H1: 'Heading1', H2: 'Heading2', H3: 'Heading3', H4: 'Heading4', H5: 'Heading5', H6: 'Heading6' };

  /* ---- 块级遍历 ---- */
  function blockOf(el, ctx) {
    const tag = el.tagName.toUpperCase();

    if (tag === 'HR') {
      const isPageBreak = el.classList.contains('page-break');
      if (isPageBreak) {
        return `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
      }
      // 普通分隔线：用下边框段落模拟
      return `<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CCCCCC"/></w:pBdr></w:pPr></w:p>`;
    }

    if (tag === 'TABLE') return tableOf(el, ctx);

    if (tag === 'UL' || tag === 'OL') return listOf(el, ctx, 0);

    if (tag === 'PRE') {
      // 保留原始换行
      let inner = '';
      const raw = el.textContent.replace(/\r\n/g, '\n');
      raw.split('\n').forEach((line, i) => {
        if (i > 0) inner += '<w:r><w:br/></w:r>';
        if (line) inner += runEmit(line, { mono: true });
      });
      return `<w:p>${pPr('Code', null, 0)}${inner}</w:p>`;
    }

    if (tag === 'BLOCKQUOTE') {
      const styleId = 'Quote';
      return `<w:p>${pPr(styleId, null, tag === 'PRE' ? 0 : 567)}${runsOf(el, {})}</w:p>`;
    }

    if (HEADING_STYLE[tag]) {
      return `<w:p>${pPr(HEADING_STYLE[tag], alignOf(el), indentOf(el))}${runsOf(el, {})}</w:p>`;
    }

    if (tag === 'P' || tag === 'DIV' || tag === 'LI' || tag === 'FIGCAPTION' || !tag) {
      // div 里只包含块级子元素时，递归下去
      if (tag === 'DIV' && hasOnlyBlocks(el)) {
        return [...el.children].map((c) => blockOf(c, ctx)).join('');
      }
      const isEmpty = (el.textContent || '').trim() === '' && !el.querySelector('img,br,table');
      if (isEmpty) return `<w:p>${pPr(null, null, indentOf(el))}</w:p>`;
      return `<w:p>${pPr(null, alignOf(el), indentOf(el))}${runsOf(el, {})}</w:p>`;
    }

    // 兜底：当段落处理
    return `<w:p>${pPr(null, null, 0)}${runsOf(el, {})}</w:p>`;
  }

  function hasOnlyBlocks(el) {
    for (const c of el.childNodes) {
      if (c.nodeType === 3 && c.nodeValue.trim()) return false;
      if (c.nodeType === 1 && !/^(P|DIV|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|PRE|HR|SECTION|ARTICLE)$/.test(c.tagName)) return false;
    }
    return true;
  }

  function listOf(listEl, ctx, depth) {
    const ordered = listEl.tagName.toUpperCase() === 'OL';
    const numId = ordered ? 2 : 1;
    let out = '';
    for (const li of listEl.children) {
      if (li.tagName.toUpperCase() !== 'LI') continue;
      const numPrXml = `<w:numPr><w:ilvl w:val="${Math.min(depth, 2)}"/><w:numId w:val="${numId}"/></w:numPr>`;
      // li 里可能有嵌套列表，先取出纯内容
      const nested = [...li.children].filter((c) => /^(UL|OL)$/.test(c.tagName));
      for (const n of nested) n.dataset.__skip = '1';

      const clone = li.cloneNode(true);
      const inlineOnly = withoutNestedLists(clone);
      out += `<w:p>${pPr('ListParagraph', null, 0, 0, numPrXml)}${runsOf(inlineOnly, {})}</w:p>`;

      for (const n of nested) out += listOf(n, ctx, depth + 1);
    }
    return out;
  }

  function withoutNestedLists(li) {
    for (const n of [...li.children]) {
      if (/^(UL|OL)$/.test(n.tagName)) li.removeChild(n);
    }
    return li;
  }

  function tableOf(tbl, ctx) {
    const rows = [...tbl.rows];
    if (!rows.length) return '';

    // 建立占用网格，正确处理 rowSpan / colSpan
    const grid = [];
    for (let r = 0; r < rows.length; r++) {
      grid[r] = grid[r] || [];
      let c = 0;
      for (const td of rows[r].cells) {
        while (grid[r][c]) c++;
        const cs = Math.max(1, td.colSpan || 1);
        const rs = Math.max(1, td.rowSpan || 1);
        grid[r][c] = { td, origin: true };
        for (let j = 1; j < cs; j++) grid[r][c + j] = { td, span: true };
        for (let i = 1; i < rs; i++) {
          grid[r + i] = grid[r + i] || [];
          grid[r + i][c] = { td, vcont: true, origin: true };
          for (let j = 1; j < cs; j++) grid[r + i][c + j] = { td, vcont: true, span: true };
        }
        c += cs;
      }
    }

    const colCount = Math.max(...grid.map((row) => row.length));
    const gridCols = Array.from({ length: colCount }, () => '<w:gridCol w:w="4536"/>').join('');

    let x = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/>` +
      `<w:tblBorders>` +
      `<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
      `<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
      `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
      `<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
      `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
      `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
      `</w:tblBorders></w:tblPr><w:tblGrid>${gridCols}</w:tblGrid>`;

    for (let r = 0; r < grid.length; r++) {
      const row = grid[r];
      if (!row || !row.length) continue;
      x += '<w:tr>';
      for (let c = 0; c < colCount; c++) {
        const cell = row[c];
        if (!cell) { x += '<w:tc><w:tcPr/>' + '<w:p/></w:tc>'; continue; }
        // 同一行里 colspan 的后续格子跳过（由 gridSpan 覆盖）
        if (cell.span && !cell.vcont) continue;

        const td = cell.td;
        const cs = Math.max(1, td.colSpan || 1);
        const rs = Math.max(1, td.rowSpan || 1);
        const isHeader = td.tagName === 'TH';

        let tcPr = '<w:tcW w:w="0" w:type="auto"/>';
        if (cs > 1) tcPr += `<w:gridSpan w:val="${cs}"/>`;
        if (cell.vcont && !cell.span) tcPr += '<w:vMerge/>';
        else if (rs > 1) tcPr += '<w:vMerge w:val="restart"/>';
        if (isHeader) tcPr += '<w:shd w:val="clear" w:color="auto" w:fill="F3F5F7"/>';

        x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>`;

        if (cell.vcont) {
          x += '<w:p/>';
        } else {
          const content = td.innerHTML.trim();
          if (/<(p|div|ul|ol|table)/i.test(content)) {
            let emitted = false;
            for (const ch of td.children) {
              if (/^(P|DIV|UL|OL|TABLE)$/.test(ch.tagName)) { x += blockOf(ch, ctx); emitted = true; }
            }
            if (!emitted) x += `<w:p>${pPr(null, null, 0)}${runsOf(td, { b: isHeader })}</w:p>`;
          } else {
            x += `<w:p>${pPr(null, null, 0)}${runsOf(td, { b: isHeader })}</w:p>`;
          }
        }
        x += '</w:tc>';
      }
      x += '</w:tr>';
    }
    x += '</w:tbl>';
    x += '<w:p/>';
    return x;
  }

  /* ---- 遍历文档根 ---- */
  let body = '';
  const ctx = {};
  for (const childEl of root.children) body += blockOf(childEl, ctx);
  if (!body.trim()) body = '<w:p/>';

  /* ---- 组装各个 part ---- */
  const enc = new TextEncoder();
  const files = [];

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="jpeg" ContentType="image/jpeg"/>
<Default Extension="gif" ContentType="image/gif"/>
<Default Extension="bmp" ContentType="image/bmp"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;

  let docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`;
  for (const im of images) {
    docRels += `<Relationship Id="${im.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${im.target}"/>`;
  }
  for (const hl of hyperlinks) {
    const safe = esc(hl.url);
    docRels += `<Relationship Id="${hl.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${safe}" TargetMode="External"/>`;
  }
  docRels += '</Relationships>';

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}">
<w:body>
${body}
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>
</w:body></w:document>`;

  const stylesXml = buildStylesXml();
  const numberingXml = buildNumberingXml();
  const settingsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="${NS_W}"><w:defaultTabStop w:val="420"/><w:characterSpacingControl w:val="doNotCompress"/></w:settings>`;

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>${esc(opts.title || '')}</dc:title>
<dc:creator>${esc(opts.author || '')}</dc:creator>
</cp:coreProperties>`;

  const appXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>MiniDoc</Application></Properties>`;

  files.push({ name: '[Content_Types].xml', data: enc.encode(contentTypes) });
  files.push({ name: '_rels/.rels', data: enc.encode(rootRels) });
  files.push({ name: 'docProps/core.xml', data: enc.encode(coreXml) });
  files.push({ name: 'docProps/app.xml', data: enc.encode(appXml) });
  files.push({ name: 'word/document.xml', data: enc.encode(documentXml) });
  files.push({ name: 'word/_rels/document.xml.rels', data: enc.encode(docRels) });
  files.push({ name: 'word/styles.xml', data: enc.encode(stylesXml) });
  files.push({ name: 'word/numbering.xml', data: enc.encode(numberingXml) });
  files.push({ name: 'word/settings.xml', data: enc.encode(settingsXml) });
  for (const im of images) files.push({ name: 'word/' + im.target, data: im.bytes });

  const bytes = await Zip.write(files);
  return { bytes, warnings, stats: { images: images.length, links: hyperlinks.length } };
};

/* ---- 样式表 ---- */
function buildStylesXml() {
  const heading = (n, sz, color, before) => `
<w:style w:type="paragraph" w:styleId="Heading${n}">
  <w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
  <w:qFormat/><w:pPr><w:keepNext/><w:keepLines/>
    <w:spacing w:before="${before}" w:after="${Math.round(before / 2)}" w:line="272" w:lineRule="auto"/>
    <w:outlineLvl w:val="${n - 1}"/>
  </w:pPr>
  <w:rPr><w:b/><w:bCs/><w:color w:val="${color}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr>
</w:style>`;

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${NS_W}">
<w:docDefaults>
  <w:rPrDefault><w:rPr>
    <w:rFonts w:ascii="Calibri" w:eastAsia="宋体" w:hAnsi="Calibri" w:cs="Calibri"/>
    <w:sz w:val="22"/><w:szCs w:val="22"/>
    <w:lang w:val="en-US" w:eastAsia="zh-CN"/>
  </w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr>
    <w:spacing w:after="120" w:line="300" w:lineRule="auto"/>
  </w:pPr></w:pPrDefault>
</w:docDefaults>

<w:style w:type="paragraph" w:default="1" w:styleId="Normal">
  <w:name w:val="Normal"/><w:qFormat/>
</w:style>
${heading(1, 40, '1A1A1A', 360)}
${heading(2, 32, '1A1A1A', 320)}
${heading(3, 28, '1A1A1A', 280)}
${heading(4, 24, '1A1A1A', 240)}
${heading(5, 22, '1A1A1A', 220)}
${heading(6, 22, '444444', 200)}

<w:style w:type="paragraph" w:styleId="ListParagraph">
  <w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/>
  <w:pPr><w:spacing w:after="60"/></w:pPr>
</w:style>

<w:style w:type="paragraph" w:styleId="Quote">
  <w:name w:val="Quote"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:ind w:left="567"/><w:spacing w:before="120" w:after="120"/></w:pPr>
  <w:rPr><w:i/><w:color w:val="555555"/></w:rPr>
</w:style>

<w:style w:type="paragraph" w:styleId="Code">
  <w:name w:val="Code Block"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F5F5F5"/><w:spacing w:after="0"/></w:pPr>
  <w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="20"/></w:rPr>
</w:style>

<w:style w:type="character" w:styleId="Hyperlink">
  <w:name w:val="Hyperlink"/>
  <w:rPr><w:color w:val="1155CC"/><w:u w:val="single"/></w:rPr>
</w:style>

<w:style w:type="table" w:styleId="TableGrid">
  <w:name w:val="Table Grid"/>
  <w:tblPr><w:tblBorders>
    <w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
    <w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
    <w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
    <w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
    <w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
    <w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
  </w:tblBorders></w:tblPr>
</w:style>
</w:styles>`;
}

/* ---- 编号定义：1=无序，2=有序，各三层 ---- */
function buildNumberingXml() {
  const lvl = (i, fmt, text, font) => `
  <w:lvl w:ilvl="${i}">
    <w:start w:val="1"/><w:numFmt w:val="${fmt}"/>
    <w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>
    <w:pPr><w:ind w:left="${420 + i * 420}" w:hanging="420"/></w:pPr>
    ${font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr>` : ''}
  </w:lvl>`;

  const bulletAbs = `
<w:abstractNum w:abstractNumId="0">
  <w:multiLevelType w:val="hybridMultilevel"/>
  ${lvl(0, 'bullet', '\u2022', 'Symbol')}
  ${lvl(1, 'bullet', '\u25CB', 'Courier New')}
  ${lvl(2, 'bullet', '\u25AA', 'Courier New')}
</w:abstractNum>`;

  const decimalAbs = `
<w:abstractNum w:abstractNumId="1">
  <w:multiLevelType w:val="hybridMultilevel"/>
  ${lvl(0, 'decimal', '%1.', null)}
  ${lvl(1, 'lowerLetter', '%2)', null)}
  ${lvl(2, 'lowerRoman', '%3.', null)}
</w:abstractNum>`;

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="${NS_W}">
${bulletAbs}
${decimalAbs}
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`;
}

/* ============================================================
 * 6. 导入：docx -> HTML
 * ============================================================ */
Docx.import = async function importDocx(u8) {
  const warnings = [];
  const files = await Zip.read(u8);
  const dec = new TextDecoder('utf-8');
  const parse = (name) =>
    files[name] ? new DOMParser().parseFromString(dec.decode(files[name]), 'application/xml') : null;

  const docPart = parse('word/document.xml');
  if (!docPart) throw new Error('docx 缺少 word/document.xml，文件可能已损坏');

  /* ---- 关系表：rId -> target ---- */
  const rels = {};
  const relsPart = parse('word/_rels/document.xml.rels');
  if (relsPart) {
    for (const rel of relsPart.getElementsByTagNameNS('*', 'Relationship')) {
      rels[rel.getAttribute('Id')] = rel.getAttribute('Target');
    }
  }

  /* ---- 样式表：styleId -> {name, basedOn} ---- */
  const styles = {};
  const stylesPart = parse('word/styles.xml');
  if (stylesPart) {
    for (const st of stylesPart.getElementsByTagNameNS(NS_W, 'style')) {
      const id = wattr(st, 'styleId');
      const nm = child(st, 'name');
      styles[id] = {
        name: nm ? wval(nm) : id,
        basedOn: wval(child(st, 'basedOn')),
      };
    }
  }

  /* ---- 编号：numId -> numFmt(第0层) ---- */
  const numFmtOf = {};
  const numberingPart = parse('word/numbering.xml');
  if (numberingPart) {
    const absMap = {};
    for (const a of numberingPart.getElementsByTagNameNS(NS_W, 'abstractNum')) {
      const id = wattr(a, 'abstractNumId');
      const lvls = {};
      for (const l of kids(a, 'lvl')) {
        const ilvl = wattr(l, 'ilvl');
        lvls[ilvl] = wval(child(l, 'numFmt'));
      }
      absMap[id] = lvls;
    }
    for (const n of numberingPart.getElementsByTagNameNS(NS_W, 'num')) {
      const nid = wattr(n, 'numId');
      const aid = wval(child(n, 'abstractNumId'));
      numFmtOf[nid] = absMap[aid] || {};
    }
  }

  /* ---- 图片 ==== */
  const mediaCache = {};
  function mediaDataUrl(target) {
    if (!target) return null;
    const norm = target.replace(/^\/?word\//, '').replace(/^\.\//, '');
    const key = 'word/' + norm;
    if (mediaCache[key] !== undefined) return mediaCache[key];
    const buf = files[key] || files[norm];
    if (!buf) { mediaCache[key] = null; return null; }
    const ext = (norm.split('.').pop() || 'png').toLowerCase();
    const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' }[ext] || 'image/png';
    let bin = '';
    const CH = 0x8000;
    for (let i = 0; i < buf.length; i += CH) {
      bin += String.fromCharCode.apply(null, buf.subarray(i, i + CH));
    }
    const url = `data:${mime};base64,${btoa(bin)}`;
    mediaCache[key] = url;
    return url;
  }

  /* ---- 行内解析 ---- */
  function inlineOf(node, fmt) {
    let out = '';
    for (const n of node.children) {
      const nm = n.localName;

      if (nm === 'r') {
        out += runOf(n, fmt);
      } else if (nm === 'hyperlink') {
        const rid = wattr(n, 'id');
        const target = rid ? rels[rid] : wattr(n, 'anchor') ? '#' + wattr(n, 'anchor') : null;
        const inner = inlineOf(n, { ...fmt, link: true });
        out += target ? `<a href="${esc(target)}">${inner}</a>` : inner;
      } else if (nm === 'ins' || nm === 'smartTag' || nm === 'sdtContent' || nm === 'sdt') {
        out += inlineOf(n, fmt);
      } else if (nm === 'del') {
        out += `<s>${inlineOf(n, fmt)}</s>`;
      }
      // bookmarkStart / proofErr / commentRangeStart 等忽略
    }
    return out;
  }

  function runOf(r, fmt) {
    let out = '';
    const rPr = child(r, 'rPr');
    const f = { ...fmt };

    if (rPr) {
      if (child(rPr, 'b') && wval(child(rPr, 'b')) !== '0') f.b = true;
      if (child(rPr, 'i') && wval(child(rPr, 'i')) !== '0') f.i = true;
      const u = child(rPr, 'u');
      if (u && wval(u) !== 'none') f.u = true;
      if (child(rPr, 'strike') || child(rPr, 'dstrike')) f.strike = true;
      const col = child(rPr, 'color');
      if (col) {
        const v = wval(col);
        if (v && v !== 'auto') f.color = '#' + v.replace('#', '');
      }
      const sz = child(rPr, 'sz');
      if (sz) {
        const half = parseInt(wval(sz), 10);
        if (!isNaN(half)) f.size = half * 0.5;
      }
      const shd = child(rPr, 'shd');
      if (shd) {
        const fill = wattr(shd, 'fill');
        if (fill && fill !== 'auto') f.shd = '#' + fill;
      }
      const hl = child(rPr, 'highlight');
      if (hl) {
        const map = { yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', red: '#FF0000', blue: '#0000FF' };
        if (map[wval(hl)]) f.shd = map[wval(hl)];
      }
      const rf = child(rPr, 'rFonts');
      if (rf) {
        const face = wattr(rf, 'ascii') || wattr(rf, 'eastAsia');
        if (face && !/^(Calibri|Times New Roman|宋体|Arial)$/i.test(face)) f.font = face;
      }
      const va = child(rPr, 'vertAlign');
      if (va) f.vert = wval(va);
    }

    for (const n of r.children) {
      const nm = n.localName;
      if (nm === 't') {
        out += escText(n.textContent || '');
      } else if (nm === 'br') {
        out += (wattr(n, 'type') === 'page') ? '<span class="pb"></span>' : '<br>';
      } else if (nm === 'tab') {
        out += '&emsp;';
      } else if (nm === 'drawing' || nm === 'pict') {
        out += drawingOf(n);
      } else if (nm === 'noBreakHyphen') {
        out += '-';
      }
    }

    if (!out) return '';
    let s = out;
    if (f.u) s = `<u>${s}</u>`;
    if (f.strike) s = `<s>${s}</s>`;
    if (f.i) s = `<em>${s}</em>`;
    if (f.b) s = `<strong>${s}</strong>`;
    if (f.vert === 'superscript') s = `<sup>${s}</sup>`;
    if (f.vert === 'subscript') s = `<sub>${s}</sub>`;

    const css = [];
    if (f.color) css.push(`color:${f.color}`);
    if (f.shd) css.push(`background-color:${f.shd}`);
    if (f.size) css.push(`font-size:${f.size}pt`);
    if (f.font) css.push(`font-family:'${f.font.replace(/'/g, '')}'`);
    if (css.length) s = `<span style="${css.join(';')}">${s}</span>`;

    return s;
  }

  function escText(t) {
    return t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function drawingOf(node) {
    // 找 a:blip / v:imagedata 的 rId
    let rid = null;
    const blips = node.getElementsByTagNameNS(NS_A, 'blip');
    if (blips.length) rid = wattr(blips[0], 'embed');
    if (!rid) {
      const vml = node.getElementsByTagName('*');
      for (const v of vml) {
        if (v.localName === 'imagedata') { rid = wattr(v, 'id'); if (rid) break; }
      }
    }
    if (!rid) return '';
    const url = mediaDataUrl(rels[rid]);
    if (!url) { warnings.push('图片引用丢失：' + rid); return ''; }

    // 尝试拿原始尺寸（EMU -> px）
    let w = '', h = '';
    const ext = node.getElementsByTagNameNS(NS_WP, 'extent');
    if (ext.length) {
      const cx = parseInt(wattr(ext[0], 'cx') || '0', 10);
      const cy = parseInt(wattr(ext[0], 'cy') || '0', 10);
      if (cx && cy) {
        w = Math.round(cx / EMU_PER_PX);
        h = Math.round(cy / EMU_PER_PX);
      }
    }
    return `<img src="${url}"${w ? ` width="${w}" height="${h}"` : ''}>`;
  }

  /* ---- 段落 ---- */
  function alignCss(jc) {
    return { center: 'center', right: 'right', both: 'justify', distribute: 'justify' }[jc] || null;
  }

  function paragraphOf(p, listState) {
    const pPrEl = child(p, 'pPr');
    const styleId = pPrEl ? wval(child(pPrEl, 'pStyle')) : null;
    const styleName = styleId && styles[styleId] ? styles[styleId].name : '';

    // 标题判定
    let tag = 'p';
    const hm = /^heading\s*([1-9])$/i.exec(styleName || '');
    if (hm) tag = 'h' + Math.min(6, parseInt(hm[1], 10));
    else if (/^title$/i.test(styleName || '')) tag = 'h1';

    // 列表
    const numPr = pPrEl ? child(pPrEl, 'numPr') : null;
    let numId = null;
    let ilvl = 0;
    if (numPr) {
      numId = wval(child(numPr, 'numId'));
      ilvl = parseInt(wval(child(numPr, 'ilvl')) || '0', 10);
    }
    // 有些文档把列表样式写进 pStyle（ListBullet / ListNumber）
    if (!numId && /^list\s*(bullet|number)/i.test(styleName || '')) {
      numId = /number/i.test(styleName) ? '2' : '1';
    }

    const jc = pPrEl ? wval(child(pPrEl, 'jc')) : null;
    const ind = pPrEl ? child(pPrEl, 'ind') : null;
    const leftTwips = ind ? parseInt(wattr(ind, 'left') || wattr(ind, 'start') || '0', 10) : 0;
    const firstLine = ind ? parseInt(wattr(ind, 'firstLine') || '0', 10) : 0;

    const inner = inlineOf(p, {});

    if (numId) {
      const fmtMap = numFmtOf[numId] || {};
      const isBullet = (fmtMap[String(ilvl)] || fmtMap['0'] || 'bullet') === 'bullet';
      const type = isBullet ? 'ul' : 'ol';
      // 交给 listState 处理开合
      return { kind: 'li', type, level: ilvl, numId, html: inner };
    }

    const css = [];
    const a = alignCss(jc);
    if (a) css.push(`text-align:${a}`);
    if (leftTwips && !/^h[1-6]$/.test(tag)) {
      css.push(`margin-left:${Math.round(leftTwips / 15)}px`);
    }
    if (firstLine > 0) css.push(`text-indent:${Math.round(firstLine / 15)}px`);

    const styleAttr = css.length ? ` style="${css.join(';')}"` : '';
    const cls = /^code/i.test(styleName || '') ? ' class="code-block"' : '';
    if (!inner.trim() && tag === 'p') return { kind: 'block', html: '<p><br></p>' };
    return { kind: 'block', html: `<${tag}${cls}${styleAttr}>${inner || '<br>'}</${tag}>` };
  }

  /* ---- 表格 ---- */
  function tableOf(tbl) {
    const rows = kids(tbl, 'tr');
    const grid = child(tbl, 'tblGrid');
    const gridCols = grid ? kids(grid, 'gridCol').length : 0;

    let html = '<table>';
    for (const tr of rows) {
      html += '<tr>';
      for (const tc of kids(tr, 'tc')) {
        const tcPr = child(tc, 'tcPr');
        const span = tcPr ? child(tcPr, 'gridSpan') : null;
        const colspan = span ? parseInt(wval(span), 10) : 1;
        const vmerge = tcPr ? child(tcPr, 'vMerge') : null;
        const vmVal = vmerge ? wattr(vmerge, 'val') : null;
        if (vmerge && vmVal !== 'restart') continue; // 被合并的单元格跳过

        // 行数统计 rowSpan 有点复杂，这里简化为不输出 rowspan
        const isHeader = tr === rows[0];
        const body = pInCell(tc, isHeader);
        const tag = isHeader ? 'th' : 'td';
        const spanAttr = colspan > 1 ? ` colspan="${colspan}"` : '';
        html += `<${tag}${spanAttr}>${body}</${tag}>`;
      }
      html += '</tr>';
    }
    html += '</table>';
    return html;
  }

  function pInCell(tc, isHeader) {
    const ps = kids(tc, 'p');
    if (!ps.length) return '<br>';
    return ps.map((p) => {
      let inner = inlineOf(p, {});
      // 表头在 docx 里是靠加粗区分的，回读时 th 自带样式，去掉这层冗余加粗
      if (isHeader) inner = inner.replace(/^<strong>([\s\S]*)<\/strong>$/, '$1');
      return inner;
    }).join('<br>');
  }

  /* ---- 主遍历 ---- */
  const body = docPart.getElementsByTagNameNS(NS_W, 'body')[0];
  if (!body) throw new Error('docx 结构异常：缺少 w:body');

  let html = '';
  let listStack = [];   // [{type, level}]
  let olCounters = [];

  function closeListsTo(level) {
    while (listStack.length && listStack[listStack.length - 1].level >= level) {
      const top = listStack.pop();
      html += `</li></${top.type}>`;
    }
  }

  for (const node of body.children) {
    const nm = node.localName;

    if (nm === 'p') {
      const r = paragraphOf(node, null);
      if (r.kind === 'li') {
        // 关掉更深/同级
        closeListsTo(r.level + 1);
        if (listStack.length && listStack[listStack.length - 1].level === r.level) {
          if (listStack[listStack.length - 1].type === r.type) {
            html += '</li>';
          } else {
            const t = listStack.pop();
            html += `</li></${t.type}>`;
          }
        }
        if (!listStack.length || listStack[listStack.length - 1].level < r.level) {
          html += `<${r.type}>`;
          listStack.push({ type: r.type, level: r.level });
        }
        html += `<li>${r.html}`;
      } else {
        closeListsTo(0);
        html += r.html;
      }
    } else if (nm === 'tbl') {
      closeListsTo(0);
      html += tableOf(node);
    } else if (nm === 'sectPr') {
      continue;
    }
  }
  closeListsTo(0);

  return { html, warnings, stats: { media: Object.keys(mediaCache).length } };
};

/* ============================================================
 * 7. 辅助：颜色 / 尺寸
 * ============================================================ */
function cssColorToHex(c) {
  c = String(c).trim();
  if (!c) return null;
  if (c[0] === '#') {
    let h = c.slice(1);
    if (h.length === 3) h = h.split('').map((x) => x + x).join('');
    return h.slice(0, 6).toUpperCase();
  }
  const m = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(c);
  if (m) {
    const hex = (n) => parseInt(n, 10).toString(16).padStart(2, '0');
    return (hex(m[1]) + hex(m[2]) + hex(m[3])).toUpperCase();
  }
  const named = { black: '000000', red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00', gray: '808080', grey: '808080', white: 'FFFFFF', orange: 'FFA500', purple: '800080' };
  return named[c.toLowerCase()] || null;
}

function ptFromCss(v) {
  const s = String(v).trim();
  if (s.endsWith('pt')) return parseFloat(s);
  if (s.endsWith('px')) return Math.round((parseFloat(s) * 72) / 96);
  if (s.endsWith('em')) return Math.round(parseFloat(s) * 12);
  const n = parseFloat(s);
  return isNaN(n) ? 12 : n;
}

function imageSize(src) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ w: img.naturalWidth, h: img.naturalHeight });
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

/* ============================================================
 * 8. 导出
 * ============================================================ */
if (typeof globalThis !== 'undefined') {
  globalThis.MiniDocCore = { Zip, Docx, crc32, cssColorToHex, ptFromCss };
}
if (typeof module !== 'undefined' && module.exports) {
  module.exports = { Zip, Docx, crc32, cssColorToHex, ptFromCss };
}