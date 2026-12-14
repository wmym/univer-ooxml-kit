/**
 * pptx.js — PPTX 双向交换内核（零依赖）
 *
 * 读取：OOXML → 可编辑模型 + 安全 HTML 预览
 * 回写：基准 PPTX 字节 + 文本快照 → 仅重写有改动的 slide XML
 *
 * 保真原则：
 *   1. 只解析、只回写被修改的 ppt/slides/slideN.xml；
 *   2. 其余部件（母版、版式、主题、图片、备注、图表、关系表…）字节级原样带回；
 *   3. 段落内做字符级 LCS 差分，未改字符保留原 <a:rPr>；
 *   4. 含域/公式等复杂内容的段落若有改动则跳过并写入 report.skipped。
 *
 * 支持：文本框/占位符段落文本、段内混排 run、段落增删、表格单元格文本、
 *       表格行列增删、文本框增删、幻灯片复制（新增）/删除/重排。
 * 不支持：图片替换、备注读写、动画/图表内容编辑、SmartArt 内容编辑。
 */

(function () {
  const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const NS_XML = 'http://www.w3.org/XML/1998/namespace';
  const EMU_PER_PX = 9525;

  function getZip() {
    if (globalThis.MiniDocCore && globalThis.MiniDocCore.Zip) return globalThis.MiniDocCore.Zip;
    try { return require('./core.js').Zip; } catch (e) { throw new Error('pptx.js 依赖 core.js 的 Zip 实现'); }
  }

  /* ================= 基础工具 ================= */
  function parseXml(bytes) {
    const text = new TextDecoder('utf-8').decode(bytes);
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    const err = doc.getElementsByTagName('parsererror');
    if (err && err.length) throw new Error('XML 解析失败');
    return doc;
  }

  function child(el, ns, name) {
    if (!el) return null;
    for (const c of el.children) {
      if (c.localName === name && (!ns || c.namespaceURI === ns)) return c;
    }
    return null;
  }

  function childrenOf(el, ns, name) {
    const out = [];
    if (!el) return out;
    for (const c of el.children) {
      if (c.localName === name && (!ns || c.namespaceURI === ns)) out.push(c);
    }
    return out;
  }

  function descendants(el, ns, name) {
    return el ? [...el.getElementsByTagNameNS(ns, name)] : [];
  }

  function attr(el, name) {
    if (!el) return null;
    return el.hasAttribute(name) ? el.getAttribute(name) : null;
  }

  function prefixFor(doc, ns, fallback) {
    const root = doc && doc.documentElement;
    if (root) {
      for (const a of root.attributes) {
        if (a.value === ns && a.name.startsWith('xmlns:')) return a.name.slice(6);
      }
    }
    return fallback;
  }

  function resolvePart(basePart, target) {
    if (!target) return '';
    if (target.startsWith('/')) return normalizePath(target.slice(1));
    const base = basePart.split('/').slice(0, -1);
    return normalizePath([...base, ...target.split('/')].join('/'));
  }

  function normalizePath(p) {
    const out = [];
    for (const seg of p.split('/')) {
      if (!seg || seg === '.') continue;
      if (seg === '..') out.pop();
      else out.push(seg);
    }
    return out.join('/');
  }

  function relsPathOf(part) {
    const i = part.lastIndexOf('/');
    if (i < 0) return `_rels/${part}.rels`;
    return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
  }

  function readRels(files, part) {
    const map = new Map();
    const rp = relsPathOf(part);
    if (!files[rp]) return map;
    const doc = parseXml(files[rp]);
    for (const r of descendants(doc, NS_PR, 'Relationship')) {
      map.set(r.getAttribute('Id'), {
        id: r.getAttribute('Id'),
        type: r.getAttribute('Type') || '',
        target: r.getAttribute('Target') || '',
        targetMode: r.getAttribute('TargetMode') || '',
      });
    }
    return map;
  }

  function getRelTarget(rels, part, rId) {
    const rel = rels.get(rId);
    if (!rel || rel.targetMode === 'External') return null;
    return resolvePart(part, rel.target);
  }

  function emuToPx(v) {
    const n = Number(v);
    return Number.isFinite(n) ? n / EMU_PER_PX : 0;
  }

  function escHtml(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function bytesToBase64(u8) {
    if (typeof Buffer !== 'undefined') return Buffer.from(u8).toString('base64');
    let bin = '';
    for (let i = 0; i < u8.length; i += 0x8000) {
      bin += String.fromCharCode(...u8.subarray(i, i + 0x8000));
    }
    return btoa(bin);
  }

  function mediaMime(path) {
    const ext = path.split('.').pop().toLowerCase();
    return ({
      png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
      svg: 'image/svg+xml', bmp: 'image/bmp', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff',
      emf: 'image/x-emf', wmf: 'image/x-wmf',
    })[ext] || 'application/octet-stream';
  }

  /* ================= 样式读取（用于预览） ================= */
  function solidFillColor(el) {
    if (!el) return null;
    const sf = child(el, NS_A, 'solidFill') || descendants(el, NS_A, 'solidFill')[0];
    if (!sf) return null;
    const srgb = child(sf, NS_A, 'srgbClr');
    if (srgb && srgb.getAttribute('val')) return '#' + srgb.getAttribute('val');
    const scheme = child(sf, NS_A, 'schemeClr');
    if (scheme) {
      const map = { tx1: '#000000', bg1: '#FFFFFF', tx2: '#44546A', bg2: '#E7E6E6', accent1: '#4472C4', accent2: '#ED7D31' };
      return map[scheme.getAttribute('val')] || '#000000';
    }
    const sys = child(sf, NS_A, 'sysClr');
    if (sys) return '#' + (sys.getAttribute('lastClr') || '000000');
    return null;
  }

  function readXfrm(xfrm) {
    if (!xfrm) return null;
    const off = child(xfrm, NS_A, 'off');
    const ext = child(xfrm, NS_A, 'ext');
    const chOff = child(xfrm, NS_A, 'chOff');
    const chExt = child(xfrm, NS_A, 'chExt');
    return {
      x: off ? Number(off.getAttribute('x')) || 0 : 0,
      y: off ? Number(off.getAttribute('y')) || 0 : 0,
      cx: ext ? Number(ext.getAttribute('cx')) || 0 : 0,
      cy: ext ? Number(ext.getAttribute('cy')) || 0 : 0,
      chX: chOff ? Number(chOff.getAttribute('x')) || 0 : null,
      chY: chOff ? Number(chOff.getAttribute('y')) || 0 : null,
      chCx: chExt ? Number(chExt.getAttribute('cx')) || 0 : null,
      chCy: chExt ? Number(chExt.getAttribute('cy')) || 0 : null,
    };
  }

  function transformBox(box, tr) {
    if (!box || !tr) return box;
    return {
      ...box,
      x: tr.mapX(box.x),
      y: tr.mapY(box.y),
      cx: box.cx * tr.sx,
      cy: box.cy * tr.sy,
    };
  }

  function groupTransform(xfrm, parent) {
    const t = {
      sx: parent ? parent.sx : 1, sy: parent ? parent.sy : 1,
      offX: parent ? parent.offX : 0, offY: parent ? parent.offY : 0,
      chX: parent ? parent.chX : 0, chY: parent ? parent.chY : 0,
    };
    if (!xfrm) {
      return { ...t, mapX: (x) => (x - t.chX) * t.sx + t.offX, mapY: (y) => (y - t.chY) * t.sy + t.offY };
    }
    const sx = xfrm.chCx ? xfrm.cx / xfrm.chCx : t.sx;
    const sy = xfrm.chCy ? xfrm.cy / xfrm.chCy : t.sy;
    const offX = xfrm.x - (xfrm.chX || 0) * sx;
    const offY = xfrm.y - (xfrm.chY || 0) * sy;
    const mapX = parent ? (x) => parent.mapX(offX + x * sx) : (x) => offX + x * sx;
    const mapY = parent ? (y) => parent.mapY(offY + y * sy) : (y) => offY + y * sy;
    return { sx: sx * (parent ? parent.sx : 1), sy: sy * (parent ? parent.sy : 1), offX, offY, chX: xfrm.chX || 0, chY: xfrm.chY || 0, mapX, mapY };
  }

  function styleFromRPr(rPr) {
    const st = {};
    if (!rPr) return st;
    if (rPr.getAttribute('b') === '1' || rPr.getAttribute('b') === 'true') st.bold = true;
    if (rPr.getAttribute('i') === '1' || rPr.getAttribute('i') === 'true') st.italic = true;
    const u = rPr.getAttribute('u');
    if (u && u !== 'none') st.underline = true;
    if (rPr.getAttribute('strike') && rPr.getAttribute('strike') !== 'noStrike') st.strike = true;
    const sz = rPr.getAttribute('sz');
    if (sz && Number.isFinite(Number(sz))) st.size = Number(sz) / 100;
    const color = solidFillColor(rPr);
    if (color) st.color = color;
    const latin = child(rPr, NS_A, 'latin');
    if (latin && latin.getAttribute('typeface')) st.font = latin.getAttribute('typeface');
    return st;
  }

  function paragraphLayout(p) {
    const pPr = child(p, NS_A, 'pPr');
    const out = {};
    if (!pPr) return out;
    const algn = pPr.getAttribute('algn');
    if (algn) out.align = ({ l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' })[algn] || null;
    if (pPr.hasAttribute('lvl')) out.level = Number(pPr.getAttribute('lvl')) || 0;
    if (child(pPr, NS_A, 'buNone')) out.bullet = false;
    else {
      const buChar = child(pPr, NS_A, 'buChar');
      const buAuto = child(pPr, NS_A, 'buAutoNum');
      if (buChar) { out.bullet = true; out.bulletChar = buChar.getAttribute('char') || '•'; }
      else if (buAuto) { out.bullet = true; out.bulletChar = '•'; }
    }
    return out;
  }

  /**
   * 读取一个 <a:p>：可编辑文本 + 样式摘要 + 是否复杂
   */
  function readParagraph(p) {
    const layout = paragraphLayout(p);
    const runs = [];
    let text = '';
    let complex = false;
    for (const c of p.children) {
      if (c.namespaceURI !== NS_A) { complex = true; continue; }
      const ln = c.localName;
      if (ln === 'pPr' || ln === 'endParaRPr') continue;
      if (ln === 'r') {
        const rPr = child(c, NS_A, 'rPr');
        let runText = '';
        let runSimple = true;
        for (const rc of c.children) {
          if (rc.localName === 'rPr') continue;
          if (rc.localName === 't') runText += rc.textContent;
          else runSimple = false;
        }
        if (!runSimple) complex = true;
        if (runText) {
          runs.push({ text: runText, style: styleFromRPr(rPr) });
          text += runText;
        }
        continue;
      }
      if (ln === 'br') {
        const rPr = child(c, NS_A, 'rPr');
        runs.push({ text: '\n', style: styleFromRPr(rPr), br: true });
        text += '\n';
        continue;
      }
      if (ln === 'fld') {
        const t = child(c, NS_A, 't');
        if (t) { runs.push({ text: t.textContent, field: true, style: styleFromRPr(child(c, NS_A, 'rPr')) }); text += t.textContent; }
        complex = true;
        continue;
      }
      // a:m (math), a:graphic etc.
      complex = true;
    }
    return {
      text,
      runs,
      ...layout,
      complex,
    };
  }

  function readParagraphs(txBody) {
    return childrenOf(txBody, NS_A, 'p').map(readParagraph);
  }

  function shapeIdentity(el) {
    // p:sp / p:pic use nvSpPr / nvPicPr; p:graphicFrame uses nvGraphicFramePr; group uses nvGrpSpPr
    const pr = [...el.children].find((c) => /^nv[A-Z]/.test(c.localName));
    const cNvPr = pr ? child(pr, NS_P, 'cNvPr') : null;
    const nvPr = pr ? child(pr, NS_P, 'nvPr') : null;
    const ph = nvPr ? child(nvPr, NS_P, 'ph') : null;
    return {
      id: cNvPr ? cNvPr.getAttribute('id') : null,
      name: cNvPr ? cNvPr.getAttribute('name') : '',
      placeholder: ph ? { type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx') || null } : null,
    };
  }

  function extractSlide(slideDoc, slidePath, assets) {
    const spTree = descendants(slideDoc, NS_P, 'spTree')[0];
    const shapes = [];
    let nextOrder = 0;
    const warnings = [];
    const slideName = (descendants(slideDoc, NS_P, 'cSld')[0] || {}).getAttribute?.('name') || '';

    function walk(container, transform) {
      for (const el of container.children) {
        const ln = el.localName;
        if (el.namespaceURI !== NS_P && ln !== 'AlternateContent') continue;
        if (ln === 'sp') {
          const ident = shapeIdentity(el);
          const spPr = child(el, NS_P, 'spPr');
          const xfrm = transformBox(readXfrm(child(spPr, NS_A, 'xfrm')), transform);
          const txBody = child(el, NS_P, 'txBody');
          const paragraphs = txBody ? readParagraphs(txBody) : [];
          shapes.push({
            id: ident.id,
            name: ident.name,
            kind: txBody ? 'shape' : 'other',
            placeholder: ident.placeholder,
            order: nextOrder++,
            x: xfrm?.x ?? null, y: xfrm?.y ?? null, cx: xfrm?.cx ?? null, cy: xfrm?.cy ?? null,
            fill: solidFillColor(spPr),
            editable: !!txBody,
            paragraphs,
          });
          continue;
        }
        if (ln === 'graphicFrame') {
          const ident = shapeIdentity(el);
          const xfrmBox = transformBox(readXfrm(child(el, NS_P, 'xfrm')), transform);
          const tbl = descendants(el, NS_A, 'tbl')[0];
          if (!tbl) {
            shapes.push({ id: ident.id, name: ident.name, kind: 'other', placeholder: ident.placeholder, order: nextOrder++, editable: false });
            continue;
          }
          const gridCols = childrenOf(child(tbl, NS_A, 'tblGrid'), NS_A, 'gridCol')
            .map((gc) => Number(gc.getAttribute('w')) || 0);
          const rows = childrenOf(tbl, NS_A, 'tr').map((tr) =>
            childrenOf(tr, NS_A, 'tc').map((tc) => {
              const txBody = child(tc, NS_A, 'txBody');
              const tcPr = child(tc, NS_A, 'tcPr');
              return {
                paragraphs: txBody ? readParagraphs(txBody) : [],
                fill: solidFillColor(tcPr),
                colSpan: Number(tcPr?.getAttribute('gridSpan')) || 1,
                rowSpan: Number(tcPr?.getAttribute('rowSpan')) || 1,
                merged: tcPr?.getAttribute('hMerge') === '1' || tcPr?.getAttribute('vMerge') === '1',
              };
            })
          );
          shapes.push({
            id: ident.id,
            name: ident.name,
            kind: 'table',
            placeholder: ident.placeholder,
            order: nextOrder++,
            x: xfrmBox?.x ?? null, y: xfrmBox?.y ?? null, cx: xfrmBox?.cx ?? null, cy: xfrmBox?.cy ?? null,
            colWidths: gridCols,
            rowHeights: childrenOf(tbl, NS_A, 'tr').map((tr) => Number(tr.getAttribute('h')) || 0),
            rows,
            editable: true,
          });
          continue;
        }
        if (ln === 'pic') {
          const ident = shapeIdentity(el);
          const spPr = child(el, NS_P, 'spPr');
          const xfrm = transformBox(readXfrm(child(spPr, NS_A, 'xfrm')), transform);
          const blip = descendants(el, NS_A, 'blip')[0];
          const embed = blip ? (blip.getAttributeNS(NS_R, 'embed') || blip.getAttribute('r:embed')) : null;
          let src = null;
          if (embed) {
            const target = getRelTarget(readRelsCache(slidePath), slidePath, embed) || assets.relTarget(embed);
            if (target && assets.files[target]) {
              const data = assets.files[target];
              src = `data:${mediaMime(target)};base64,${bytesToBase64(data)}`;
              assets.used.add(target);
            }
          }
          shapes.push({
            id: ident.id, name: ident.name, kind: 'picture', placeholder: ident.placeholder, order: nextOrder++,
            x: xfrm?.x ?? null, y: xfrm?.y ?? null, cx: xfrm?.cx ?? null, cy: xfrm?.cy ?? null,
            src, editable: false,
          });
          continue;
        }
        if (ln === 'grpSp') {
          const ident = shapeIdentity(el);
          const grpPr = child(el, NS_P, 'grpSpPr');
          const tr = groupTransform(readXfrm(child(grpPr, NS_A, 'xfrm')), transform);
          walk(el, tr);
          continue;
        }
        if (ln === 'cxnSp') {
          const ident = shapeIdentity(el);
          const spPr = child(el, NS_P, 'spPr');
          const xfrm = transformBox(readXfrm(child(spPr, NS_A, 'xfrm')), transform);
          shapes.push({ id: ident.id, name: ident.name, kind: 'connector', order: nextOrder++, x: xfrm?.x ?? null, y: xfrm?.y ?? null, cx: xfrm?.cx ?? null, cy: xfrm?.cy ?? null, editable: false });
          continue;
        }
      }
    }

    // slidePath rels cache is set by caller on assets
    function readRelsCache(part) {
      return assets.relsByPart.get(part) || new Map();
    }

    if (spTree) walk(spTree, null);
    return { part: slidePath, name: slideName, shapes, warnings };
  }

  /* ================= 读取 PPTX ================= */
  async function readPptx(bytes) {
    const Zip = getZip();
    const files = await Zip.read(bytes);
    if (!files['ppt/presentation.xml']) throw new Error('不是有效的 pptx：缺少 ppt/presentation.xml');
    const presDoc = parseXml(files['ppt/presentation.xml']);
    const presRels = readRels(files, 'ppt/presentation.xml');
    const sldSz = descendants(presDoc, NS_P, 'sldSz')[0];
    const slideWidth = sldSz ? Number(sldSz.getAttribute('cx')) || 9144000 : 9144000;
    const slideHeight = sldSz ? Number(sldSz.getAttribute('cy')) || 5143500 : 5143500;

    const slidePaths = [];
    for (const sldId of descendants(presDoc, NS_P, 'sldId')) {
      const rid = sldId.getAttributeNS(NS_R, 'id') || sldId.getAttribute('r:id');
      const target = getRelTarget(presRels, 'ppt/presentation.xml', rid);
      if (target && files[target]) slidePaths.push(target);
    }

    const relsByPart = new Map();
    for (const p of slidePaths) relsByPart.set(p, readRels(files, p));
    const assets = {
      files,
      relsByPart,
      used: new Set(),
      relTarget(rid) {
        for (const [, rels] of relsByPart) {
          const r = rels.get(rid);
          if (r) return r.target;
        }
        return null;
      },
    };

    const slides = slidePaths.map((p, i) => {
      const doc = parseXml(files[p]);
      const slide = extractSlide(doc, p, assets);
      slide.index = i;
      return slide;
    });

    return {
      width: slideWidth,
      height: slideHeight,
      slides,
      images: [...assets.used],
      stats: {
        slides: slides.length,
        shapes: slides.reduce((n, s) => n + s.shapes.filter((x) => x.kind === 'shape').length, 0),
        tables: slides.reduce((n, s) => n + s.shapes.filter((x) => x.kind === 'table').length, 0),
        pictures: slides.reduce((n, s) => n + s.shapes.filter((x) => x.kind === 'picture').length, 0),
        paragraphs: slides.reduce((n, s) => n + countParagraphs(s), 0),
      },
    };
  }

  function countParagraphs(slide) {
    let n = 0;
    for (const sh of slide.shapes) {
      if (sh.kind === 'shape') n += sh.paragraphs.length;
      else if (sh.kind === 'table') for (const row of sh.rows) for (const c of row) n += c.paragraphs.length;
    }
    return n;
  }

  /* ================= 预览 HTML ================= */
  function runStyleCss(st, basePx) {
    const css = [];
    if (st.bold) css.push('font-weight:700');
    if (st.italic) css.push('font-style:italic');
    const deco = [];
    if (st.underline) deco.push('underline');
    if (st.strike) deco.push('line-through');
    if (deco.length) css.push(`text-decoration:${deco.join(' ')}`);
    if (st.color) css.push(`color:${st.color}`);
    if (st.size) css.push(`font-size:${Math.max(6, st.size * 96 / 72)}px`);
    else if (basePx) css.push(`font-size:${basePx}px`);
    if (st.font) css.push(`font-family:'${String(st.font).replace(/'/g, '')}',sans-serif`);
    return css.join(';');
  }

  function renderParagraphHtml(p, attrs, editable, baseStyle) {
    const align = p.align ? `text-align:${p.align};` : '';
    const level = p.level ? `margin-left:${p.level * 24}px;` : '';
    const runs = (p.runs && p.runs.length) ? p.runs : [{ text: p.text || '' }];
    let inner = '';
    for (const r of runs) {
      if (r.br || r.text === '\n') { inner += '<br>'; continue; }
      const css = runStyleCss(r.style || {}, baseStyle);
      inner += css ? `<span style="${css}">${escHtml(r.text)}</span>` : escHtml(r.text);
    }
    const editAttrs = editable ? ` contenteditable="true" spellcheck="false" ${attrs}` : '';
    const bullet = p.bullet ? `<span class="pptx-bullet" aria-hidden="true" style="flex:0 0 auto;user-select:none">${escHtml(p.bulletChar || '•')}</span>` : '';
    return `<div class="pptx-para-row" style="display:flex;gap:6px;align-items:flex-start;${level}">${bullet}<div class="pptx-paragraph"${editAttrs} style="${align}flex:1;min-width:0;white-space:pre-wrap;outline:none">${inner}</div></div>`;
  }

  function renderPptxHtml(model, opts = {}) {
    const editable = !!opts.editable;
    const slideFilter = opts.slideIndex;
    const width = opts.width || 960;
    const scale = width / (model.width || 9144000);
    const out = [];
    model.slides.forEach((slide, si) => {
      if (slideFilter != null && si !== slideFilter) return;
      const wPx = (model.width || 9144000) * scale;
      const hPx = (model.height || 5143500) * scale;
      const shapesHtml = [];
      for (const sh of slide.shapes) {
        const x = Math.round((sh.x || 0) * scale);
        const y = Math.round((sh.y || 0) * scale);
        const w = Math.round((sh.cx || 0) * scale);
        const h = Math.round((sh.cy || 0) * scale);
        if (sh.kind === 'shape') {
          const style = `position:absolute;left:${x}px;top:${y}px;width:${w || 120}px;min-height:${h || 24}px;box-sizing:border-box;overflow:visible;${sh.fill ? `background:${sh.fill};` : ''}display:flex;flex-direction:column;justify-content:center;padding:4px 6px;`;
          const paras = sh.paragraphs.map((p, pi) => {
            const attrs = `data-pptx-edit="1" data-shape-id="${escHtml(sh.id ?? '')}" data-shape-order="${sh.order ?? ''}" data-para-index="${pi}"`;
            return renderParagraphHtml(p, attrs, editable);
          }).join('');
          shapesHtml.push(`<div class="pptx-shape" data-shape-id="${escHtml(sh.id ?? '')}" data-shape-order="${sh.order ?? ''}" data-shape-kind="shape" style="${style}">${paras}</div>`);
        } else if (sh.kind === 'table') {
          const tableStyle = `position:absolute;left:${x}px;top:${y}px;width:${w || 300}px;border-collapse:collapse;table-layout:fixed;`;
          let cols = sh.colWidths && sh.colWidths.length ? sh.colWidths.map((cw) => `<col style="width:${Math.round(cw * scale)}px">`).join('') : '';
          let rowsHtml = '';
          sh.rows.forEach((row, ri) => {
            rowsHtml += '<tr>';
            row.forEach((cell, ci) => {
              const cellBg = cell.fill ? `background:${cell.fill};` : '';
              const paras = cell.paragraphs.map((p, pi) => {
                const attrs = `data-pptx-edit="1" data-shape-id="${escHtml(sh.id ?? '')}" data-shape-order="${sh.order ?? ''}" data-cell-r="${ri}" data-cell-c="${ci}" data-para-index="${pi}"`;
                return renderParagraphHtml(p, attrs, editable);
              }).join('');
              const colspan = cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : '';
              const rowspan = cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : '';
              rowsHtml += `<td${colspan}${rowspan} style="border:1px solid #bfbfbf;padding:4px 6px;vertical-align:middle;box-sizing:border-box;${cellBg}">${paras}</td>`;
            });
            rowsHtml += '</tr>';
          });
          shapesHtml.push(`<table class="pptx-table" data-shape-id="${escHtml(sh.id ?? '')}" data-shape-order="${sh.order ?? ''}" data-shape-kind="table" style="${tableStyle}">${cols ? `<colgroup>${cols}</colgroup>` : ''}<tbody>${rowsHtml}</tbody></table>`);
        } else if (sh.kind === 'picture' && sh.src) {
          shapesHtml.push(`<img class="pptx-picture" data-shape-id="${escHtml(sh.id ?? '')}" src="${sh.src}" alt="" style="position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px;object-fit:contain;">`);
        }
      }
      out.push(`<section class="pptx-slide" data-pptx-slide="${si}" data-pptx-part="${escHtml(slide.part)}" style="position:relative;width:${wPx}px;height:${hPx}px;background:#fff;overflow:hidden;box-shadow:0 2px 12px rgba(0,0,0,.12);margin:0 auto 20px;font-family:Calibri,Arial,'Microsoft YaHei',sans-serif;color:#000;">${shapesHtml.join('')}</section>`);
    });
    return out.join('\n');
  }

  /* ================= 快照与模型编辑 ================= */
  function buildSnapshot(model) {
    const slides = [];
    model.slides.forEach((slide, i) => {
      if (!slide || slide.deleted) return;
      const entry = {
        index: slide.part ? (slide.index != null ? slide.index : i) : i,
        shapes: (slide.shapes || []).filter((sh) => sh.editable).map((sh) => {
          if (sh.kind === 'table') {
            return {
              id: sh.id,
              name: sh.name,
              order: sh.order,
              kind: 'table',
              rows: sh.rows.map((row) => row.map((cell) => ({
                paragraphs: cell.paragraphs.map((p) => p.text ?? ''),
              }))),
            };
          }
          return {
            id: sh.id,
            name: sh.name,
            order: sh.order,
            kind: 'shape',
            paragraphs: sh.paragraphs.map((p) => p.text ?? ''),
          };
        }),
      };
      if (slide.part) entry.part = slide.part;
      else if (slide.duplicateOf) entry.duplicateOf = slide.duplicateOf;
      else if (slide.newSlide) {
        entry.newSlide = true;
        if (slide.layoutPart) entry.layoutPart = slide.layoutPart;
      }
      slides.push(entry);
    });
    for (const part of (model.deletedSlides || [])) {
      slides.push({ part, deleted: true });
    }
    return {
      width: model.width,
      height: model.height,
      slides,
    };
  }

  /* ================= 模型级编辑辅助（供宿主 UI 调用） ================= */
  function reindexSlides(model) {
    model.slides.forEach((s, i) => { s.index = i; });
  }

  function duplicateModelSlide(model, index, at) {
    const src = model.slides[index];
    if (!src) throw new Error('找不到要复制的幻灯片索引: ' + index);
    const shapes = (src.shapes || []).map((sh) => JSON.parse(JSON.stringify(sh)));
    const copy = {
      part: null,
      name: (src.name || 'Slide') + ' Copy',
      shapes,
      duplicateOf: src.part || src.duplicateOf || null,
      newSlide: src.part || src.duplicateOf ? false : !!src.newSlide,
      layoutPart: src.layoutPart || null,
      index: 0,
    };
    if (Array.isArray(src.warnings)) copy.warnings = [...src.warnings];
    const insertAt = at == null ? index + 1 : Math.max(0, Math.min(at, model.slides.length));
    model.slides.splice(insertAt, 0, copy);
    reindexSlides(model);
    return copy;
  }

  function deleteModelSlide(model, index) {
    const slide = model.slides[index];
    if (!slide) throw new Error('找不到要删除的幻灯片索引: ' + index);
    if (model.slides.length <= 1) throw new Error('至少保留一张幻灯片');
    model.slides.splice(index, 1);
    if (slide.part) {
      model.deletedSlides = model.deletedSlides || [];
      if (!model.deletedSlides.includes(slide.part)) model.deletedSlides.push(slide.part);
    }
    reindexSlides(model);
    return slide;
  }

  function moveModelSlide(model, from, to) {
    if (!model.slides[from]) throw new Error('找不到要移动的幻灯片索引: ' + from);
    const target = Math.max(0, Math.min(to, model.slides.length - 1));
    const [slide] = model.slides.splice(from, 1);
    model.slides.splice(target, 0, slide);
    reindexSlides(model);
    return target;
  }

  function emptyParagraph() {
    return { text: '', runs: [{ text: '' }], align: null, level: 0, bullet: false, complex: false };
  }

  function emptyTableCell(template) {
    const cell = template ? JSON.parse(JSON.stringify(template)) : { fill: null, colSpan: 1, rowSpan: 1, merged: false };
    cell.paragraphs = [emptyParagraph()];
    cell.colSpan = 1;
    cell.rowSpan = 1;
    cell.merged = false;
    return cell;
  }

  function addTableRow(shape, at) {
    if (!shape || shape.kind !== 'table') throw new Error('不是表格形状');
    const rowCount = shape.rows.length;
    const template = shape.rows[rowCount - 1] || [];
    const width = shape.colWidths?.length || Math.max(0, ...shape.rows.map((r) => r.length)) || template.length || 1;
    const newRow = Array.from({ length: width }, (_, c) => emptyTableCell(template[c] || template[template.length - 1] || null));
    const idx = at == null ? rowCount : Math.max(0, Math.min(at, rowCount));
    shape.rows.splice(idx, 0, newRow);
    const h = shape.rowHeights && shape.rowHeights.length ? shape.rowHeights[shape.rowHeights.length - 1] : 0;
    if (shape.rowHeights) shape.rowHeights.splice(idx, 0, h);
    return newRow;
  }

  function deleteTableRow(shape, at) {
    if (!shape || shape.kind !== 'table') throw new Error('不是表格形状');
    if (shape.rows.length <= 1) throw new Error('表格至少保留一行');
    const idx = at == null ? shape.rows.length - 1 : at;
    if (!shape.rows[idx]) throw new Error('找不到要删除的表格行: ' + idx);
    shape.rows.splice(idx, 1);
    if (shape.rowHeights) shape.rowHeights.splice(idx, 1);
    return idx;
  }

  function addTableColumn(shape, at) {
    if (!shape || shape.kind !== 'table') throw new Error('不是表格形状');
    const cols = shape.colWidths?.length || Math.max(0, ...shape.rows.map((r) => r.length)) || 0;
    const idx = at == null ? cols : Math.max(0, Math.min(at, cols));
    shape.rows.forEach((row) => {
      const tpl = row[row.length - 1] || null;
      row.splice(idx, 0, emptyTableCell(tpl));
    });
    if (shape.colWidths) {
      const w = shape.colWidths.length ? shape.colWidths[shape.colWidths.length - 1] : 914400;
      shape.colWidths.splice(idx, 0, w);
    }
    return idx;
  }

  function deleteTableColumn(shape, at) {
    if (!shape || shape.kind !== 'table') throw new Error('不是表格形状');
    const cols = shape.colWidths?.length || Math.max(0, ...shape.rows.map((r) => r.length)) || 0;
    if (cols <= 1) throw new Error('表格至少保留一列');
    const idx = at == null ? cols - 1 : at;
    shape.rows.forEach((row) => {
      if (idx < row.length) row.splice(idx, 1);
    });
    if (shape.colWidths) shape.colWidths.splice(idx, 1);
    return idx;
  }

  function applyDomEdits(model, rootEl) {
    if (!rootEl) return model;
    const nodes = rootEl.querySelectorAll('[data-pptx-edit]');
    for (const el of nodes) {
      const slideEl = el.closest('[data-pptx-slide]');
      if (!slideEl) continue;
      const si = Number(slideEl.getAttribute('data-pptx-slide'));
      const slide = model.slides[si];
      if (!slide) continue;
      const sid = el.getAttribute('data-shape-id');
      const orderAttr = el.getAttribute('data-shape-order');
      const shape = (orderAttr !== null && orderAttr !== ''
        ? slide.shapes.find((s) => String(s.order) === orderAttr)
        : null) || slide.shapes.find((s) => String(s.id) === String(sid));
      if (!shape) continue;
      const pi = Number(el.getAttribute('data-para-index'));
      const text = (el.innerText || el.textContent || '').replace(/\r/g, '');
      let para = null;
      if (shape.kind === 'table') {
        const r = Number(el.getAttribute('data-cell-r'));
        const c = Number(el.getAttribute('data-cell-c'));
        para = shape.rows?.[r]?.[c]?.paragraphs?.[pi];
      } else if (shape.kind === 'shape') {
        para = shape.paragraphs?.[pi];
      }
      if (!para) continue;
      if (para.text !== text) {
        para.text = text;
        para.runs = [{ text }];
        para.dirty = true;
      }
    }
    return model;
  }

  /* ================= 回写引擎 ================= */
  function charLcs(a, b) {
    const n = a.length, m = b.length;
    if (!n) return m ? [{ op: 'ins', a0: 0, a1: 0, b0: 0, b1: m }] : [];
    if (!m) return [{ op: 'del', a0: 0, a1: n, b0: 0, b1: 0 }];
    if (n * m > 4_000_000) {
      return [{ op: 'del', a0: 0, a1: n, b0: 0, b1: 0 }, { op: 'ins', a0: n, a1: n, b0: 0, b1: m }];
    }
    const W = m + 1;
    const dp = new Uint32Array((n + 1) * W);
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        dp[i * W + j] = a[i] === b[j]
          ? dp[(i + 1) * W + j + 1] + 1
          : Math.max(dp[(i + 1) * W + j], dp[i * W + j + 1]);
      }
    }
    const raw = [];
    let i = 0, j = 0;
    while (i < n && j < m) {
      if (a[i] === b[j]) { raw.push({ op: 'eq', a0: i, a1: i + 1, b0: j, b1: j + 1 }); i++; j++; }
      else if (dp[(i + 1) * W + j] >= dp[i * W + j + 1]) { raw.push({ op: 'del', a0: i, a1: i + 1, b0: j, b1: j }); i++; }
      else { raw.push({ op: 'ins', a0: i, a1: i, b0: j, b1: j + 1 }); j++; }
    }
    while (i < n) { raw.push({ op: 'del', a0: i, a1: i + 1, b0: j, b1: j }); i++; }
    while (j < m) { raw.push({ op: 'ins', a0: i, a1: i, b0: j, b1: j + 1 }); j++; }
    const out = [];
    for (const o of raw) {
      const last = out[out.length - 1];
      if (last && last.op === o.op && last.a1 === o.a0 && last.b1 === o.b0) {
        last.a1 = o.a1; last.b1 = o.b1;
      } else out.push({ ...o });
    }
    return out;
  }

  function pairReplaceOps(ops) {
    const out = [];
    let i = 0;
    while (i < ops.length) {
      const o = ops[i], nx = ops[i + 1];
      if (o.op === 'del' && nx && nx.op === 'ins') {
        const dn = o.a1 - o.a0, nn = nx.b1 - nx.b0;
        const k = Math.min(dn, nn);
        for (let t = 0; t < k; t++) out.push({ op: 'rep', a0: o.a0 + t, a1: o.a0 + t + 1, b0: nx.b0 + t, b1: nx.b0 + t + 1 });
        if (dn > k) out.push({ op: 'del', a0: o.a0 + k, a1: o.a1, b0: nx.b1, b1: nx.b1 });
        if (nn > k) out.push({ op: 'ins', a0: o.a1, a1: o.a1, b0: nx.b0 + k, b1: nx.b1 });
        i += 2;
        continue;
      }
      out.push(o);
      i++;
    }
    return out;
  }

  function isSimpleP(p) {
    for (const c of p.children) {
      if (c.namespaceURI !== NS_A) return false;
      const ln = c.localName;
      if (ln === 'pPr' || ln === 'endParaRPr') continue;
      if (ln === 'r') {
        for (const rc of c.children) {
          if (rc.namespaceURI !== NS_A) return false;
          if (rc.localName !== 'rPr' && rc.localName !== 't') return false;
        }
        continue;
      }
      if (ln === 'br') {
        for (const rc of c.children) {
          if (rc.localName !== 'rPr') return false;
        }
        continue;
      }
      return false;
    }
    return true;
  }

  function charsOfP(p) {
    const chars = [];
    for (const c of p.children) {
      if (c.localName === 'r' && c.namespaceURI === NS_A) {
        const rPr = child(c, NS_A, 'rPr');
        for (const rc of c.children) {
          if (rc.localName !== 't') continue;
          for (const ch of rc.textContent) chars.push({ ch, rPr, kind: 'text' });
        }
      } else if (c.localName === 'br' && c.namespaceURI === NS_A) {
        const rPr = child(c, NS_A, 'rPr');
        chars.push({ ch: '\n', rPr, kind: 'br' });
      }
    }
    return chars;
  }

  function textOfP(p) {
    return charsOfP(p).map((c) => c.ch).join('');
  }

  function dominantRPrP(chars, p) {
    const tally = new Map();
    for (const c of chars) {
      const k = c.rPr || null;
      const key = k || '__none__';
      tally.set(key, (tally.get(key) || 0) + 1);
    }
    let best = '__none__', bestN = -1;
    for (const [k, n] of tally) if (n > bestN) { bestN = n; best = k; }
    if (best !== '__none__') return best;
    // 回退到 endParaRPr（属性集合与 rPr 类似，转换元素名）
    const end = child(p, NS_A, 'endParaRPr');
    if (end) return endParaToRPr(p.ownerDocument, end);
    return null;
  }

  function endParaToRPr(doc, endParaRPr) {
    const aPrefix = prefixFor(doc, NS_A, 'a');
    const rPr = doc.createElementNS(NS_A, `${aPrefix}:rPr`);
    for (const a of endParaRPr.attributes) rPr.setAttribute(a.name, a.value);
    for (const c of endParaRPr.children) rPr.appendChild(c.cloneNode(true));
    return rPr;
  }

  function setTextPreserve(t, text) {
    if (/^\s|\s$|\s{2,}/.test(text)) t.setAttributeNS(NS_XML, 'xml:space', 'preserve');
    t.textContent = text;
  }

  function makeRun(doc, rPr, text, aPrefix) {
    const r = doc.createElementNS(NS_A, `${aPrefix}:r`);
    if (rPr) r.appendChild(rPr.cloneNode(true));
    const t = doc.createElementNS(NS_A, `${aPrefix}:t`);
    setTextPreserve(t, text);
    r.appendChild(t);
    return r;
  }

  function applyOps(chars, newText, ops) {
    const out = [];
    for (const o of ops) {
      if (o.op === 'eq') {
        for (let k = o.a0; k < o.a1; k++) out.push({ ...chars[k], inherit: false });
      } else if (o.op === 'ins') {
        for (let k = o.b0; k < o.b1; k++) out.push({ ch: newText[k], rPr: null, kind: newText[k] === '\n' ? 'br' : 'text', inherit: true });
      }
    }
    for (let k = 0; k < out.length; k++) {
      if (!out[k].inherit) continue;
      let src = null;
      for (let t = k - 1; t >= 0; t--) if (!out[t].inherit) { src = out[t]; break; }
      if (!src) for (let t = k + 1; t < out.length; t++) if (!out[t].inherit) { src = out[t]; break; }
      out[k].rPr = src ? src.rPr : (chars[0] ? chars[0].rPr : null);
      out[k].kind = out[k].ch === '\n' ? 'br' : (src ? src.kind : 'text');
      out[k].inherit = false;
    }
    return out;
  }

  function rewriteP(p, newChars) {
    const doc = p.ownerDocument;
    const aPrefix = prefixFor(doc, NS_A, 'a');
    const oldRuns = childrenOf(p, NS_A, 'r');
    const oldBrs = childrenOf(p, NS_A, 'br');
    const end = child(p, NS_A, 'endParaRPr');

    // 按 rPr 引用分组，保持原 run 格式
    const groups = [];
    for (const c of newChars) {
      const last = groups[groups.length - 1];
      if (last && last.rPr === c.rPr && last.kind === c.kind) last.chars.push(c);
      else groups.push({ rPr: c.rPr, kind: c.kind, chars: [c] });
    }

    const newEls = [];
    for (const g of groups) {
      if (g.kind === 'br') {
        const br = doc.createElementNS(NS_A, `${aPrefix}:br`);
        if (g.rPr) br.appendChild(g.rPr.cloneNode(true));
        newEls.push(br);
        continue;
      }
      let buf = '';
      const flush = () => {
        if (!buf) return;
        newEls.push(makeRun(doc, g.rPr, buf, aPrefix));
        buf = '';
      };
      for (const c of g.chars) {
        if (c.ch === '\n') {
          flush();
          const br = doc.createElementNS(NS_A, `${aPrefix}:br`);
          if (g.rPr) br.appendChild(g.rPr.cloneNode(true));
          newEls.push(br);
        } else {
          buf += c.ch;
        }
      }
      flush();
    }

    for (const r of oldRuns) if (r.parentNode === p) p.removeChild(r);
    for (const r of oldBrs) if (r.parentNode === p) p.removeChild(r);
    for (const el of newEls) {
      if (end && end.parentNode === p) p.insertBefore(el, end);
      else p.appendChild(el);
    }
  }

  function applyTextToP(p, target) {
    const chars = charsOfP(p);
    const oldStr = chars.map((c) => c.ch).join('');
    if (oldStr === target) return { changed: false, mode: 'none', ratio: 1 };
    const ops = charLcs([...oldStr], [...target]);
    const eqChars = ops.filter((o) => o.op === 'eq').reduce((s, o) => s + (o.a1 - o.a0), 0);
    const ratio = eqChars / Math.max(oldStr.length, target.length, 1);
    if (ratio < 0.5) {
      const base = dominantRPrP(chars, p);
      const flat = [...target].map((ch) => ({ ch, rPr: base, kind: ch === '\n' ? 'br' : 'text' }));
      rewriteP(p, flat);
      return { changed: true, mode: 'rewrite', ratio: +ratio.toFixed(2) };
    }
    rewriteP(p, applyOps(chars, target, ops));
    return { changed: true, mode: 'patch', ratio: +ratio.toFixed(2) };
  }

  function makeParagraphFromTemplate(doc, templateP, text) {
    const aPrefix = prefixFor(doc, NS_A, 'a');
    const clone = templateP.cloneNode(true);
    // 保留第一个 pPr（段落格式），移除其余旧内容
    let firstPPr = child(clone, NS_A, 'pPr');
    const end = child(clone, NS_A, 'endParaRPr');
    const tplChars = charsOfP(templateP);
    const base = dominantRPrP(tplChars, templateP);
    for (const c of [...clone.children]) {
      if (c === firstPPr || c === end) continue;
      clone.removeChild(c);
    }
    // 处理 pptxgenjs 等生成的重复 pPr：只保留第一个
    const pPrs = childrenOf(clone, NS_A, 'pPr');
    for (let i = 1; i < pPrs.length; i++) clone.removeChild(pPrs[i]);

    const p = doc.createElementNS(NS_A, `${aPrefix}:p`);
    if (firstPPr) p.appendChild(firstPPr.cloneNode(true));
    if (text !== '') {
      const lines = String(text).split('\n');
      lines.forEach((line, i) => {
        if (i > 0) {
          const br = doc.createElementNS(NS_A, `${aPrefix}:br`);
          if (base) br.appendChild(base.cloneNode(true));
          p.appendChild(br);
        }
        if (line !== '') p.appendChild(makeRun(doc, base, line, aPrefix));
      });
    }
    if (end) p.appendChild(end.cloneNode(true));
    else {
      const e = doc.createElementNS(NS_A, `${aPrefix}:endParaRPr`);
      if (base) {
        for (const a of base.attributes) e.setAttribute(a.name, a.value);
        for (const c of base.children) e.appendChild(c.cloneNode(true));
      }
      p.appendChild(e);
    }
    return p;
  }

  function applyParagraphsToTxBody(txBody, targets, ctx, report) {
    const doc = txBody.ownerDocument;
    const aPrefix = prefixFor(doc, NS_A, 'a');
    const origPs = childrenOf(txBody, NS_A, 'p');
    if (!origPs.length && !targets.length) return false;
    const origTexts = origPs.map(textOfP);

    if (origPs.length === targets.length) {
      let changed = false;
      for (let i = 0; i < origPs.length; i++) {
        const p = origPs[i];
        const target = targets[i] ?? '';
        if (target === origTexts[i]) continue;
        if (!isSimpleP(p)) {
          report.skipped.push({ ...ctx, paragraph: i, reason: '段落含域/公式/复杂对象，文本已变但未改动' });
          continue;
        }
        const r = applyTextToP(p, target);
        if (r.changed) {
          changed = true;
          report.paragraphsChanged++;
          if (r.mode === 'rewrite') report.rewritten++;
        }
      }
      return changed;
    }

    const ops = pairReplaceOps(charLcs(origTexts, targets));
    let changed = false;
    let anchorEl = null;
    const origEls = [...origPs];
    for (const o of ops) {
      if (o.op === 'eq' || o.op === 'rep') {
        for (let k = 0; k < o.a1 - o.a0; k++) {
          const idx = o.a0 + k;
          const p = origEls[idx];
          const target = targets[o.b0 + k] ?? '';
          const old = origTexts[idx];
          if (!p) continue;
          if (target === old) { anchorEl = p; continue; }
          if (!isSimpleP(p)) {
            report.skipped.push({ ...ctx, paragraph: idx, reason: '段落含域/公式/复杂对象，文本已变但未改动' });
            anchorEl = p;
            continue;
          }
          const r = applyTextToP(p, target);
          if (r.changed) { changed = true; report.paragraphsChanged++; if (r.mode === 'rewrite') report.rewritten++; }
          anchorEl = p;
        }
      } else if (o.op === 'del') {
        for (let k = o.a0; k < o.a1; k++) {
          const p = origEls[k];
          if (!p) continue;
          if (!isSimpleP(p)) {
            report.skipped.push({ ...ctx, paragraph: k, reason: '复杂段落未删除' });
            anchorEl = p;
            continue;
          }
          if (p.parentNode) { p.parentNode.removeChild(p); changed = true; report.paragraphsDeleted++; }
          if (anchorEl === p) anchorEl = null;
        }
      } else if (o.op === 'ins') {
        for (let k = o.b0; k < o.b1; k++) {
          const text = targets[k] ?? '';
          const tpl = anchorEl || origEls[o.a0] || origEls[origEls.length - 1];
          if (!tpl || !tpl.parentNode) continue;
          const p = makeParagraphFromTemplate(doc, tpl, text);
          if (anchorEl) anchorEl.parentNode.insertBefore(p, anchorEl.nextSibling);
          else tpl.parentNode.insertBefore(p, tpl);
          anchorEl = p;
          changed = true;
          report.paragraphsInserted++;
        }
      }
    }

    // txBody 必须至少保留一个 a:p
    if (!childrenOf(txBody, NS_A, 'p').length) {
      const template = origEls[0];
      const p = template ? template.cloneNode(true) : doc.createElementNS(NS_A, `${aPrefix}:p`);
      if (template) {
        for (const c of [...p.children]) {
          if (c.localName !== 'pPr' && c.localName !== 'endParaRPr') p.removeChild(c);
        }
      }
      txBody.appendChild(p);
      changed = true;
    }
    return changed;
  }

  function normalizeParagraphs(input) {
    if (!Array.isArray(input)) return input == null ? [] : [String(input)];
    return input.map((item) => {
      if (typeof item === 'string') return item;
      if (item && typeof item === 'object') return String(item.text ?? '');
      return String(item ?? '');
    });
  }

  function collectSlideEditable(slideDoc) {
    const spTree = descendants(slideDoc, NS_P, 'spTree')[0];
    const byId = new Map();
    const all = [];
    let nextOrder = 0;
    function add(entry, editable) {
      entry.gone = false;
      all.push(entry);
      if (editable) {
        const key = String(entry.id);
        if (!byId.has(key)) byId.set(key, []);
        byId.get(key).push(entry);
      }
    }
    function walk(container) {
      if (!container) return;
      for (const el of container.children) {
        if (el.namespaceURI !== NS_P) continue;
        const ln = el.localName;
        if (ln === 'grpSp') { walk(el); continue; }
        if (ln === 'sp') {
          const ident = shapeIdentity(el);
          const txBody = child(el, NS_P, 'txBody');
          const order = nextOrder++;
          add({ id: ident.id, name: ident.name, kind: txBody ? 'shape' : 'other', txBody, order, used: false, el, parent: el.parentNode }, !!txBody);
          continue;
        }
        if (ln === 'graphicFrame') {
          const ident = shapeIdentity(el);
          const tbl = descendants(el, NS_A, 'tbl')[0];
          const order = nextOrder++;
          if (tbl) {
            const rows = childrenOf(tbl, NS_A, 'tr').map((tr) =>
              childrenOf(tr, NS_A, 'tc').map((tc) => child(tc, NS_A, 'txBody'))
            );
            add({ id: ident.id, name: ident.name, kind: 'table', rows, order, used: false, el, parent: el.parentNode, tbl, frameEl: el }, true);
          } else {
            add({ id: ident.id, name: ident.name, kind: 'other', order, used: false, el, parent: el.parentNode }, false);
          }
          continue;
        }
        if (ln === 'pic' || ln === 'cxnSp') {
          const ident = shapeIdentity(el);
          const order = nextOrder++;
          add({ id: ident.id, name: ident.name, kind: ln === 'pic' ? 'picture' : 'connector', order, used: false, el, parent: el.parentNode }, false);
        }
      }
    }
    walk(spTree);
    return { byId, all };
  }

  function findAnyShape(all, shSnap) {
    const id = shSnap.id != null ? String(shSnap.id) : null;
    const sameKind = (v) => !shSnap.kind || v.kind === shSnap.kind || (shSnap.kind === 'shape' && v.kind === 'other');
    let found = null;
    if (shSnap.order != null) {
      found = all.find((v) => !v.gone && !v.used && v.order === shSnap.order && sameKind(v)
        && (id == null || String(v.id) === id || !shSnap.id));
    }
    if (!found && id != null) {
      found = all.find((v) => !v.gone && !v.used && String(v.id) === id && sameKind(v));
    }
    if (!found && shSnap.name) {
      found = all.find((v) => !v.gone && !v.used && v.name === shSnap.name && sameKind(v));
    }
    if (found) found.used = true;
    return found;
  }

  function shapeXmlPrefixes(doc) {
    return {
      p: prefixFor(doc, NS_P, 'p'),
      a: prefixFor(doc, NS_A, 'a'),
    };
  }

  function appendParagraphsToTxBody(txBody, paragraphs, baseSize = 1800) {
    const doc = txBody.ownerDocument;
    const { a: aPrefix } = shapeXmlPrefixes(doc);
    const mk = (ns, local) => doc.createElementNS(ns, `${aPrefix}:${local}`);
    const norm = normalizeParagraphs(paragraphs);
    const list = norm.length ? norm : [''];
    for (const rawText of list) {
      const p = mk(NS_A, 'p');
      const pPr = mk(NS_A, 'pPr');
      pPr.setAttribute('indent', '0');
      pPr.setAttribute('marL', '0');
      pPr.appendChild(mk(NS_A, 'buNone'));
      p.appendChild(pPr);
      const text = String(rawText ?? '');
      if (text !== '') {
        const lines = text.split('\n');
        lines.forEach((line, i) => {
          if (i > 0) p.appendChild(mk(NS_A, 'br'));
          if (line === '') return;
          const r = mk(NS_A, 'r');
          const rPr = mk(NS_A, 'rPr');
          rPr.setAttribute('lang', 'en-US');
          rPr.setAttribute('sz', String(baseSize));
          rPgPrepare(r, rPr);
          const t = mk(NS_A, 't');
          setTextPreserve(t, line);
          r.appendChild(t);
          p.appendChild(r);
        });
      }
      const end = mk(NS_A, 'endParaRPr');
      end.setAttribute('lang', 'en-US');
      end.setAttribute('sz', String(baseSize));
      p.appendChild(end);
      txBody.appendChild(p);
    }

    function rPgPrepare(r, rPr) {
      r.appendChild(rPr);
    }
  }

  function addTextShapeToSlide(slideDoc, spTree, spec) {
    const { p: pPrefix, a: aPrefix } = shapeXmlPrefixes(slideDoc);
    const mk = (ns, prefix, local) => slideDoc.createElementNS(ns, `${prefix}:${local}`);
    const usedIds = new Set(descendants(slideDoc, NS_P, 'cNvPr').map((c) => c.getAttribute('id')).filter(Boolean));
    let maxId = 1;
    for (const id of usedIds) {
      const n = Number(id);
      if (Number.isFinite(n) && n > maxId) maxId = n;
    }
    let id = spec.id != null ? Number(spec.id) : maxId + 1;
    if (!Number.isFinite(id) || usedIds.has(String(id))) id = maxId + 1;
    const name = spec.name || `TextBox ${id}`;
    const x = Number(spec.x ?? 914400);
    const y = Number(spec.y ?? 914400);
    const cx = Number(spec.cx ?? 4572000);
    const cy = Number(spec.cy ?? 914400);

    const sp = mk(NS_P, pPrefix, 'sp');
    const nvSpPr = mk(NS_P, pPrefix, 'nvSpPr');
    const cNvPr = mk(NS_P, pPrefix, 'cNvPr');
    cNvPr.setAttribute('id', String(id));
    cNvPr.setAttribute('name', name);
    nvSpPr.appendChild(cNvPr);
    const cNvSpPr = mk(NS_P, pPrefix, 'cNvSpPr');
    cNvSpPr.setAttribute('txBox', '1');
    nvSpPr.appendChild(cNvSpPr);
    nvSpPr.appendChild(mk(NS_P, pPrefix, 'nvPr'));
    sp.appendChild(nvSpPr);

    const spPr = mk(NS_P, pPrefix, 'spPr');
    const xfrm = mk(NS_A, aPrefix, 'xfrm');
    const off = mk(NS_A, aPrefix, 'off');
    off.setAttribute('x', String(Math.round(x)));
    off.setAttribute('y', String(Math.round(y)));
    const ext = mk(NS_A, aPrefix, 'ext');
    ext.setAttribute('cx', String(Math.round(cx)));
    ext.setAttribute('cy', String(Math.round(cy)));
    xfrm.appendChild(off);
    xfrm.appendChild(ext);
    spPr.appendChild(xfrm);
    const geom = mk(NS_A, aPrefix, 'prstGeom');
    geom.setAttribute('prst', 'rect');
    geom.appendChild(mk(NS_A, aPrefix, 'avLst'));
    spPr.appendChild(geom);
    if (spec.fill) {
      const sf = mk(NS_A, aPrefix, 'solidFill');
      const color = mk(NS_A, aPrefix, 'srgbClr');
      color.setAttribute('val', String(spec.fill).replace('#', '').toUpperCase());
      sf.appendChild(color);
      spPr.appendChild(sf);
    } else {
      spPr.appendChild(mk(NS_A, aPrefix, 'noFill'));
    }
    sp.appendChild(spPr);

    const txBody = mk(NS_P, pPrefix, 'txBody');
    const bodyPr = mk(NS_A, aPrefix, 'bodyPr');
    bodyPr.setAttribute('wrap', 'square');
    bodyPr.setAttribute('rtlCol', '0');
    txBody.appendChild(bodyPr);
    txBody.appendChild(mk(NS_A, aPrefix, 'lstStyle'));
    appendParagraphsToTxBody(txBody, spec.paragraphs ?? [], 1800);
    sp.appendChild(txBody);
    spTree.appendChild(sp);
    return { id: String(id), name };
  }

  function resetTxBodyToEmpty(txBody) {
    if (!txBody) return;
    const doc = txBody.ownerDocument;
    const { a: aPrefix } = shapeXmlPrefixes(doc);
    const origPs = childrenOf(txBody, NS_A, 'p');
    const tpl = origPs[0];
    for (const p of origPs) txBody.removeChild(p);
    const p = doc.createElementNS(NS_A, `${aPrefix}:p`);
    const pPr = tpl ? child(tpl, NS_A, 'pPr') : null;
    if (pPr) p.appendChild(pPr.cloneNode(true));
    const end = tpl ? child(tpl, NS_A, 'endParaRPr') : null;
    if (end) p.appendChild(end.cloneNode(true));
    txBody.appendChild(p);
  }

  function tableHasMerge(tbl) {
    for (const tc of descendants(tbl, NS_A, 'tc')) {
      const tcPr = child(tc, NS_A, 'tcPr');
      if (!tcPr) continue;
      for (const name of ['gridSpan', 'rowSpan']) {
        if (Number(tcPr.getAttribute(name) || '1') > 1) return true;
      }
      for (const name of ['hMerge', 'vMerge']) {
        const v = tcPr.getAttribute(name);
        if (v === '1' || v === 'true') return true;
      }
    }
    return false;
  }

  function normalizeCellParagraphs(cellSnap) {
    if (cellSnap == null) return [];
    if (typeof cellSnap === 'string') return [cellSnap];
    if (Array.isArray(cellSnap)) return normalizeParagraphs(cellSnap);
    if (typeof cellSnap === 'object') {
      if (cellSnap.paragraphs !== undefined) return normalizeParagraphs(cellSnap.paragraphs);
      if (cellSnap.text !== undefined) return [String(cellSnap.text)];
      return [];
    }
    return [String(cellSnap)];
  }

  function stripMergeAttrs(tc) {
    const tcPr = child(tc, NS_A, 'tcPr');
    if (!tcPr) return;
    for (const name of ['gridSpan', 'rowSpan', 'hMerge', 'vMerge']) tcPr.removeAttribute(name);
  }

  function updateTableFrameSize(frameEl, tbl) {
    const xfrm = child(frameEl, NS_P, 'xfrm') || child(frameEl, NS_A, 'xfrm');
    if (!xfrm) return;
    const ext = child(xfrm, NS_A, 'ext');
    if (!ext) return;
    const grid = child(tbl, NS_A, 'tblGrid');
    const widths = grid ? childrenOf(grid, NS_A, 'gridCol').map((gc) => Number(gc.getAttribute('w')) || 0) : [];
    const cx = widths.reduce((a, b) => a + b, 0);
    if (cx > 0) ext.setAttribute('cx', String(cx));
    const heights = childrenOf(tbl, NS_A, 'tr').map((tr) => Number(tr.getAttribute('h')) || 0);
    if (heights.length && heights.every((h) => h > 0)) {
      ext.setAttribute('cy', String(heights.reduce((a, b) => a + b, 0)));
    }
  }

  function processTableShape(target, shSnap, ctx, report) {
    const doc = target.tbl.ownerDocument;
    const tbl = target.tbl;
    const aPrefix = shapeXmlPrefixes(doc).a;
    const rowsSnap = Array.isArray(shSnap.rows) ? shSnap.rows : [];
    const rowArrs = rowsSnap.map((row) => Array.isArray(row) ? row : (row == null ? [] : [row]));
    const targetRows = rowArrs.length;
    const targetCols = Math.max(1, ...rowArrs.map((r) => r.length));
    if (!rowArrs.length) return false;

    let changed = false;
    let trs = childrenOf(tbl, NS_A, 'tr');
    let grid = child(tbl, NS_A, 'tblGrid');
    let gridCols = grid ? childrenOf(grid, NS_A, 'gridCol') : [];
    const currentCols = gridCols.length || Math.max(...trs.map((tr) => childrenOf(tr, NS_A, 'tc').length));

    const needStructure = trs.length !== targetRows || currentCols !== targetCols;
    if (needStructure) {
      if (tableHasMerge(tbl)) {
        report.skipped.push({ ...ctx, reason: '表格含合并单元格，跳过行列结构变更，仅按原坐标回写' });
      } else {
        // 行增删（按末尾增减，保留模板行格式）
        if (trs.length < targetRows) {
          const templateTr = trs[trs.length - 1];
          if (templateTr) {
            for (let i = trs.length; i < targetRows; i++) {
              const clone = templateTr.cloneNode(true);
              for (const tc of childrenOf(clone, NS_A, 'tc')) {
                resetTxBodyToEmpty(child(tc, NS_A, 'txBody'));
                stripMergeAttrs(tc);
              }
              tbl.appendChild(clone);
              report.tableRowsAdded++;
            }
            trs = childrenOf(tbl, NS_A, 'tr');
            changed = true;
          }
        } else if (trs.length > targetRows) {
          while (trs.length > targetRows) {
            const tr = trs.pop();
            tbl.removeChild(tr);
            report.tableRowsDeleted++;
            changed = true;
          }
        }

        // 列增删：同步 tblGrid 与每一行的 tc
        gridCols = grid ? childrenOf(grid, NS_A, 'gridCol') : [];
        let colsNow = gridCols.length || (trs[0] ? childrenOf(trs[0], NS_A, 'tc').length : 0);
        if (!grid) {
          grid = doc.createElementNS(NS_A, `${aPrefix}:tblGrid`);
          const firstTr = trs[0];
          if (firstTr) tbl.insertBefore(grid, firstTr);
          else tbl.appendChild(grid);
        }
        if (colsNow < targetCols) {
          const existingWidths = gridCols.map((gc) => Number(gc.getAttribute('w')) || 0).filter((w) => w > 0);
          const totalWidth = existingWidths.reduce((a, b) => a + b, 0);
          const newColWidth = existingWidths.length
            ? Math.round(totalWidth / existingWidths.length)
            : 914400;
          for (let c = colsNow; c < targetCols; c++) {
            const gc = doc.createElementNS(NS_A, `${aPrefix}:gridCol`);
            gc.setAttribute('w', String(newColWidth));
            grid.appendChild(gc);
          }
          for (const tr of trs) {
            const tcs = childrenOf(tr, NS_A, 'tc');
            const templateTc = tcs[tcs.length - 1];
            if (!templateTc) continue;
            for (let c = tcs.length; c < targetCols; c++) {
              const clone = templateTc.cloneNode(true);
              stripMergeAttrs(clone);
              resetTxBodyToEmpty(child(clone, NS_A, 'txBody'));
              tr.appendChild(clone);
            }
          }
          report.tableColsAdded += targetCols - colsNow;
          changed = true;
        } else if (colsNow > targetCols) {
          while (gridCols.length > targetCols) {
            const gc = gridCols.pop();
            grid.removeChild(gc);
          }
          for (const tr of trs) {
            const tcs = childrenOf(tr, NS_A, 'tc');
            while (tcs.length > targetCols && tcs.length > 1) {
              const tc = tcs.pop();
              tr.removeChild(tc);
            }
          }
          report.tableColsDeleted += colsNow - targetCols;
          changed = true;
        }
        if (gridCols.length !== targetCols) {
          // grid 原本可能缺失，补齐宽度
          while (childrenOf(grid, NS_A, 'gridCol').length < targetCols) {
            const gc = doc.createElementNS(NS_A, `${aPrefix}:gridCol`);
            gc.setAttribute('w', '914400');
            grid.appendChild(gc);
          }
          while (childrenOf(grid, NS_A, 'gridCol').length > targetCols) {
            grid.removeChild(childrenOf(grid, NS_A, 'gridCol').pop());
          }
        }
        updateTableFrameSize(target.frameEl, tbl);
      }
    }

    // 重新读取实际行列，按目标坐标回写文本
    trs = childrenOf(tbl, NS_A, 'tr');
    const rowCount = Math.min(targetRows, trs.length);
    for (let r = 0; r < rowCount; r++) {
      const tcs = childrenOf(trs[r], NS_A, 'tc');
      const colCount = Math.min(targetCols, tcs.length);
      for (let c = 0; c < colCount; c++) {
        const txBody = child(tcs[c], NS_A, 'txBody');
        if (!txBody) continue;
        const paragraphs = normalizeCellParagraphs(rowArrs[r]?.[c]);
        const cellCtx = { ...ctx, table: { row: r, col: c } };
        if (applyParagraphsToTxBody(txBody, paragraphs, cellCtx, report)) changed = true;
      }
    }
    return changed;
  }

  function processSlideDoc(slideDoc, snap, report, part, opts = {}) {
    const collected = collectSlideEditable(slideDoc);
    const spTree = descendants(slideDoc, NS_P, 'spTree')[0];
    let changed = false;
    const shapesSnap = Array.isArray(snap?.shapes) ? snap.shapes : [];

    for (const shSnap of shapesSnap) {
      if (!shSnap || !shSnap.deleted) continue;
      const entry = findAnyShape(collected.all, shSnap);
      if (!entry) {
        report.skipped.push({ part, shapeId: shSnap.id, reason: '找不到要删除的形状' });
        continue;
      }
      if (entry.el && entry.el.parentNode) {
        entry.el.parentNode.removeChild(entry.el);
        entry.gone = true;
        changed = true;
        report.shapesDeleted++;
      }
    }

    const allEntries = [...collected.byId.values()].flat();
    const pickTarget = (shSnap) => {
      const candidates = (collected.byId.get(String(shSnap.id)) || []).filter((v) => !v.gone);
      const sameKind = (v) => !shSnap.kind || v.kind === shSnap.kind;
      let found = shSnap.order != null ? candidates.find((v) => v.order === shSnap.order && !v.used && sameKind(v)) : null;
      if (!found) found = candidates.find((v) => !v.used && sameKind(v) && (!shSnap.name || v.name === shSnap.name));
      if (!found) found = candidates.find((v) => !v.used && sameKind(v));
      if (!found && shSnap.name) {
        found = allEntries.find((v) => !v.gone && !v.used && v.name === shSnap.name && sameKind(v));
      }
      if (found) found.used = true;
      return found;
    };

    for (const shSnap of shapesSnap) {
      if (!shSnap || shSnap.deleted) continue;
      const isNewShape = shSnap.new === true || shSnap.isNew === true || shSnap.added === true;
      if (isNewShape || opts.allNewShapes) {
        if (!spTree) continue;
        if ((shSnap.kind || 'shape') === 'shape') {
          addTextShapeToSlide(slideDoc, spTree, shSnap);
          changed = true;
          report.shapesAdded++;
        } else {
          report.skipped.push({ part, shapeId: shSnap.id, reason: '仅支持新增文本框形状' });
        }
        continue;
      }
      const target = pickTarget(shSnap);
      if (!target) {
        if (shSnap.id != null || shSnap.name) {
          report.skipped.push({ part, shapeId: shSnap.id, reason: '找不到对应形状（可能是图片/组合/新增形状）' });
        }
        continue;
      }
      if (target.kind === 'shape') {
        report.shapes++;
        const ctx = { part, shapeId: target.id, shapeName: target.name };
        if (applyParagraphsToTxBody(target.txBody, normalizeParagraphs(shSnap.paragraphs), ctx, report)) changed = true;
      } else if (target.kind === 'table') {
        report.tables++;
        const ctx = { part, shapeId: target.id };
        if (processTableShape(target, shSnap, ctx, report)) changed = true;
      }
    }
    return changed;
  }

  function relativePartTarget(fromPart, toPart) {
    const fromDir = fromPart.split('/').slice(0, -1);
    const toSegs = toPart.split('/');
    let common = 0;
    while (common < fromDir.length && common < toSegs.length - 1 && fromDir[common] === toSegs[common]) common++;
    return '../'.repeat(fromDir.length - common) + toSegs.slice(common).join('/');
  }

  function pickLayoutPart(entry, files, originalSlides) {
    const candidates = [];
    if (entry && entry.layoutPart) {
      let lp = String(entry.layoutPart).replace(/^\/+/, '');
      if (lp.startsWith('ppt/')) candidates.push(lp);
      else if (lp.startsWith('slideLayouts/')) candidates.push('ppt/' + lp);
      else if (lp.startsWith('../slideLayouts/')) candidates.push('ppt/' + lp.slice(3));
      else candidates.push(lp);
    }
    for (const p of originalSlides) {
      const rels = files[relsPathOf(p)] ? readRels(files, p) : new Map();
      for (const rel of rels.values()) {
        if (/\/slideLayout$/i.test(rel.type)) {
          const target = getRelTarget(rels, p, rel.id);
          if (target) candidates.push(target);
        }
      }
    }
    for (const name of Object.keys(files)) {
      if (/^ppt\/slideLayouts\/[^/]+\.xml$/i.test(name)) candidates.push(name);
    }
    for (const c of candidates) if (c && files[c]) return c;
    return null;
  }

  async function patchPptx(originalBytes, snapshot, opts = {}) {
    const Zip = getZip();
    const files = await Zip.read(originalBytes);
    if (!files['ppt/presentation.xml']) throw new Error('不是有效的 pptx：缺少 ppt/presentation.xml');
    const enc = new TextEncoder();
    const dec = new TextDecoder('utf-8');

    const report = {
      ok: true,
      slides: 0,
      slidesTouched: 0,
      slidesAdded: 0,
      slidesDeleted: 0,
      slidesReordered: false,
      shapes: 0,
      shapesAdded: 0,
      shapesDeleted: 0,
      tables: 0,
      tableRowsAdded: 0,
      tableRowsDeleted: 0,
      tableColsAdded: 0,
      tableColsDeleted: 0,
      paragraphsChanged: 0,
      paragraphsInserted: 0,
      paragraphsDeleted: 0,
      rewritten: 0,
      skipped: [],
      changedParts: [],
      deletedParts: [],
      message: '',
    };
    const changedPartSet = new Set();
    const markChangedPart = (name) => {
      if (!changedPartSet.has(name)) { changedPartSet.add(name); report.changedParts.push(name); }
    };

    const presDoc = parseXml(files['ppt/presentation.xml']);
    const presRelsPath = 'ppt/_rels/presentation.xml.rels';
    let presRelsDoc = files[presRelsPath] ? parseXml(files[presRelsPath]) : null;
    const presRels = readRels(files, 'ppt/presentation.xml');
    const sldIdLst = descendants(presDoc, NS_P, 'sldIdLst')[0];
    const originalSlides = [];
    const sldIdByPart = new Map();
    const ridByPart = new Map();
    if (sldIdLst) {
      for (const sldId of childrenOf(sldIdLst, NS_P, 'sldId')) {
        const rid = sldId.getAttributeNS(NS_R, 'id') || sldId.getAttribute('r:id');
        const target = getRelTarget(presRels, 'ppt/presentation.xml', rid);
        if (target && files[target]) {
          originalSlides.push(target);
          sldIdByPart.set(target, sldId);
          ridByPart.set(target, rid);
        }
      }
    }
    const originalSet = new Set(originalSlides);

    const slideSnapshots = Array.isArray(snapshot?.slides) ? snapshot.slides : [];
    const snapEntries = slideSnapshots.filter(Boolean);
    const isNewEntry = (s) => !s.part && (s.duplicateOf != null || s.newSlide === true);
    const partOfSnapEntry = (s) => {
      if (s.part && originalSet.has(s.part)) return s.part;
      if (s.part == null && s.index != null && originalSlides[s.index] && originalSet.has(originalSlides[s.index])) return originalSlides[s.index];
      return null;
    };

    const deletedParts = new Set();
    for (const s of snapEntries) {
      if (!s.deleted) continue;
      let p = s.part && originalSet.has(s.part) ? s.part : null;
      if (!p && s.index != null) p = originalSlides[s.index] || null;
      if (p && originalSet.has(p)) deletedParts.add(p);
    }

    const snapByPart = new Map();
    const mentionedExisting = new Set();
    const newEntries = [];
    for (const s of snapEntries) {
      if (!s || s.deleted) continue;
      if (isNewEntry(s)) { newEntries.push(s); continue; }
      const p = partOfSnapEntry(s);
      if (p && !deletedParts.has(p)) {
        mentionedExisting.add(p);
        if (!snapByPart.has(p)) snapByPart.set(p, s);
      }
    }
    const fullCoverage = originalSlides.every((p) => deletedParts.has(p) || mentionedExisting.has(p));

    let finalPlan = [];
    if (fullCoverage) {
      const seen = new Set();
      for (const s of snapEntries) {
        if (!s || s.deleted) continue;
        if (isNewEntry(s)) { finalPlan.push({ type: 'new', entry: s }); continue; }
        const p = partOfSnapEntry(s);
        if (p && !deletedParts.has(p) && !seen.has(p)) {
          seen.add(p);
          finalPlan.push({ type: 'existing', part: p });
        }
      }
    } else {
      for (const p of originalSlides) {
        if (!deletedParts.has(p)) finalPlan.push({ type: 'existing', part: p });
      }
      for (const s of newEntries) finalPlan.push({ type: 'new', entry: s });
    }

    if (!finalPlan.length) {
      report.ok = false;
      report.message = '至少保留一张幻灯片';
      return { bytes: null, report };
    }

    const finalExistingOrder = finalPlan.filter((x) => x.type === 'existing').map((x) => x.part);
    const expectedExisting = originalSlides.filter((p) => !deletedParts.has(p));
    const orderChanged = finalExistingOrder.length !== expectedExisting.length
      || finalExistingOrder.some((p, i) => p !== expectedExisting[i]);
    const slideMetaDirty = deletedParts.size > 0 || newEntries.length > 0 || orderChanged;
    report.slidesReordered = orderChanged;

    /* ---- 现有多张幻灯片文本/表格回写 ---- */
    const changedSlideData = new Map();
    for (let si = 0; si < originalSlides.length; si++) {
      const part = originalSlides[si];
      if (deletedParts.has(part)) continue;
      let snap = snapByPart.get(part) || null;
      if (!snap) {
        snap = snapEntries.find((s) => s && !s.deleted && !isNewEntry(s) && s.part == null && s.index === si) || null;
      }
      if (!snap) continue;
      const slideDoc = parseXml(files[part]);
      const slideChanged = processSlideDoc(slideDoc, snap, report, part);
      if (slideChanged) {
        changedSlideData.set(part, enc.encode(new XMLSerializer().serializeToString(slideDoc)));
        markChangedPart(part);
        report.slidesTouched++;
      }
    }

    /* ---- 幻灯片新增（复制/空白）与元数据 ---- */
    const newFileData = new Map();
    const deletedFileNames = new Set();
    let maxSlideNum = 0;
    for (const name of Object.keys(files)) {
      const m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(name);
      if (m) maxSlideNum = Math.max(maxSlideNum, Number(m[1]));
    }
    const nextSlidePart = () => { maxSlideNum += 1; return `ppt/slides/slide${maxSlideNum}.xml`; };

    let ctDoc = null;
    let ctDirty = false;
    const ensureCT = () => {
      if (!ctDoc) ctDoc = parseXml(files['[Content_Types].xml']);
      return ctDoc;
    };
    const addCTOverride = (partName, contentType) => {
      const doc = ensureCT();
      const root = doc.documentElement;
      const abs = partName.startsWith('/') ? partName : '/' + partName;
      for (const el of [...root.children]) {
        if (el.localName === 'Override' && el.getAttribute('PartName') === abs) return;
      }
      const o = doc.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
      o.setAttribute('PartName', abs);
      o.setAttribute('ContentType', contentType);
      root.appendChild(o);
      ctDirty = true;
    };
    const removeCTOverride = (partName) => {
      if (!files['[Content_Types].xml']) return;
      const doc = ensureCT();
      const abs = partName.startsWith('/') ? partName : '/' + partName;
      for (const el of [...doc.documentElement.children]) {
        if (el.localName === 'Override' && el.getAttribute('PartName') === abs) {
          doc.documentElement.removeChild(el);
          ctDirty = true;
        }
      }
    };

    let presRelsDirty = false;
    const ensurePresRels = () => {
      if (!presRelsDoc) {
        presRelsDoc = parseXml(enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PR}"></Relationships>`));
      }
      return presRelsDoc;
    };
    const nextPresRid = () => {
      const doc = ensurePresRels();
      let max = 0;
      for (const rel of descendants(doc, NS_PR, 'Relationship')) {
        const m = /^rId(\d+)$/.exec(rel.getAttribute('Id') || '');
        if (m) max = Math.max(max, Number(m[1]));
      }
      return `rId${max + 1}`;
    };
    const removePresRel = (rid) => {
      if (!rid) return;
      const doc = ensurePresRels();
      for (const rel of [...descendants(doc, NS_PR, 'Relationship')]) {
        if (rel.getAttribute('Id') === rid) {
          rel.parentNode.removeChild(rel);
          presRelsDirty = true;
        }
      }
    };
    const addPresRel = (rid, type, target) => {
      const doc = ensurePresRels();
      const rel = doc.createElementNS(NS_PR, 'Relationship');
      rel.setAttribute('Id', rid);
      rel.setAttribute('Type', type);
      rel.setAttribute('Target', target);
      doc.documentElement.appendChild(rel);
      presRelsDirty = true;
    };

    let maxSldId = 255;
    for (const el of descendants(presDoc, NS_P, 'sldId')) {
      const n = Number(el.getAttribute('id'));
      if (Number.isFinite(n) && n > maxSldId) maxSldId = n;
    }
    const pPrefix = prefixFor(presDoc, NS_P, 'p');
    const rPrefix = prefixFor(presDoc, NS_R, 'r');
    const newPlanEls = new Map();

    for (const item of finalPlan) {
      if (item.type !== 'new') continue;
      const entry = item.entry;
      const part = nextSlidePart();
      const relsPath = relsPathOf(part);
      let newSlideBytes;
      let newSlideDoc = null;
      let newRelsDoc = null;
      let duplicateSource = null;

      if (entry.duplicateOf != null) {
        let srcPart = entry.duplicateOf;
        if (typeof srcPart === 'number') srcPart = originalSlides[srcPart];
        if (typeof srcPart === 'string') {
          srcPart = srcPart.replace(/^\/+/, '');
          if (!files[srcPart]) {
            const alt = `ppt/${srcPart}`;
            if (files[alt]) srcPart = alt;
          }
        }
        if (!srcPart || !files[srcPart]) throw new Error('找不到要复制的幻灯片: ' + entry.duplicateOf);
        duplicateSource = srcPart;
        const srcRelsPath = relsPathOf(srcPart);
        if (files[srcRelsPath]) {
          const relDoc = parseXml(files[srcRelsPath]);
          for (const rel of [...descendants(relDoc, NS_PR, 'Relationship')]) {
            const t = rel.getAttribute('Type') || '';
            if (/\/notesSlide$/i.test(t) || /\/comments$/i.test(t) || /\/slideUpdateInfo$/i.test(t)) {
              rel.parentNode.removeChild(rel);
            }
          }
          newFileData.set(relsPath, enc.encode(new XMLSerializer().serializeToString(relDoc)));
        }
        if (Array.isArray(entry.shapes) && entry.shapes.length) {
          newSlideDoc = parseXml(files[srcPart]);
          processSlideDoc(newSlideDoc, entry, report, part);
          newSlideBytes = enc.encode(new XMLSerializer().serializeToString(newSlideDoc));
        } else {
          newSlideBytes = files[srcPart];
        }
      } else if (entry.newSlide === true) {
        const layoutPart = pickLayoutPart(entry, files, originalSlides);
        if (!layoutPart) throw new Error('找不到可用幻灯片版式，无法新建空白幻灯片');
        const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
        newSlideDoc = parseXml(enc.encode(xml));
        if (Array.isArray(entry.shapes) && entry.shapes.length) {
          processSlideDoc(newSlideDoc, entry, report, part, { allNewShapes: true });
        }
        newSlideBytes = enc.encode(new XMLSerializer().serializeToString(newSlideDoc));
        const relDoc = parseXml(enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PR}"></Relationships>`));
        const rel = relDoc.createElementNS(NS_PR, 'Relationship');
        rel.setAttribute('Id', 'rId1');
        rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout');
        rel.setAttribute('Target', relativePartTarget(part, layoutPart));
        relDoc.documentElement.appendChild(rel);
        newFileData.set(relsPath, enc.encode(new XMLSerializer().serializeToString(relDoc)));
      } else {
        continue;
      }

      newFileData.set(part, newSlideBytes);
      addCTOverride(part, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
      const rid = nextPresRid();
      addPresRel(rid, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide', relativePartTarget('ppt/presentation.xml', part));
      const sldEl = presDoc.createElementNS(NS_P, `${pPrefix}:sldId`);
      maxSldId += 1;
      sldEl.setAttribute('id', String(maxSldId));
      sldEl.setAttributeNS(NS_R, `${rPrefix}:id`, rid);
      newPlanEls.set(entry, sldEl);
      markChangedPart(part);
      report.slidesAdded++;
    }

    /* ---- 幻灯片删除 ---- */
    if (deletedParts.size) {
      const referencedByRemaining = new Set();
      for (const p of originalSlides) {
        if (deletedParts.has(p)) continue;
        const rp = relsPathOf(p);
        if (!files[rp]) continue;
        const rels = readRels(files, p);
        for (const rel of rels.values()) {
          if (rel.targetMode === 'External') continue;
          const t = getRelTarget(rels, p, rel.id);
          if (t) referencedByRemaining.add(t);
        }
      }
      for (const part of deletedParts) {
        const rid = ridByPart.get(part);
        removePresRel(rid);
        const relsPath = relsPathOf(part);
        const rels = files[relsPath] ? readRels(files, part) : new Map();
        const notesTargets = [];
        for (const rel of rels.values()) {
          if (/\/notesSlide$/i.test(rel.type) && rel.targetMode !== 'External') {
            const t = getRelTarget(rels, part, rel.id);
            if (t && files[t] && !referencedByRemaining.has(t)) notesTargets.push(t);
          }
        }
        deletedFileNames.add(part);
        deletedFileNames.add(relsPath);
        removeCTOverride(part);
        for (const notes of notesTargets) {
          deletedFileNames.add(notes);
          deletedFileNames.add(relsPathOf(notes));
          removeCTOverride(notes);
        }
        report.deletedParts.push(part);
        report.slidesDeleted++;
      }
    }

    /* ---- 重建 sldId 顺序 ---- */
    if (slideMetaDirty) {
      if (!sldIdLst) {
        const lst = presDoc.createElementNS(NS_P, `${pPrefix}:sldIdLst`);
        presDoc.documentElement.appendChild(lst);
      }
      const lst = descendants(presDoc, NS_P, 'sldIdLst')[0];
      for (const old of [...lst.children]) lst.removeChild(old);
      for (const item of finalPlan) {
        let el = null;
        if (item.type === 'existing') el = sldIdByPart.get(item.part);
        else el = newPlanEls.get(item.entry);
        if (el) lst.appendChild(el);
      }
      markChangedPart('ppt/presentation.xml');
    }
    if (presRelsDirty && presRelsDoc) markChangedPart(presRelsPath);
    if (ctDirty && ctDoc) markChangedPart('[Content_Types].xml');

    report.slides = finalPlan.length;
    if (!report.changedParts.length) {
      report.message = '没有检测到改动';
      return { bytes: null, report };
    }

    const replaceMap = new Map();
    for (const [p, data] of changedSlideData) replaceMap.set(p, data);
    for (const [p, data] of newFileData) replaceMap.set(p, data);
    if (slideMetaDirty) {
      replaceMap.set('ppt/presentation.xml', enc.encode(new XMLSerializer().serializeToString(presDoc)));
      if (presRelsDirty && presRelsDoc) replaceMap.set(presRelsPath, enc.encode(new XMLSerializer().serializeToString(presRelsDoc)));
      if (ctDirty && ctDoc) replaceMap.set('[Content_Types].xml', enc.encode(new XMLSerializer().serializeToString(ctDoc)));
    }

    const out = [];
    const emitted = new Set();
    for (const name of Object.keys(files)) {
      if (deletedFileNames.has(name)) continue;
      emitted.add(name);
      out.push({ name, data: replaceMap.has(name) ? replaceMap.get(name) : files[name] });
    }
    for (const [name, data] of replaceMap) {
      if (emitted.has(name)) continue;
      out.push({ name, data });
    }
    const bytes = await Zip.write(out);
    const bits = [];
    if (report.slidesAdded) bits.push(`新增 ${report.slidesAdded} 页`);
    if (report.slidesDeleted) bits.push(`删除 ${report.slidesDeleted} 页`);
    if (report.slidesReordered) bits.push('重排幻灯片');
    if (report.changedParts.some((p) => p.startsWith('ppt/slides/'))) {
      bits.push(`文本段修改 ${report.paragraphsChanged}、新增 ${report.paragraphsInserted}、删除 ${report.paragraphsDeleted}`);
    }
    if (report.shapesAdded) bits.push(`新增文本框 ${report.shapesAdded} 个`);
    if (report.shapesDeleted) bits.push(`删除形状 ${report.shapesDeleted} 个`);
    if (report.tableRowsAdded || report.tableRowsDeleted || report.tableColsAdded || report.tableColsDeleted) {
      bits.push(`表格 +${report.tableRowsAdded}行/-${report.tableRowsDeleted}行/+${report.tableColsAdded}列/-${report.tableColsDeleted}列`);
    }
    report.message = (bits.join('，') || `改动 ${report.changedParts.length} 个部件`)
      + (report.skipped.length ? `，跳过 ${report.skipped.length} 处` : '');
    return { bytes, report };
  }

  const api = {
    readPptx,
    patchPptx,
    renderPptxHtml,
    buildSnapshot,
    applyDomEdits,
    duplicateModelSlide,
    deleteModelSlide,
    moveModelSlide,
    addTableRow,
    deleteTableRow,
    addTableColumn,
    deleteTableColumn,
    _readParagraph: readParagraph,
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (typeof globalThis !== 'undefined') globalThis.MiniPptx = api;
})();
