/**
 * patch.js — 在原 docx 上做「文本级差分回写」
 *
 * 目标：改文字不改排版。
 *   原始 docx 里除被改动的字符之外，一切字节原样保留：
 *   样式表、页眉页脚、图片、表格、编号、批注锚点、分节符、主题……
 *
 * 做法：
 *   1. 解包原 docx，只取 word/document.xml，其余部件字节级原样带回
 *   2. 把正文段落与 Univer 快照段落做「段落级 LCS 对齐」
 *   3. 对齐上的段落，做「字符级 LCS 差分」，只动变化的字符
 *   4. 未变化的字保留原 run 的 rPr；新增的字继承相邻字的格式
 *   5. 重新序列化 document.xml，其余部件不动，重新打包
 *
 * 保真边界（会明确写进 report，不静默吞掉）：
 *   - 段落含超链接/域/公式/图形时，若文本有变，标记 skipped 不硬改
 *   - 段落级增删可以处理，但新段落只能克隆相邻段落的段落格式
 */

(function () {
  const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  function getZip() {
    if (globalThis.MiniDocCore && globalThis.MiniDocCore.Zip) return globalThis.MiniDocCore.Zip;
    try {
      return require('./core.js').Zip;
    } catch (e) {
      throw new Error('patch.js 依赖 core.js 的 Zip 实现');
    }
  }

  /* ---------- 字符级 LCS ---------- */
  function lcsOps(a, b) {
    const n = a.length, m = b.length;
    if (!n) return m ? [{ op: 'ins', a0: 0, a1: 0, b0: 0, b1: m }] : [];
    if (!m) return [{ op: 'del', a0: 0, a1: n, b0: 0, b1: 0 }];
    // 二次规模过大时退化为整段替换，避免卡死
    if (n * m > 4_000_000) {
      return [
        { op: 'del', a0: 0, a1: n, b0: 0, b1: 0 },
        { op: 'ins', a0: n, a1: n, b0: 0, b1: m },
      ];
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

    // 合并相邻同类操作
    const out = [];
    for (const o of raw) {
      const last = out[out.length - 1];
      if (last && last.op === o.op && last.a1 === o.a0 && last.b1 === o.b0) {
        last.a1 = o.a1; last.b1 = o.b1;
      } else out.push({ ...o });
    }
    return out;
  }

  /**
   * 把紧邻的「删除块 + 插入块」配对成「替换」。
   * 否则整句改写会被误判成删一段、建一段，新段落只能克隆邻居格式，
   * 原本的行内格式（加粗/颜色）就丢了。
   */
  function pairReplace(ops) {
    const out = [];
    let i = 0;
    while (i < ops.length) {
      const o = ops[i];
      const nx = ops[i + 1];
      if (o.op === 'del' && nx && nx.op === 'ins') {
        const dn = o.a1 - o.a0;
        const nn = nx.b1 - nx.b0;
        const k = Math.min(dn, nn);
        for (let t = 0; t < k; t++) {
          out.push({ op: 'rep', a0: o.a0 + t, a1: o.a0 + t + 1, b0: nx.b0 + t, b1: nx.b0 + t + 1 });
        }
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

  /* ---------- 段落文本提取 ---------- */
  function paragraphText(p) {
    let s = '';
    for (const t of p.getElementsByTagNameNS(NS_W, 't')) s += t.textContent;
    return s;
  }

  function isSimpleParagraph(p) {
    for (const c of p.children) {
      const nm = c.localName;
      if (nm === 'pPr' || nm === 'proofErr' || nm === 'bookmarkStart' || nm === 'bookmarkEnd') continue;
      if (nm !== 'r') return false;              // hyperlink / fldSimple / smartTag 一律算复杂
      for (const rc of c.children) {
        const rn = rc.localName;
        if (rn === 'rPr' || rn === 't' || rn === 'tab' || rn === 'br' || rn === 'noBreakHyphen') continue;
        return false;                            // drawing / object / instrText 等
      }
    }
    return true;
  }

  /* ---------- 把一个段落拆成字符 + 格式 ---------- */
  function charsOf(p) {
    const chars = [];
    for (const r of p.children) {
      if (r.localName !== 'r') continue;
      const rPr = null || r.children.length ? firstChildEl(r, 'rPr') : null;
      for (const c of r.children) {
        const nm = c.localName;
        if (nm === 'rPr') continue;
        if (nm === 't') {
          for (const ch of c.textContent) chars.push({ ch, rPr });
        } else if (nm === 'tab') {
          chars.push({ ch: '\t', rPr, kind: 'tab' });
        } else if (nm === 'br') {
          chars.push({ ch: '\n', rPr, kind: 'br' });
        } else if (nm === 'noBreakHyphen') {
          chars.push({ ch: '-', rPr });
        }
      }
    }
    return chars;
  }

  function firstChildEl(el, name) {
    for (const c of el.children) if (c.localName === name) return c;
    return null;
  }

  /* ---------- 把新字符序列写回段落 ---------- */
  function rewriteParagraph(p, newChars, xmlPrefix) {
    const doc = p.ownerDocument;
    const runs = [...p.children].filter((c) => c.localName === 'r');
    if (!runs.length && newChars.length) {
      const r = doc.createElementNS(NS_W, `${xmlPrefix}:r`);
      p.appendChild(r);
      runs.push(r);
    }
    const template = runs[0];
    if (!template) return;

    // 按 rPr 分组
    const groups = [];
    for (const c of newChars) {
      const last = groups[groups.length - 1];
      if (last && last.rPr === c.rPr && last.kind === c.kind) last.chars.push(c);
      else groups.push({ rPr: c.rPr, kind: c.kind, chars: [c] });
    }

    // 生成新 run
    const newRuns = groups.map((g) => {
      const r = doc.createElementNS(NS_W, `${xmlPrefix}:r`);
      for (const a of template.attributes) r.setAttribute(a.name, a.value);
      if (g.rPr) r.appendChild(g.rPr.cloneNode(true));
      // 拆出换行/制表符
      let buf = '';
      const flushText = () => {
        if (!buf) return;
        const t = doc.createElementNS(NS_W, `${xmlPrefix}:t`);
        t.setAttribute('xml:space', 'preserve');
        t.textContent = buf;
        r.appendChild(t);
        buf = '';
      };
      for (const c of g.chars) {
        if (c.kind === 'br') { flushText(); r.appendChild(doc.createElementNS(NS_W, `${xmlPrefix}:br`)); }
        else if (c.kind === 'tab') { flushText(); r.appendChild(doc.createElementNS(NS_W, `${xmlPrefix}:tab`)); }
        else buf += c.ch;
      }
      flushText();
      return r;
    });

    // 用第一颗 run 的位置插入新 runs，其余旧 run 删除
    const anchor = template;
    for (const r of newRuns) p.insertBefore(r, anchor);
    for (const r of runs) p.removeChild(r);
  }

  /** 段内出现最多的那种格式（按覆盖字符数），整段改写时用它兜底，避免被上一段格式带跑 */
  function dominantRPr(chars) {
    const tally = new Map();
    for (const c of chars) {
      const k = c.rPr ? c.rPr.outerHTML : '__none__';
      tally.set(k, (tally.get(k) || 0) + 1);
    }
    let best = null, bestN = -1;
    for (const [k, n] of tally) if (n > bestN) { bestN = n; best = k; }
    // 主导格式就是「无格式」时，必须返回 null，不能拿某个 run 的格式顶上
    if (best === '__none__') return null;
    if (!best) return null;
    return chars.find((c) => c.rPr && c.rPr.outerHTML === best)?.rPr || null;
  }

  /**
   * 把目标文本写进段落。
   * 局部编辑 → 逐字继承邻居格式（保留原有混排）
   * 整段改写 → 统一用主导格式，否则新文字会被上一种格式整段染色
   */
  function applyTextToParagraph(p, target, xmlPrefix) {
    const chars = charsOf(p);
    const oldStr = chars.map((c) => c.ch).join('');
    const ops = lcsOps([...oldStr], [...target]);
    const eqChars = ops.filter((o) => o.op === 'eq').reduce((s, o) => s + (o.a1 - o.a0), 0);
    const ratio = eqChars / Math.max(oldStr.length, target.length, 1);

    if (ratio < 0.5) {
      const base = dominantRPr(chars);
      const flat = [...target].map((ch) => ({ ch, rPr: base }));
      rewriteParagraph(p, flat, xmlPrefix);
      return { mode: 'rewrite', ratio: +ratio.toFixed(2) };
    }
    rewriteParagraph(p, applyOps(chars, target, ops), xmlPrefix);
    return { mode: 'patch', ratio: +ratio.toFixed(2) };
  }

  /* ---------- 主函数 ---------- */
  async function patchDocx(originalBytes, snapshot, opts = {}) {
    const Zip = getZip();
    const report = {
      paragraphs: 0,
      matched: 0,
      changed: 0,
      skipped: [],        // 复杂段落但文本有变
      inserted: 0,
      deleted: 0,
      tables: 0,
      tableCellsChanged: 0,
      matchRate: 0,
      ok: true,
      message: '',
    };

    const files = await Zip.read(originalBytes);
    const dec = new TextDecoder('utf-8');
    const enc = new TextEncoder();

    if (!files['word/document.xml']) throw new Error('不是有效的 docx：缺少 word/document.xml');

    // 只解析、只回写 document.xml
    const xmlStr = dec.decode(files['word/document.xml']);
    const doc = new DOMParser().parseFromString(xmlStr, 'application/xml');

    const parseErr = doc.getElementsByTagName('parsererror');
    if (parseErr && parseErr.length) throw new Error('document.xml 解析失败');

    const xmlPrefix = doc.documentElement.prefix || 'w';
    const body = doc.getElementsByTagNameNS(NS_W, 'body')[0];
    if (!body) throw new Error('缺少 w:body');

    // 正文段落（排除表格内部的段落，表格整体不动）
    const allP = [...body.getElementsByTagNameNS(NS_W, 'p')];
    const bodyP = allP.filter((p) => {
      let n = p.parentNode;
      while (n && n !== body) {
        if (n.localName === 'tbl') return false;
        n = n.parentNode;
      }
      return true;
    });

    /* ---- 快照段落 ---- */
    const root = snapshot.document || snapshot.snapshot || snapshot;
    const sbody = root.body || root;
    const stream = sbody.dataStream || sbody.data_stream || '';
    const newTexts = [];
    {
      let cur = '';
      for (let i = 0; i < stream.length; i++) {
        const ch = stream[i];
        if (ch === '\r') { newTexts.push(cur); cur = ''; continue; }
        if (ch === '\n') { cur += '\n'; continue; }
        // 过滤掉块占位符等控制字符
        if (ch.charCodeAt(0) < 0x20) continue;
        cur += ch;
      }
      if (cur) newTexts.push(cur);
    }

    const origTexts = bodyP.map(paragraphText);

    /* ---- 段落级对齐 ---- */
    let aligns;
    if (origTexts.length === newTexts.length) {
      aligns = origTexts.map((_, i) => ({ op: 'eq', a0: i, a1: i + 1, b0: i, b1: i + 1 }));
    } else {
      aligns = pairReplace(lcsOps(origTexts, newTexts));
    }

    const matchedPairs = aligns
      .filter((o) => o.op === 'eq' || o.op === 'rep')
      .reduce((s, o) => s + (o.a1 - o.a0), 0);
    const total = Math.max(origTexts.length, newTexts.length) || 1;
    report.matchRate = +(matchedPairs / total).toFixed(3);
    report.paragraphs = bodyP.length;

    if (report.matchRate < (opts.minMatch ?? 0.5)) {
      report.ok = false;
      report.message = `段落对齐率仅 ${(report.matchRate * 100).toFixed(0)}%，结构差异过大，建议走全量重新生成`;
      return { bytes: null, report };
    }

    /* ---- 逐段处理 ---- */
    const origEls = [...bodyP];
    let anchorEl = null;   // 上一次落位的段落元素，插入时以它为模板与锚点

    for (const o of aligns) {
      if (o.op === 'eq' || o.op === 'rep') {
        const last = o.op === 'rep' ? o.a1 : o.a1;
        for (let k = 0; k < o.a1 - o.a0; k++) {
          const idx = o.a0 + k;
          const p = origEls[idx];
          const target = newTexts[o.b0 + k] ?? '';
          const old = origTexts[idx];
          if (!p) continue;
          if (target === old) { anchorEl = p; continue; }

          if (!isSimpleParagraph(p)) {
            report.skipped.push({ index: idx, reason: '段落含超链接/域/图形，文本已变但未改动' });
            anchorEl = p;
            continue;
          }
          const check = charsOf(p).map((c) => c.ch).join('');
          if (check !== old) {
            report.skipped.push({ index: idx, reason: '含非文本 run' });
            anchorEl = p;
            continue;
          }
          const r = applyTextToParagraph(p, target, xmlPrefix);
          report.matched++;
          report.changed++;
          if (r.mode === 'rewrite') report.rewritten = (report.rewritten || 0) + 1;
          anchorEl = p;
        }
      } else if (o.op === 'del') {
        for (let k = o.a0; k < o.a1; k++) {
          const p = origEls[k];
          if (p && p.parentNode) { p.parentNode.removeChild(p); report.deleted++; }
          if (anchorEl === p) anchorEl = null;
        }
      } else if (o.op === 'ins') {
        for (let k = o.b0; k < o.b1; k++) {
          const text = newTexts[k] ?? '';
          if (!text.trim()) continue;
          const tpl = anchorEl || origEls[o.a0] || origEls[origEls.length - 1];
          if (!tpl || !tpl.parentNode) continue;
          const clone = tpl.cloneNode(true);
          for (const c of [...clone.children]) {
            if (c.localName !== 'pPr') clone.removeChild(c);
          }
          const rEl = doc.createElementNS(NS_W, `${xmlPrefix}:r`);
          const tEl2 = doc.createElementNS(NS_W, `${xmlPrefix}:t`);
          tEl2.setAttribute('xml:space', 'preserve');
          tEl2.textContent = text;
          rEl.appendChild(tEl2);
          clone.appendChild(rEl);
          // 有锚点就插在锚点之后，否则插在模板之前
          if (anchorEl) anchorEl.parentNode.insertBefore(clone, anchorEl.nextSibling);
          else tpl.parentNode.insertBefore(clone, tpl);
          anchorEl = clone;
          report.inserted++;
        }
      }
    }

    /* ---- 表格单元格文本（可选 snapshot.tables）---- */
    const snapTables = Array.isArray(snapshot.tables) ? snapshot.tables : [];
    const xmlTables = [...body.getElementsByTagNameNS(NS_W, 'tbl')];
    report.tables = xmlTables.length;
    for (let ti = 0; ti < Math.min(snapTables.length, xmlTables.length); ti++) {
      const tbl = xmlTables[ti];
      const snapTable = snapTables[ti];
      const snapRows = normalizeTableRows(snapTable);
      if (!snapRows) continue;
      const rows = [...tbl.children].filter((c) => c.localName === 'tr');
      if (rows.length !== snapRows.length) {
        report.skipped.push({ table: ti, reason: '表格行数与快照不一致，未改动' });
        continue;
      }
      for (let ri = 0; ri < rows.length; ri++) {
        const cells = [...rows[ri].children].filter((c) => c.localName === 'tc');
        const snapCells = snapRows[ri];
        if (!snapCells || cells.length !== snapCells.length) {
          report.skipped.push({ table: ti, row: ri, reason: '表格列数与快照不一致，未改动' });
          continue;
        }
        for (let ci = 0; ci < cells.length; ci++) {
          const targetParas = normalizeCellParagraphs(snapCells[ci]);
          if (!targetParas) continue;
          const paras = [...cells[ci].children].filter((c) => c.localName === 'p');
          if (paras.length !== targetParas.length) {
            report.skipped.push({ table: ti, row: ri, cell: ci, reason: '单元格段落数与快照不一致，未改动' });
            continue;
          }
          let cellChanged = false;
          for (let pi = 0; pi < paras.length; pi++) {
            const p = paras[pi];
            const old = paragraphText(p);
            const target = targetParas[pi] ?? '';
            if (old === target) continue;
            if (!isSimpleParagraph(p)) {
              report.skipped.push({ table: ti, row: ri, cell: ci, reason: '单元格段落含复杂内容，未改动' });
              continue;
            }
            const check = charsOf(p).map((c) => c.ch).join('');
            if (check !== old) {
              report.skipped.push({ table: ti, row: ri, cell: ci, reason: '单元格段落含非文本 run' });
              continue;
            }
            applyTextToParagraph(p, target, xmlPrefix);
            report.matched++;
            report.changed++;
            report.tableCellsChanged++;
            cellChanged = true;
          }
          void cellChanged;
        }
      }
    }

    /* ---- 其余部件字节级原样带回 ---- */
    if (report.changed === 0 && report.inserted === 0 && report.deleted === 0 && report.tableCellsChanged === 0) {
      report.message = '无变化';
      return { bytes: null, report };
    }
    const outFiles = [];
    for (const name of Object.keys(files)) {
      if (name === 'word/document.xml') continue;
      outFiles.push({ name, data: files[name] });
    }
    outFiles.push({
      name: 'word/document.xml',
      data: enc.encode(new XMLSerializer().serializeToString(doc)),
    });

    const bytes = await Zip.write(outFiles);
    report.message = `改动 ${report.changed} 段（含表格单元格 ${report.tableCellsChanged} 处），新增 ${report.inserted} 段，删除 ${report.deleted} 段`;
    return { bytes, report };
  }

  function normalizeTableRows(table) {
    if (!table) return null;
    let rows = Array.isArray(table) ? table : (table.rows || table.cells);
    if (!Array.isArray(rows)) return null;
    return rows.map((row) => {
      if (Array.isArray(row)) return row;
      if (row && Array.isArray(row.cells)) return row.cells;
      return null;
    });
  }

  function normalizeCellParagraphs(cell) {
    if (cell == null) return null;
    if (typeof cell === 'string') return cell.split('\n');
    if (Array.isArray(cell)) return cell.map((p) => typeof p === 'string' ? p : (p && p.text != null ? String(p.text) : ''));
    if (typeof cell === 'object') {
      if (Array.isArray(cell.paragraphs)) {
        return cell.paragraphs.map((p) => typeof p === 'string' ? p : (p && p.text != null ? String(p.text) : ''));
      }
      if (typeof cell.text === 'string') return cell.text.split('\n');
    }
    return null;
  }

  /* ---------- 应用差分：把新字符贴回原格式 ---------- */
  function applyOps(oldChars, newText, ops) {
    const out = [];
    for (const o of ops) {
      if (o.op === 'eq') {
        for (let k = o.a0; k < o.a1; k++) out.push({ ...oldChars[k] });
      } else if (o.op === 'ins') {
        for (let k = o.b0; k < o.b1; k++) {
          out.push({ ch: newText[k], rPr: null, inherit: true });
        }
      }
    }
    // 新增字符继承邻居格式
    for (let k = 0; k < out.length; k++) {
      if (!out[k].inherit) continue;
      let src = null;
      for (let t = k - 1; t >= 0; t--) if (!out[t].inherit) { src = out[t]; break; }
      if (!src) for (let t = k + 1; t < out.length; t++) if (!out[t].inherit) { src = out[t]; break; }
      out[k].rPr = src ? src.rPr : (oldChars[0] ? oldChars[0].rPr : null);
      out[k].kind = src ? src.kind : undefined;
      out[k].inherit = false;
    }
    return out;
  }

  const api = { patchDocx, _lcsOps: lcsOps };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (typeof globalThis !== 'undefined') globalThis.MiniDocPatch = api;
})();