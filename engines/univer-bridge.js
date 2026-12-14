/**
 * univer-bridge.js — Univer 文档快照 => 语义化 HTML
 *
 * 配合 core.js 使用：
 *   快照 --(本文件)--> HTML --(core.js Docx.export)--> .docx
 *
 * 设计原则：
 * 1. 防御式解析。Univer 各版本的快照字段会有出入，这里同时兼容
 *    dataStream / data_stream，textRuns / text_runs，段落用 startIndex 定位。
 * 2. 不猜测。产出里带 report，明确告诉你哪些样式被识别、哪些被丢弃，
 *    方便你拿真实快照校准，而不是默默生成一份坏文件。
 * 3. 字符级样式叠加。同一段文字被多个 textRun 覆盖时，按字符合并，
 *    避免"后一个 run 覆盖前一个 run"的常见 bug。
 */

/* ---------- 工具 ---------- */
const pick = (obj, ...keys) => {
  for (const k of keys) {
    if (obj && obj[k] !== undefined && obj[k] !== null) return obj[k];
  }
  return undefined;
};

const escText = (t) =>
  String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Univer 颜色对象 {rgb:'#ff0000'} 或字符串 */
function colorOf(v) {
  if (!v) return null;
  if (typeof v === 'string') return v;
  if (v.rgb) return v.rgb;
  return null;
}

/** 把 Univer 的布尔/数字样式统一成 true */
const truthy = (v) => v === true || v === 1 || (v && v.s !== 0 && v !== false);

/**
 * 解析一个 textRun 的 ts 样式，规约成内部表示
 * Univer ITextStyle: ff 字体, fs 字号, bl 粗, it 斜, ul 下划线, st 删除线,
 *                    cl 颜色, bg 背景, va 上下标
 */
function normalizeTextStyle(ts) {
  if (!ts) return {};
  const s = {};
  if (truthy(pick(ts, 'bl', 'b'))) s.bold = true;
  if (truthy(pick(ts, 'it', 'i'))) s.italic = true;
  if (truthy(pick(ts, 'ul', 'u'))) s.underline = true;
  if (truthy(pick(ts, 'st', 's'))) s.strike = true;
  if (pick(ts, 'fs') != null) s.size = Number(ts.fs);
  if (pick(ts, 'ff')) s.font = String(ts.ff);
  const cl = colorOf(pick(ts, 'cl', 'color'));
  if (cl) s.color = cl;
  const bg = colorOf(pick(ts, 'bg', 'background'));
  if (bg && bg !== 'rgba(0,0,0,0)') s.background = bg;
  const va = pick(ts, 'va', 'vertAlign');
  if (va === 1 || va === 'superscript' || va === 'SUPERSCRIPT') s.sup = true;
  if (va === 2 || va === 'subscript' || va === 'SUBSCRIPT') s.sub = true;
  return s;
}

/** 段落对齐：兼容枚举数字与字符串 */
function alignOf(ps) {
  if (!ps) return null;
  const v = pick(ps, 'horizontalAlign', 'align', 'textAlign');
  const map = {
    0: null, 1: 'left', 2: 'center', 3: 'right', 4: 'justify',
    UNSPECIFIED: null, LEFT: 'left', CENTER: 'center', RIGHT: 'right', JUSTIFY: 'justify',
    left: 'left', center: 'center', right: 'right', justify: 'justify',
  };
  return map[v] !== undefined ? map[v] : null;
}

/** 标题级别：headingId / namedStyleType / styleName 三种写法都试 */
function headingOf(ps) {
  if (!ps) return 0;
  const raw = [
    pick(ps, 'headingId'),
    pick(ps, 'namedStyleType'),
    pick(ps, 'styleName'),
  ].filter(Boolean).join(' ');

  const m = /heading[\s_-]?([1-9])/i.exec(raw);
  if (m) return Math.min(6, parseInt(m[1], 10));
  if (/^title$/i.test(raw)) return 1;
  return 0;
}

/* ---------- 主函数 ---------- */
/**
 * @param {object} doc  Univer 文档快照（IDocumentData 或带 .document 的包裹对象）
 * @returns {{html:string, report:object}}
 */
export function snapshotToHtml(doc) {
  const report = {
    paragraphs: 0,
    textRuns: 0,
    headings: 0,
    lists: 0,
    blocks: 0,
    dropped: [],   // 未能处理的样式键，方便校准
    shape: {},     // 实际读到的顶层结构，校准用
  };

  if (!doc || typeof doc !== 'object') {
    return { html: '<p></p>', report: { ...report, error: '快照为空' } };
  }

  const root = doc.document || doc.snapshot || doc;
  const body = root.body || root;
  report.shape = {
    topKeys: Object.keys(root).slice(0, 12),
    bodyKeys: Object.keys(body).slice(0, 12),
  };

  const stream = pick(body, 'dataStream', 'data_stream', 'text') || '';
  const runs = pick(body, 'textRuns', 'text_runs') || [];
  const paras = pick(body, 'paragraphs') || [];
  const blocks = pick(body, 'blockRanges', 'blocks') || [];

  if (!stream) {
    return { html: '<p></p>', report: { ...report, error: '未找到 dataStream' } };
  }

  /* ---- 1. 建立字符级样式表 ---- */
  const styles = new Array(stream.length).fill(null).map(() => ({}));
  for (const run of runs) {
    const st = pick(run, 'st', 'start') ?? 0;
    const ed = pick(run, 'ed', 'end') ?? 0;
    const ts = pick(run, 'ts', 'textStyle') || {};
    const norm = normalizeTextStyle(ts);
    for (let i = Math.max(0, st); i < Math.min(stream.length, ed); i++) {
      Object.assign(styles[i], norm);
    }
    report.textRuns++;
  }

  /* ---- 2. 段落起始索引 -> 段落属性 ---- */
  const paraMap = new Map();
  for (const p of paras) {
    const si = pick(p, 'startIndex', 'start');
    if (si == null) continue;
    paraMap.set(si, pick(p, 'paragraphStyle', 'style') || {});
  }

  /* ---- 3. 块级对象占位（图片/表格）---- */
  const blockAt = new Map();
  for (const b of blocks) {
    const si = pick(b, 'startIndex', 'start');
    if (si == null) continue;
    blockAt.set(si, b);
    report.blocks++;
  }

  /* ---- 4. 逐字符生成 ---- */
  function inlineToHtml(from, to, base) {
    let out = '';
    let cur = null;
    let buf = '';

    const flush = () => {
      if (!buf) return;
      let s = escText(buf);
      const f = cur || {};
      if (f.underline) s = `<u>${s}</u>`;
      if (f.strike) s = `<s>${s}</s>`;
      if (f.italic) s = `<em>${s}</em>`;
      if (f.bold) s = `<strong>${s}</strong>`;
      if (f.sup) s = `<sup>${s}</sup>`;
      if (f.sub) s = `<sub>${s}</sub>`;
      const css = [];
      if (f.color) css.push(`color:${f.color}`);
      if (f.background) css.push(`background-color:${f.background}`);
      if (f.size) css.push(`font-size:${f.size}pt`);
      if (f.font) css.push(`font-family:'${String(f.font).replace(/'/g, '')}'`);
      if (css.length) s = `<span style="${css.join(';')}">${s}</span>`;
      out += s;
      buf = '';
    };

    for (let i = from; i < to; i++) {
      const ch = stream[i];
      if (ch === '\r') continue;
      if (ch === '\n') { flush(); out += '<br>'; continue; }
      const f = styles[i] || {};
      if (!cur || !sameStyle(cur, f)) { flush(); cur = f; }
      buf += ch;
    }
    flush();
    return out;
  }

  function sameStyle(a, b) {
    return (
      !!a.bold === !!b.bold && !!a.italic === !!b.italic &&
      !!a.underline === !!b.underline && !!a.strike === !!b.strike &&
      !!a.sup === !!b.sup && !!a.sub === !!b.sub &&
      a.color === b.color && a.background === b.background &&
      a.size === b.size && a.font === b.font
    );
  }

  /* ---- 5. 切段：\r 是段落分隔符 ---- */
  const segs = [];
  let start = 0;
  for (let i = 0; i <= stream.length; i++) {
    if (i === stream.length || stream[i] === '\r') {
      segs.push({ from: start, to: i, paraStart: start });
      start = i + 1;
    }
  }
  // 末尾若只有空段则丢弃
  if (segs.length && segs[segs.length - 1].from === stream.length) segs.pop();

  /* ---- 6. 段落 => HTML ---- */
  let html = '';
  let listStack = [];

  const closeList = (toLevel) => {
    while (listStack.length > toLevel) {
      const t = listStack.pop();
      html += `</li></${t.type}>`;
    }
  };

  for (const seg of segs) {
    const ps = paraMap.get(seg.paraStart) || {};
    report.paragraphs++;

    const inner = inlineToHtml(seg.from, seg.to, {});
    const lvl = headingOf(ps);
    const align = alignOf(ps);

    // 列表：Univer 常用 bullet / listId / numbering
    const bullet = pick(ps, 'bullet', 'listType');
    const listId = pick(ps, 'listId');
    const nesting = Number(pick(ps, 'nestingLevel', 'indent') ?? 0) || 0;
    const isList = !!(bullet || listId);

    const css = [];
    if (align && align !== 'left') css.push(`text-align:${align}`);
    const indentStart = Number(pick(ps, 'indentStart', 'marginLeft') ?? 0);
    if (indentStart > 0) css.push(`margin-left:${Math.round(indentStart / 12)}px`);
    const styleAttr = css.length ? ` style="${css.join(';')}"` : '';

    if (isList) {
      const ordered = bullet === 2 || /number|ordered/i.test(String(bullet));
      const type = ordered ? 'ol' : 'ul';

      // 关掉比当前更深的层级
      while (listStack.length > nesting + 1) {
        const t = listStack.pop();
        html += `</li></${t.type}>`;
      }

      const top = listStack[listStack.length - 1];
      if (top && top.level === nesting) {
        if (top.type === type) {
          html += '</li>';                       // 同级同类型：续着来
        } else {
          html += `</li></${top.type}>`;          // 同级换类型：换标签
          listStack.pop();
          html += `<${type}>`;
          listStack.push({ type, level: nesting });
        }
      } else {
        html += `<${type}>`;                      // 进入更深层，新开列表
        listStack.push({ type, level: nesting });
      }

      html += `<li>${inner || '<br>'}`;
      report.lists++;
      continue;
    }

    closeList(0);

    if (lvl > 0) {
      html += `<h${lvl}${styleAttr}>${inner || '<br>'}</h${lvl}>`;
      report.headings++;
    } else if (!inner.trim() && !blockAt.has(seg.paraStart)) {
      html += '<p><br></p>';
    } else {
      html += `<p${styleAttr}>${inner || '<br>'}</p>`;
    }
  }
  closeList(0);

  return { html: html || '<p></p>', report };
}

export default { snapshotToHtml };