/**
 * service.js — 统一交换服务
 *
 * 对外只暴露三个动作：import / export / patch，
 * 格式（docx / xlsx / pptx）作为参数，而不是拆成两套 API。
 */

import './engines/core.js';
import './engines/univer-bridge.js';
import './engines/patch.js';
import './engines/xlsx.js';
import './engines/pptx.js';

const core = () => {
  if (!globalThis.MiniDocCore) throw new Error('[ooxml] core 引擎未加载');
  return globalThis.MiniDocCore;
};

/**
 * 从字节流嗅探格式。
 * 不解析 zip（省一次解压）：OOXML 的部件文件名在 ZIP 头里是明文存的，
 * 直接扫 ASCII 就能认出来。
 */
export function detectFormat(bytes) {
  const head = new TextDecoder('latin1').decode(bytes.subarray(0, Math.min(bytes.length, 65536)));
  const tail = bytes.length > 65536
    ? new TextDecoder('latin1').decode(bytes.subarray(Math.max(0, bytes.length - 65536)))
    : '';
  const all = head + tail;
  if (all.includes('word/document.xml')) return 'docx';
  if (all.includes('xl/workbook.xml')) return 'xlsx';
  if (all.includes('ppt/presentation.xml')) return 'pptx';
  return null;
}

export class OoxmlExchangeService {
  constructor(config = {}) {
    this._config = config;
  }

  /* ---------------- 统一入口 ---------------- */

  /**
   * 读取文件为可编辑模型
   * @returns {{type, data, warnings}}
   */
  async importFile(bytes, ext) {
    const type = ext || detectFormat(bytes);
    if (type === 'docx') {
      const r = await core().Docx.import(bytes);
      return { type, data: { html: r.html, stats: r.stats }, warnings: r.warnings || [] };
    }
    if (type === 'xlsx') {
      const wb = await globalThis.MiniXlsx.readXlsx(bytes);
      return {
        type,
        data: {
          sheets: wb.sheets.map((s) => ({
            sheetId: s.sheetId,
            name: s.name,
            dimension: s.dimension,
            cells: [...s.cells.entries()].map(([ref, c]) => ({ ref, ...c })),
            merges: s.merges || [],
          })),
          styles: wb.styles,
        },
        warnings: [],
      };
    }
    if (type === 'pptx') {
      const model = await globalThis.MiniPptx.readPptx(bytes);
      const html = globalThis.MiniPptx.renderPptxHtml(model, { editable: false });
      return { type, data: { html, model, stats: model.stats }, warnings: [] };
    }
    throw new Error(`[ooxml] 不支持的格式: ${type}`);
  }

  /**
   * 保存到原文件（保真回写）——推荐路径
   * @returns {{type, bytes, report}}
   */
  async patchFile(bytes, snapshot, ext, opts = {}) {
    const type = ext || detectFormat(bytes);
    if (type === 'docx') {
      const { bytes: out, report } = await globalThis.MiniDocPatch.patchDocx(bytes, snapshot, opts);
      return { type, bytes: out, report };
    }
    if (type === 'xlsx') {
      const { bytes: out, report } = await globalThis.MiniXlsx.patchXlsx(bytes, snapshot, opts);
      return { type, bytes: out, report };
    }
    if (type === 'pptx') {
      const { bytes: out, report } = await globalThis.MiniPptx.patchPptx(bytes, snapshot, opts);
      return { type, bytes: out, report };
    }
    throw new Error(`[ooxml] 不支持的格式: ${type}`);
  }

  /**
   * 从零生成新文件
   * @returns {{type, bytes, warnings}}
   */
  async exportFile(data, ext) {
    if (ext === 'docx') {
      const r = await core().Docx.export(data);
      return { type: 'docx', bytes: r.bytes, warnings: r.warnings || [] };
    }
    if (ext === 'xlsx') {
      const bytes = await globalThis.MiniXlsx.buildXlsx(data);
      return { type: 'xlsx', bytes, warnings: [] };
    }
    if (ext === 'pptx') {
      throw new Error('[ooxml] pptx 不支持从零新建，仅支持基于原文件保真回写');
    }
    throw new Error(`[ooxml] 不支持的格式: ${ext}`);
  }

  /* ---------------- 具名快捷方式 ---------------- */

  importDocx(bytes) { return this.importFile(bytes, 'docx'); }
  importXlsx(bytes) { return this.importFile(bytes, 'xlsx'); }
  patchDocx(bytes, snapshot, o) { return this.patchFile(bytes, snapshot, 'docx', o); }
  importPptx(bytes) { return this.importFile(bytes, 'pptx'); }
  patchXlsx(bytes, snapshot, o) { return this.patchFile(bytes, snapshot, 'xlsx', o); }
  patchPptx(bytes, snapshot, o) { return this.patchFile(bytes, snapshot, 'pptx', o); }
  exportDocx(rootEl, o) { return this.exportFile(rootEl, 'docx', o); }
  exportXlsx(workbook) { return this.exportFile(workbook, 'xlsx'); }

  /* ---------------- 视图层辅助 ---------------- */

  /** Univer 文档快照 → HTML（预览用） */
  snapshotToHtml(doc) {
    return globalThis.MiniDocBridge.snapshotToHtml(doc);
  }
}

/** 不依赖 Univer 的独立实例，Node / 浏览器直接可用 */
export function createOoxmlExchange(config) {
  return new OoxmlExchangeService(config);
}