/** 子路径入口：只关心 pptx 时引这个 */
import './engines/core.js';
import './engines/pptx.js';
import { OoxmlExchangeService } from './service.js';

export { OoxmlExchangeService };

export const pptx = {
  import: (bytes) => new OoxmlExchangeService().importFile(bytes, 'pptx'),
  patch: (bytes, snapshot, opts) => new OoxmlExchangeService().patchFile(bytes, snapshot, 'pptx', opts),
  read: (bytes) => globalThis.MiniPptx.readPptx(bytes),
  renderHtml: (model, opts) => globalThis.MiniPptx.renderPptxHtml(model, opts),
  buildSnapshot: (model) => globalThis.MiniPptx.buildSnapshot(model),
  applyDomEdits: (model, rootEl) => globalThis.MiniPptx.applyDomEdits(model, rootEl),
};
