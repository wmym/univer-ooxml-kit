/** 子路径入口：只关心 docx 时引这个，体积更小 */
import './engines/core.js';
import './engines/univer-bridge.js';
import './engines/patch.js';
import { OoxmlExchangeService } from './service.js';

export { OoxmlExchangeService };

export const docx = {
  import: (bytes) => new OoxmlExchangeService().importFile(bytes, 'docx'),
  patch: (bytes, snapshot, opts) => new OoxmlExchangeService().patchFile(bytes, snapshot, 'docx', opts),
  export: (rootEl, opts) => new OoxmlExchangeService().exportFile(rootEl, 'docx', opts),
  snapshotToHtml: (snap) => globalThis.MiniDocBridge.snapshotToHtml(snap),
};
