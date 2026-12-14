/** 子路径入口：只关心 xlsx 时引这个 */
import './engines/core.js';
import './engines/xlsx.js';
import { OoxmlExchangeService } from './service.js';

export { OoxmlExchangeService };

export const xlsx = {
  import: (bytes) => new OoxmlExchangeService().importFile(bytes, 'xlsx'),
  patch: (bytes, snapshot, opts) => new OoxmlExchangeService().patchFile(bytes, snapshot, 'xlsx', opts),
  build: (workbook) => new OoxmlExchangeService().exportFile(workbook, 'xlsx'),
};

/** 地址工具，上层拼 cellData 时常用 */
export const ref = {
  toRC: (r) => globalThis.MiniXlsx.refToRC(r),
  fromRC: (r, c) => globalThis.MiniXlsx.rcToRef(r, c),
  colToNum: (s) => globalThis.MiniXlsx.colToNum(s),
  numToCol: (n) => globalThis.MiniXlsx.numToCol(n),
};
