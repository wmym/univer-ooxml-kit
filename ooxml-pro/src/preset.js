/**
 * preset.js — 按 Univer 的 preset 约定打包
 *
 *   import { UniverOoxmlPreset } from '@xxx/ooxml-pro/preset';
 *   univer.registerPlugin(...UniverOoxmlPreset.plugins);
 */
import { UniverOoxmlExchangePlugin } from './plugin.js';

export const UniverOoxmlPreset = {
  plugins: [UniverOoxmlExchangePlugin],
};

/** 只要 docx 能力 */
export const UniverDocxPreset = {
  plugins: [UniverOoxmlExchangePlugin],
  formats: ['docx'],
};

/** 只要 xlsx 能力 */
export const UniverXlsxPreset = {
  plugins: [UniverOoxmlExchangePlugin],
  formats: ['xlsx'],
};

/** 只要 pptx 能力 */
export const UniverPptxPreset = {
  plugins: [UniverOoxmlExchangePlugin],
  formats: ['pptx'],
};

export default UniverOoxmlPreset;
