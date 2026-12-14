/**
 * plugin.js — Univer 插件形态
 *
 * 照 Univer Pro 的插件约定来写，所以可以直接：
 *   import { UniverOoxmlExchangePlugin } from '@xxx/ooxml-pro';
 *   univer.registerPlugin(UniverOoxmlExchangePlugin);
 *
 * 不依赖 @univerjs/core，没装 Univer 也能单独 new 出来用。
 */

import { OoxmlExchangeService } from './service.js';

export class UniverOoxmlExchangePlugin {
  /** Univer 用这个名字做插件去重，别改 */
  static pluginName = 'univer.ooxml.exchange';

  /** PluginType：1 = 普通插件 */
  static type = 1;

  constructor(config = {}, injector = null) {
    this._config = config;
    this._injector = injector;
    this._service = null;
  }

  /** 插件加载时：把 service 注册进依赖容器，供 univer.createInstance() 取用 */
  onStarting() {
    this._service = this._service || new OoxmlExchangeService(this._config);
    const injector = this._injector;
    if (injector && typeof injector.add === 'function') {
      try {
        injector.add([OoxmlExchangeService, { useFactory: () => this._service }]);
      } catch (e) {
        // 重复注册或容器未就绪，不影响插件本身可用
      }
    }
  }

  onReady() {
    if (!this._service) this._service = new OoxmlExchangeService(this._config);
  }

  get service() {
    if (!this._service) this._service = new OoxmlExchangeService(this._config);
    return this._service;
  }
}

/**
 * 一行接入：
 *   const exchange = installOoxml(univer);
 *   await exchange.patchFile(bytes, snapshot);
 */
export function installOoxml(univer, config) {
  if (!univer || typeof univer.registerPlugin !== 'function') {
    // 没有 Univer 就返回独立实例，API 完全一致
    return new OoxmlExchangeService(config);
  }
  const plugin = new UniverOoxmlExchangePlugin(config);
  univer.registerPlugin(plugin);
  return plugin.service;
}