# OOXML Fidelity Kit · 可嵌入的自托管 OOXML 基础编辑与保真回写层

**定位**：面向任意自托管前端的、基于 Univer 预览/编辑体验可嵌入的 OOXML（`.docx` / `.xlsx` / `.pptx`）**基础编辑与保真回写层**。它用零依赖纯前端引擎在浏览器本地完成文件读取、基础文本/单元格/表格编辑，并只重写被修改的 OOXML 部件，把其余字节原样保留。**不依赖云端转换服务、不依赖商业 license、不绑定特定框架，也不绑定 DeerFlow**（DeerFlow 只是 `examples/deerflow` 中的一个示例集成）。

它可以**补足 Univer 开源版 / 替代部分 Univer Pro 文件交换能力**：在自托管场景下，用 Univer 开源版做预览/基础编辑，用本包完成 DOCX/XLSX/PPTX 的本地打开、基础编辑和原文件保真回写，从而无需接入 Univer Pro 的转换后端或购买商业授权；但它**不是 Univer Pro 的完整替代品**（见下一节的边界说明）。

---

## 能替代哪些 Univer Pro 公开能力（核实后的边界）

以下事实基于 Univer 公开的定价页与官方文档（链接见文末）：

- Univer 开源核心为 Apache-2.0，包含核心 Web SDK 与基础表格/文档编辑能力。
- Univer Pro / 商业 Office SDK 另行提供：图表、数据透视表、打印、**Office 文件转换（XLSX / DOCX / PPTX 导入导出）**、实时协同、Server SDK、AI SDK，以及高级 Docs 能力（脚注、增强表格、callout/引用/代码块等）等。
- `@univerjs-pro/exchange-client` 是共享的导入/导出客户端，`ExchangeFormat` 覆盖 `xlsx / csv / tsv / docx / pptx / pdf`，并有 `docs-exchange-client`、`sheets-exchange-client`、`slides-exchange-client` 等宿主包 facade；文档导入/导出（`importDocToSnapshotAsync` / `exportDocBySnapshotAsync` 等）依赖转换后端，但不依赖协同服务。

**本包覆盖/可替代的部分（自托管场景）**

| 场景 | 本包提供 | 说明 |
|---|---|---|
| 本地打开 OOXML | DOCX → 语义 HTML；XLSX → 单元格快照；PPTX → 模型 + HTML 可编辑视图 | 浏览器内完成，不需要转换后端 |
| 基础编辑 | DOCX 段落文本、XLSX 单元格、PPTX 段落/混排 run/表格单元格 | 可叠加 Univer Docs 编辑 DOCX，或使用内置可编辑视图 |
| 保存回写 | 基于原文件字节的保真回写，只重写被修改部件 | 输出文件除目标文本外，其余 ZIP 部件字节级保留 |
| 从零新建 | DOCX、XLSX 可从零生成；PPTX 仅支持基于原文件回写 | 覆盖范围小于 Pro 的完整转换能力 |

**本包不替代的部分（避免夸大）**

- 不提供实时协同、评论、版本历史、权限等服务端能力。
- 不是完整 Office 排版/渲染引擎：不提供完整布局、分页、打印、图表/数据透视编辑、动画/SmartArt/图表内容编辑、图片替换、幻灯片增删重排、XLSX 行列增删、DOCX 高级 Docs 特性（脚注、增强表格、callout 等）。
- 不包含、不破解、也不内嵌任何 Univer 商业代码或授权；与 Univer / Univer Pro 官方无关联。Univer 1.6.3 开源版没有 presentation 编辑包，因此 PPTX 的编辑视图由本包自带的 `MiniPptx` 提供，不是 Univer Slides 编辑。
- 不是完整 Office 文件转换服务：不保证复杂文档的完整排版转换，只保证“原文件 + 基础文本/单元格改动”的保真回写；导出/新建能力有限（PPTX 不支持从零新建）。

---

## 核心能力

- **零依赖、纯前端**：不依赖 JSZip，不依赖云端转换服务；所有处理在浏览器本地完成，不上传文件。
- **DOCX**：段落级 LCS 对齐 + 字符级 LCS 差分，保留 run 样式、表格、图片、页眉页脚、编号等；仅重写 `word/document.xml`。
- **XLSX**：单元格地址级合并，保留合并单元格、条件格式、校验、图表、共享字符串（字符串写 inlineStr，不碰 `sharedStrings.xml`）；仅重写被改动的 `sheetN.xml`（必要时 styles/workbook）。
- **PPTX**：OOXML 幻灯片解析 + 可编辑 HTML 预览 + 段落/混排 run/表格单元格回写；仅重写被改动的 `ppt/slides/slideN.xml`，其余部件字节级保留。
- **可嵌入 API**：`mountOoxmlEmbed()` 一行挂载预览 + 基础编辑 + 回写；统一 `OoxmlExchangeService`（`importFile` / `patchFile` / `exportFile`）；提供 Univer 插件/预设形态。提供事件回调、DOM 事件和明确的保存回写契约。

> 重要边界：这是“保真文本/单元格回写”而不是完整 Office 排版引擎。详细支持与限制见下文。

---

## 仓库结构

```
.
├── demo.html                     单文件功能演示（拖拽 docx/xlsx/pptx，演示回写）
├── build.mjs                     把 engines 内联成 demo.html
├── assets/                       演示 GIF（docx/xlsx/pptx + DeerFlow，960px / 10fps）
├── engines/                      零依赖浏览器引擎
│   ├── core.js                   ZIP（手写 deflate-raw + CRC32）+ DOCX 导入/导出
│   ├── patch.js                  DOCX 文本级差分回写
│   ├── xlsx.js                   XLSX 读取/回写/新建
│   ├── pptx.js                   PPTX 读取/预览 HTML/快照/回写
│   └── univer-bridge.js          Univer 文档快照 → HTML
├── ooxml-pro/                    可嵌入的 ESM 包（按 Univer 插件/预设形态封装）
│   ├── package.json
│   └── src/
│       ├── index.js / preset.js / plugin.js / service.js / embed.js
│       ├── docx.js / xlsx.js / pptx.js   子路径入口
│       └── engines/              与根 engines/ 一致的包内副本（npm run sync:engines 同步）
├── examples/
│   ├── vanilla/                  与 DeerFlow 无关的最小嵌入宿主示例（embed.html）
│   │   ├── embed.html            mountOoxmlEmbed 挂载预览 + 编辑 + 保存回写
│   │   └── test-browser.mjs      Playwright 验证
│   └── deerflow/                 DeerFlow 集成示例（仅示例，不绑定 DeerFlow）
│       ├── host.html / host.js   挂载 DeerFlow office-preview 契约 + Univer/嵌入网格/MiniPptx 编辑
│       ├── build.mjs             esbuild 打包 Univer + 宿主
│       ├── serve.mjs             本地运行宿主示例的静态服务（默认 8787）
│       ├── make-files.mjs        生成编辑前后真实样例
│       ├── files/                DOCX / XLSX / PPTX 编辑前后样例文件
│       ├── README.md             步骤化集成指南与限制说明
│       └── test-browser.mjs      Playwright 端到端测试
├── samples/                      测试样本（docx / xlsx / pptx）
├── scripts/
│   ├── sync-engines.mjs          同步引擎副本
│   └── record-demo-gifs.mjs      Playwright + ffmpeg 录制 assets/ GIF
└── tests/                        单元测试与 demo 浏览器冒烟测试
```

`demo.html` 是完整功能演示页；`examples/vanilla/embed.html` 是最小宿主嵌入示例，两者用途不同：前者用于手动体验全部功能，后者展示任意自托管前端如何调用嵌入 API 挂载预览/编辑/保存回写。

---

## 快速开始

```bash
npm install          # 安装测试/构建依赖（jsdom、esbuild、Univer、pptxgenjs 等）
npm run build        # 重新生成 demo.html
npm test             # 运行全部单元测试（含 PPTX 与 LibreOffice PDF 校验）
npm run test:browser # demo.html 冒烟 + examples/vanilla 最小嵌入示例浏览器测试
npm run test:integration  # examples/deerflow 集成示例（DeerFlow office-preview + Univer）
npm run fixtures:deerflow # 重新生成 examples/deerflow/files 编辑前后样例
npm run serve:deerflow    # 手动运行 DeerFlow 示例宿主（需 DEERFLOW_DIR）
npm run record:gifs       # 重新录制 assets/ 演示 GIF（需 Playwright + ffmpeg）
```

本地静态服务打开 `demo.html` 可手动体验；打开 `examples/vanilla/embed.html` 或将其中的宿主代码复制到任意前端项目即可接入。

---

## 嵌入方式

### 1. 最小嵌入 API：`mountOoxmlEmbed`

无需 Univer 或任何框架，直接拿到 DOM 容器即可挂载“预览 + 基础编辑 + 保存回写”：

```js
import { mountOoxmlEmbed } from '@ooxml/pro';

const viewer = await mountOoxmlEmbed(document.getElementById('mount'), {
  filename: file.name,        // 或传 source: '/api/files/1.docx' / File / Blob
  bytes: new Uint8Array(await file.arrayBuffer()),
  editable: true,             // false 时仅只读预览
  // 保存回写契约：只有检测到改动且 report.ok !== false 时才会调用
  save: async ({ bytes, filename, suggestedFilename, format, report, originalBytes }) => {
    await fetch('/api/files/save', {
      method: 'POST',
      headers: { 'Content-Type': 'application/octet-stream', 'X-Filename': suggestedFilename },
      body: bytes,            // Uint8Array：保真回写后的完整文件字节
    });
    return { saved: true };   // 返回值会放进 viewer.save() 结果的 saved 字段
  },
  onOpen: (e) => console.log('opened', e.format, e.filename, e.stats),
  onChange: (e) => console.log('changed', e.format),
  onSave: (e) => console.log('saved', e.changed, e.report),
  onError: (e) => console.error(e.error),
});

// 之后：
const result = await viewer.save();
// result = { ok, changed, format, filename, suggestedFilename, bytes, report, saved }
```

也可以先挂载再打开文件：

```js
const viewer = await mountOoxmlEmbed(container, { save });
await viewer.open({ filename: 'report.docx', bytes });
// 或 await viewer.open({ filename: 'report.docx', source: '/files/report.docx' });
// 或 await viewer.open({ file }); // File / Blob
```

**API 一览**

| 成员 | 说明 |
|---|---|
| `mountOoxmlEmbed(container, options)` | `container` 可是元素或选择器；若 `options` 带 `bytes`/`source`/`file` 会立即打开并返回已载入的 `viewer`，否则返回空 viewer 等待 `open()`。 |
| `viewer.open(input?)` | 打开 `{ filename, bytes }` / `{ filename, source }` / `{ filename, file }` / `File`；不传参数时按构造参数打开。返回 `{ format, filename, stats, editable }`。 |
| `viewer.save()` | 从当前 DOM/模型构建快照并调用 `patchFile` 做保真回写；按保存契约调用 `options.save`。返回 `{ ok, changed, format, filename, suggestedFilename, bytes, report, saved }`。 |
| `viewer.getSnapshot()` | 读取当前编辑结果对应的 OOXML 快照/工作簿对象（供高级宿主自行调用 `patchFile`）。 |
| `viewer.on(type, fn)` / `off(type, fn)` | 监听 `open` / `change` / `save` / `error` 事件；`on` 返回取消订阅函数。 |
| `viewer.destroy()` | 销毁 DOM、清空事件监听（宿主切换文件时可调用）。 |
| 只读属性 | `viewer.format`、`viewer.filename`、`viewer.editable`、`viewer.originalBytes`、`viewer.root`。 |

**事件契约**

| 事件 | 触发时机 | detail |
|---|---|---|
| `open` | 文件成功解析并渲染 | `{ format, filename, stats, editable }` |
| `change` | 用户在编辑区输入改动 | `{ format, filename }` |
| `save` | `viewer.save()` 完成（包括无改动 / 失败返回） | `save()` 的返回结果对象 |
| `error` | 打开、回写或保存回调抛错 | `{ error, format, filename }` |

事件可通过三种方式接收：`options.onOpen/onChange/onSave/onError` 回调、`viewer.on(...)` 监听、以及 `viewer.root` 上冒泡的 DOM 自定义事件 `ooxml:open` / `ooxml:change` / `ooxml:save` / `ooxml:error`（`event.detail` 同上）。

**保存回写契约**

- 调用时机：仅当 `save()` 检测到实际改动且回写 `report.ok !== false` 时调用 `options.save(payload)`；无改动时直接返回 `{ changed:false, bytes:null, report }`，不调用回调。
- payload 字段：`{ bytes, filename, suggestedFilename, format, report, originalBytes }`。`bytes` 是新的完整 OOXML 字节，宿主持久化它即可；`suggestedFilename` 形如 `原文件名_patched.docx`。
- 返回值：`options.save` 的返回值（或其 Promise 结果）原样放入 `save()` 结果的 `saved` 字段。
- 不传 `options.save`：`save()` 仍会完成回写并返回 `bytes`，由宿主自行下载/上传。
- 失败语义：回写报告 `ok:false` 时返回 `{ ok:false, changed:false, bytes:null, report }` 并触发 `save` 事件，不抛错；解析异常、`patchFile` 抛错或 `options.save` 拒绝时触发 `error` 事件并 reject `save()`。
- 重复保存：`originalBytes` 始终保持本次打开时的基准文件；需要连续保存时请在成功后用返回的 `bytes` 重新 `open()` 或自行调用 service。

最小可运行示例见 [`examples/vanilla/embed.html`](./examples/vanilla/embed.html)：它使用 `mountOoxmlEmbed`，挂载 DOCX / XLSX / PPTX 的本地预览与基础编辑，`save` 回调把补丁字节下载为 `_patched` 文件。

**演示 GIF**（录制自 `examples/vanilla`，可用 `npm run record:gifs` 复现）：

| DOCX：打开 → 编辑文字 → 保存回写 → 重开校验 | XLSX：单元格编辑回写 |
|---|---|
| ![DOCX demo](./assets/docx-open-edit-save-reopen.gif) | ![XLSX demo](./assets/xlsx-edit-cell-save.gif) |

| PPTX：编辑标题与表格 → 回写 | DeerFlow 示例（详见下一节集成示例） |
|---|---|
| ![PPTX demo](./assets/pptx-edit-title-table-save.gif) | ![DeerFlow demo](./assets/deerflow-office-preview-edit-save.gif) |

### 2. 统一交换服务 API：`OoxmlExchangeService`

如果宿主已有自己的 UI 框架或 Univer 实例，可直接使用底层交换服务（无 DOM 依赖，Node 下也可用）：

```js
import { UniverOoxmlExchangePlugin, installOoxml } from '@ooxml/pro';
univer.registerPlugin(UniverOoxmlExchangePlugin);
// 或一行拿 service（未传 univer 时自动降级为独立实例）
const exchange = installOoxml(univer);
```

```js
const { type, data, warnings } = await exchange.importFile(bytes); // 自动嗅探 docx/xlsx/pptx
// docx -> { html, stats }
// xlsx -> { sheets:[{sheetId,name,dimension,cells}], styles }
// pptx -> { html, model, stats }

const { type: t, bytes: out, report } = await exchange.patchFile(bytes, snapshot);
// report.ok=false 或 bytes=null 时表示未写入/无改动/需要降级

const { bytes: newBytes } = await exchange.exportFile(data, 'docx'); // 从零新建
await exchange.exportFile(data, 'xlsx');
await exchange.exportFile(data, 'pptx'); // 明确抛错：PPTX 仅支持基于原文件回写
```

具名方法：`importDocx/importXlsx/importPptx`、`patchDocx/patchXlsx/patchPptx`、`exportDocx/exportXlsx`。

```js
import { UniverOoxmlPreset, UniverDocxPreset, UniverXlsxPreset, UniverPptxPreset } from '@ooxml/pro/preset';
import { pptx } from '@ooxml/pro/pptx';
import { mountOoxmlEmbed } from '@ooxml/pro/embed';
```

### 3. Univer 插件 / 预设形态

```js
import { UniverOoxmlExchangePlugin, installOoxml } from '@ooxml/pro';
univer.registerPlugin(UniverOoxmlExchangePlugin);
const exchange = installOoxml(univer);
```

```js
import { UniverOoxmlPreset } from '@ooxml/pro/preset';
// univer.registerPlugin(...UniverOoxmlPreset.plugins);
```

在 Univer 宿主中，典型流程是：用 Univer 开源版做预览/基础 Docs 编辑，再用本包的 `service` 做导入快照与保真回写；`examples/deerflow/host.js` 展示了这种叠加方式（Univer Docs 编辑 DOCX + `MiniPptx` 可编辑视图编辑 PPTX）。

### 4. 裸引擎（浏览器 `<script>` 或 Node）

```html
<script src="engines/core.js"></script>
<script src="engines/univer-bridge.js"></script>
<script src="engines/patch.js"></script>
<script src="engines/xlsx.js"></script>
<script src="engines/pptx.js"></script>
<script>
  // DOCX
  const { bytes, report } = await MiniDocPatch.patchDocx(originalBytes, snapshot);
  // XLSX
  const { bytes: xlsxOut, report: xr } = await MiniXlsx.patchXlsx(originalBytes, workbook);
  // PPTX
  const model = await MiniPptx.readPptx(originalBytes);
  const snap = MiniPptx.buildSnapshot(model);
  const { bytes: pptxOut, report: pr } = await MiniPptx.patchPptx(originalBytes, snap);
</script>
```

Node 下同样通过 `require('./engines/pptx.js')` 使用；依赖 `globalThis.DOMParser` / `XMLSerializer`（测试里由 jsdom 提供）。

---

## 示例：DeerFlow 集成（仅示例，不绑定 DeerFlow）

> 这一节只是示例。本包的核心定位与 API 均不依赖 DeerFlow；没有 DeerFlow 也可以使用 `mountOoxmlEmbed` 或 `@ooxml/pro` 接入任意自托管前端。

### DeerFlow 现状结论（公开仓库核对）

- **DeerFlow 核心没有内建原生 DOCX 可视化解析/预览。**
- `uploads.auto_convert_documents` 开启时，上传文档会通过 MarkItDown / PyMuPDF4LLM 转成 Markdown 给模型阅读（`backend/packages/harness/deerflow/utils/file_conversion.py`，支持 docx/xlsx/pptx），这不属于可视化预览。
- 真正的“预览中间件”是可选前端扩展：`examples/deerflow-extension-office-preview`（默认不安装，需 `deerflow extensions install` 安装并重启 Gateway）。
  - 后端注册：`deerflow_extension_office_preview/__init__.py` 通过 `PluginContribution(BrowserAssets)` 注册静态前端模块。
  - 前端入口：`ui/index.js` 导出 `artifactPreviews` 契约（id `office`，支持 `xlsx/docx/pptx`）；`ui/office-worker.js` 在独立 Worker 中调用 `ui/prepare-document.js`。
  - 解析库：DOCX 用 `docx-preview`，XLSX 用 `ExcelJS`，PPTX 用 `@jvmr/pptx-to-html`。
  - 宿主接入点：`frontend/src/core/extensions/contracts.ts`、`frontend/src/core/extensions/artifact-previews.ts`、`frontend/src/components/workspace/artifacts/plugin-artifact-preview.tsx`、`frontend/docs/file-preview-ownership.md`。
  - 契约 `ArtifactPreviewContext` 提供 `filename/locale/signal/readFile/onError/getReadingState/saveReadingState`，**当前只读**，没有编辑/写回 API。

### `examples/deerflow/` 演示的叠加方式

本仓库的 `examples/deerflow/` 验证工程不修改 DeerFlow 源码：

1. 通过 DeerFlow 官方 `artifactPreviews.mount(root, context)` 契约挂载 `office-preview` 扩展，用 `readFile()` 提供原文件字节，验证 DOCX/XLSX/PPTX 预览渲染。
2. DOCX：`MiniDocCore.Docx.import(bytes)` → HTML → Univer `convertClipboardHtmlToDocumentData()` → Univer Docs 编辑（`FDocument.getTextRange().setText()`）→ `fDocument.save()`。
3. 适配回写：Univer 的 `body.dataStream` 包含表格单元格与尾部哨兵 LF，示例宿主会去掉表格块（表格 XML 原样保留）和尾部哨兵 LF，再交给 `MiniDocPatch.patchDocx` 按正文段落保真回写。
4. XLSX：用 `mountOoxmlEmbed` 挂载嵌入网格编辑单元格（`F2` → `DeerFlow 编辑款`），`viewer.save()` 触发单元格级保真回写（仅重写变化的 sheet）。
5. PPTX：DeerFlow 预览展示幻灯片；由于 Univer 1.6.3 没有 presentation 编辑器（无 `@univerjs/presentation` 包），编辑层使用 `MiniPptx.renderPptxHtml(model,{editable:true})` 的 contenteditable 幻灯片视图，DOM 改动经 `applyDomEdits` → `buildSnapshot` → `patchPptx` 回写。
6. 重新打开：引擎重读、DeerFlow 预览重新挂载、Univer/嵌入网格重新加载，并用 LibreOffice 导出 PDF 复核。

完整的步骤化集成指南（前提、`artifactPreviews` 契约、接入片段、限制、已提交的前后样例文件）见 [`examples/deerflow/README.md`](./examples/deerflow/README.md)：

![DeerFlow 集成演示：office-preview 预览 + 编辑 + 保存 + 重开校验](./assets/deerflow-office-preview-edit-save.gif)

`examples/deerflow/files/` 提供了可直接用 Office / LibreOffice 打开的编辑前后真实样例：`word_before.docx` / `word_edited.docx`、`book_before.xlsx` / `book_edited.xlsx`、`pptx_before.pptx` / `pptx_edited.pptx`（由 `npm run fixtures:deerflow` 重新生成）。

运行示例测试与手动宿主：

```bash
npm install
npm run fixtures:deerflow   # 重新生成 examples/deerflow/files
npm run build:deerflow
DEERFLOW_DIR=/path/to/deer-flow npm run serve:deerflow  # http://127.0.0.1:8787/
DEERFLOW_DIR=/path/to/deer-flow npm run test:integration
# 本环境默认参考路径为 ../univer-ooxml-kit-ref/deer-flow-main
```

测试生成的 `examples/deerflow/output/word_patched.docx`、`xlsx_patched.xlsx` 与 `pptx_patched.pptx` 可直接用 Office / LibreOffice 打开。真实接入 DeerFlow 时，由于当前预览契约没有写回接口，保存动作需要宿主扩展提供下载或文件写回能力，或在宿主侧通过本包 service / `mountOoxmlEmbed` 接上保存 API；本示例不擅自修改宿主契约，`host.html` 工具栏用下载动作模拟宿主保存接口。

---

## PPTX 引擎详解

### 读取与可编辑模型

```js
const model = await MiniPptx.readPptx(bytes);
// model = {
//   width, height,                      // EMU 幻灯片尺寸
//   slides: [{
//     index, part, name,
//     shapes: [{
//       id, name, order, kind: 'shape'|'table'|'picture'|'connector'|'other',
//       placeholder, x,y,cx,cy, fill, editable,
//       paragraphs: [{ text, runs:[{text,style:{bold,italic,underline,strike,size,color,font}}],
//                      align, level, bullet, bulletChar, complex }],
//       rows: [[{ paragraphs, fill, colSpan, rowSpan, merged }]],
//       colWidths, rowHeights
//     }]
//   }],
//   images, stats: {slides, shapes, tables, pictures, paragraphs}
// }
```

- 支持文本框/占位符、段落内混排 run、段落格式、项目符号、表格、图片（转 data URL 预览）、组合内子形状。
- `renderPptxHtml(model, { editable, slideIndex, width })` 输出纯 HTML 预览/编辑视图；编辑节点带 `data-pptx-edit`、`data-shape-id`、`data-shape-order`、`data-para-index` 等属性。
- `applyDomEdits(model, rootEl)` 把 DOM `contenteditable` 文本同步回模型。

### 快照与回写协议

```js
const snapshot = MiniPptx.buildSnapshot(model);
// { width, height, slides: [{ index, part, shapes: [
//   { id, name, order, kind:'shape', paragraphs:['...'] },
//   { id, name, order, kind:'table', rows:[[{ paragraphs:['...'] }]] }
// ]}]}

const { bytes: out, report } = await MiniPptx.patchPptx(originalBytes, snapshot);
```

- 无改动时返回 `bytes: null` 且 `report.changedParts=[]`（幂等）。
- `report = { ok, slides, slidesTouched, shapes, tables, paragraphsChanged, paragraphsInserted, paragraphsDeleted, rewritten, skipped[], changedParts[], message }`。
- 只重写 `changedParts` 中列出的 `ppt/slides/slideN.xml`；母版、版式、主题、图片、备注、图表、关系表等其余 ZIP 部件**逐字节原样带回**。
- 段内字符级 LCS 差分：未修改字符保留原 `<a:rPr>`；整段改写时套用该段主导 run 格式或 `endParaRPr`。
- 段落增删：克隆相邻段落格式（含重复 `<a:pPr>` 的 pptxgenjs 兼容处理）。
- 表格：按原行列坐标回写单元格文本，保留 `tcPr`、边框、填充。
- 同一页中出现重复 shape id（部分生成器会这样）按 `order` + `kind` + `name` 消歧，避免误配。
- 复杂段落（含 `a:fld` 域/公式/图形等）如果文本变化会跳过并记入 `report.skipped`。
- 不支持：幻灯片增删/重排、表格行列增删（行列数不符会在 skipped 中报告，仅按原坐标回写）、动画/图表内容编辑、图片替换。
- `exportFile` 不支持从零新建 PPTX，仅支持基于原文件保真回写。

---

## DOCX / XLSX 简述

### DOCX（`MiniDocPatch.patchDocx` / `MiniDocCore.Docx`）

- 打开：`MiniDocCore.Docx.import(bytes)` → `{ html, stats, warnings }`。
- 回写：`patchDocx(bytes, snapshot, opts)`，快照读取 `snapshot.body.dataStream`（兼容 `data_stream`），按 `\r` 分段，段落级 LCS 对齐 + 字符级 LCS 差分。
- 仅重写 `word/document.xml`；样式表、编号、页眉页脚、图片、主题、关系等部件字节级保留。
- `opts.minMatch` 默认 `0.5`，对齐率过低返回 `ok:false`；复杂段落（超链接/域/图形等）跳过并写入 `report.skipped`。
- 快照需按正文段落顺序提供（不含表格内部段落；`mountOoxmlEmbed` 与示例宿主负责过滤表格块）。

### XLSX（`MiniXlsx`）

- `readXlsx(bytes)` → 工作表/单元格（含公式缓存值、共享字符串展开）。
- `patchXlsx(bytes, workbook)`：按地址 merge；无改动幂等；单元格删除需显式 `null`/`{deleted:true}`；新样式追加 `cellXf`；写公式时标记 workbook 重算。
- `buildXlsx(workbook)` 从零生成。
- 明确不支持行列插入/删除；样式覆盖字体粗斜下划线删除线颜色字号字族、填充、水平垂直对齐、自动换行；边框/数字格式沿用原单元格。

---

## 保真机制对比

| | DOCX | XLSX | PPTX |
|---|---|---|---|
| 模型 | 顺序段落流 | 稀疏 A1 地址网格 | 幻灯片 → 形状/表格 → 段落/run |
| 回写方式 | 段落级 LCS + 字符级 LCS | 地址级 Map merge | slide 内段落级 LCS + 字符级 LCS |
| 重写部件 | `word/document.xml` | `sheetN.xml`（+ 必要时 styles/workbook） | 仅 `ppt/slides/slideN.xml` |
| 其余部件 | 字节级保留 | 字节级保留 | 字节级保留 |
| 主要限制 | 复杂段落跳过 | 行列增删不支持 | 幻灯片增删/重排、表格行列增删不支持 |

---

## 已验证项

单元测试与浏览器测试覆盖：

- **PPTX**（`tests/test-pptx.mjs`）：读取 3 页含表格样本；无改动幂等（`bytes:null`）；标题编辑并保留 bold/color；混排 run 样式保留；项目符号段落增删保留列表格式；表格单元格回写且表头不变；非改动 ZIP 部件逐字节一致；重新解析幂等；非法输入报错；LibreOffice 导出 PDF 且文本包含修改内容。
- **服务封装**（`tests/test-pkg.mjs`）：`detectFormat` 识别 docx/xlsx/pptx、`importFile/patchFile` 全链路、`exportFile` 预期行为、preset 注册。
- **DOCX / XLSX**：原有回归脚本全绿（导入、复杂元素跳过、往返、共享字符串、空操作幂等、样式/公式）。
- **demo.html**（`tests/test-demo-browser.mjs`）：Playwright Chromium 打开 PPTX、编辑标题、点击回写下载、重新解析校验。
- **examples/vanilla 最小嵌入**（`examples/vanilla/test-browser.mjs`）：`mountOoxmlEmbed` 挂载 DOCX/XLSX/PPTX 预览并编辑，调用 `save()` 触发宿主 `save` 回调下载，输出文件重开校验（DOCX 保留 strong/em/color，XLSX 单元格改动生效，PPTX 保留标题样式），事件与保存 hook 均触发。
- **examples/deerflow 示例**（`examples/deerflow/test-browser.mjs`）：挂载 DeerFlow 官方 `office-preview` 扩展验证 DOCX/XLSX/PPTX 预览；Univer Docs 编辑 DOCX 两处并回写，保留 strong/em/color/标题标签；MiniPptx 编辑 PPTX 标题与表格单元格并回写，仅重写 slide1/slide3；嵌入网格编辑 XLSX `F2` 并回写，保留两个工作表；重新挂载 DeerFlow 预览、Univer/嵌入网格与引擎重读校验；LibreOffice PDF 校验三个回写文件。
- **GIF 录制脚本**（`scripts/record-demo-gifs.mjs`）：用 Playwright 截图帧 + ffmpeg 调色板生成 960px / 10fps 的 4 张演示 GIF 到 `assets/`，并在录制过程中断言回写文件重开校验结果。

---

## 已知限制与注意事项

1. DOCX 快照需按正文段落顺序提供且不含表格内部段落；`mountOoxmlEmbed` 与示例宿主会在构建快照时跳过表格块。
2. DOCX 整段改写会套用该段主导格式，不逐字继承；复杂段落（超链接/域/图形等）文本变化会跳过并记录。
3. PPTX 字体渲染依赖系统字体；HTML 预览为基于 OOXML 几何的近似渲染，不等同于 PowerPoint 排版引擎。
4. PPTX 组合内形状展平展示与编辑；未实现组合变换内旋转/裁剪等高级效果；SmartArt/动画/图表内容不编辑。
5. XLSX 行列增删不支持；XLSX 用 DOMParser 全量解析，超大数据量建议自行替换流式解析。
6. 嵌入视图中的 DOCX 编辑以正文段落文本为主，不提供富文本工具栏；需要更完整的 Docs 编辑体验时可像 `examples/deerflow` 那样叠加 Univer Docs。
7. 示例与验证中 Univer 使用 1.6.3；Univer 目前没有 presentation 编辑包，因此 PPTX 编辑层由本项目自带 `MiniPptx` 承担。
8. DeerFlow 的 `artifactPreviews` 预览契约当前只读，不含保存/写回 API；集成示例中的写回由宿主下载动作模拟，接入真实宿主时需自行提供保存接口。

---

## 公开资料参考

- Univer 定价与开源/商业能力范围：<https://univer.ai/pricing/>
- Univer Docs 导入/导出（`docs-exchange-client`、转换后端依赖）：<https://docs.univer.ai/zh-CN/guides/docs/features/import-export>
- `@univerjs-pro/exchange-client` 参考（`ExchangeFormat` 与宿主 facade）：<https://docs.univer.ai/reference/packages/plugins/univerjs-pro/exchange-client>

---

## License

MIT，见 [LICENSE](./LICENSE)。

仓库地址：<https://github.com/wmym/univer-ooxml-kit>
