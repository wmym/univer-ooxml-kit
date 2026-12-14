# OOXML Fidelity Kit · docx + xlsx + pptx

零依赖、纯前端的 Office 文件读取、编辑与**保真回写**工具包：不依赖 JSZip、不依赖云端转换服务。
核心目标：**打开 Word / Excel / PowerPoint，只改用户改动的文字，存回去后除目标文本外其余部件字节级保留。**

- **DOCX**：段落级 LCS 对齐 + 字符级 LCS 差分，保留 run 样式、表格、图片、页眉页脚、编号等。
- **XLSX**：单元格地址级合并，保留合并单元格、条件格式、校验、图表、共享字符串（字符串不写 sharedStrings，改用 inlineStr）。
- **PPTX**：OOXML 幻灯片解析 + 可编辑预览 + 段落/混排 run/表格单元格回写；只重写被改动的 `slideN.xml`。

> 重要边界：这是“保真文本回写”而不是完整 Office 排版引擎。详细支持与限制见下文。

---

## 仓库结构

```
.
├── demo.html                 单文件演示（docx / xlsx / pptx 均可拖入编辑回写）
├── build.mjs                 把 engines 内联成 demo.html
├── engines/                  零依赖浏览器引擎
│   ├── core.js               ZIP（手写 deflate-raw + CRC32）+ DOCX 导入/导出
│   ├── patch.js              DOCX 文本级差分回写
│   ├── xlsx.js               XLSX 读取/回写/新建
│   ├── pptx.js               PPTX 读取/预览 HTML/快照/回写
│   └── univer-bridge.js      Univer 文档快照 → HTML
├── ooxml-pro/                按 Univer 插件/预设形态封装的 ESM 包
│   └── src/
│       ├── index.js / preset.js / plugin.js / service.js
│       ├── docx.js / xlsx.js / pptx.js  子路径入口
│       └── engines/          与根 engines/ 一致的包内副本（npm run sync:engines 同步）
├── integration/              DeerFlow office-preview + Univer 自动化验证工程
│   ├── host.html / host.js   浏览器测试宿主（模拟 DeerFlow artifactPreviews 契约）
│   ├── build.mjs             esbuild 打包 Univer + 宿主
│   └── test-browser.mjs      Playwright 端到端测试
├── samples/                  测试样本（docx / xlsx / pptx）
├── scripts/sync-engines.mjs  同步引擎副本
└── tests/                    单元测试与 demo 浏览器冒烟测试
```

---

## 快速开始

```bash
npm install          # 安装测试/构建依赖（jsdom、esbuild、Univer、pptxgenjs 等）
npm run build        # 重新生成 demo.html
npm test             # 运行全部单元测试（含 PPTX 与 LibreOffice PDF 校验）
npm run test:browser # demo.html 浏览器冒烟测试（需要 Playwright + Chromium）
npm run test:integration  # DeerFlow office-preview + Univer 端到端浏览器验证
```

`demo.html` 可直接在浏览器打开或本地静态服务打开：选择/拖入 `.docx`、`.xlsx`、`.pptx`，编辑后点击“保存到原文件（保真）”下载 `_patched` 文件。全部处理在浏览器本地完成，不上传。

---

## 接入方式

### 1. 裸引擎（浏览器 `<script>` 或 Node）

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

### 2. 当 Univer 插件 / 预设使用

```js
import { UniverOoxmlExchangePlugin, installOoxml } from '@ooxml/pro';
univer.registerPlugin(UniverOoxmlExchangePlugin);
// 或一行拿 service（未传 univer 时自动降级为独立实例）
const exchange = installOoxml(univer);
```

```js
import { UniverOoxmlPreset, UniverPptxPreset } from '@ooxml/pro/preset';
import { pptx } from '@ooxml/pro/pptx';
```

统一交换服务 API：

```js
const { type, data, warnings } = await exchange.importFile(bytes); // 自动嗅探 docx/xlsx/pptx
// docx -> { html, stats }
// xlsx -> { sheets:[{sheetId,name,dimension,cells}], styles }
// pptx -> { html, model, stats }

const { type: t, bytes: out, report } = await exchange.patchFile(bytes, snapshot);
// report.ok=false 或 bytes=null 时表示未写入/需要降级

const { bytes: newBytes } = await exchange.exportFile(data, 'docx'); // 从零新建
await exchange.exportFile(data, 'xlsx');
await exchange.exportFile(data, 'pptx'); // 明确抛错：PPTX 仅支持基于原文件回写
```

具名方法：`importDocx/importXlsx/importPptx`、`patchDocx/patchXlsx/patchPptx`、`exportDocx/exportXlsx`。

### 3. 与 DeerFlow 预览中间件叠加

#### DeerFlow 现状结论

- **DeerFlow 核心没有内建原生 DOCX 可视化解析/预览。**
- `uploads.auto_convert_documents` 开启时，上传文档会通过 MarkItDown / PyMuPDF4LLM 转成 Markdown 给模型阅读（`backend/packages/harness/deerflow/utils/file_conversion.py`，支持 docx/xlsx/pptx），这不属于可视化预览。
- 真正的“预览中间件”是可选前端扩展：`examples/deerflow-extension-office-preview`（默认不安装，需 `deerflow extensions install` 安装并重启 Gateway）。
  - 后端注册：`deerflow_extension_office_preview/__init__.py` 通过 `PluginContribution(BrowserAssets)` 注册静态前端模块。
  - 前端入口：`ui/index.js` 导出 `artifactPreviews` 契约（id `office`，支持 `xlsx/docx/pptx`）；`ui/office-worker.js` 在独立 Worker 中调用 `ui/prepare-document.js`。
  - 解析库：DOCX 用 `docx-preview`，XLSX 用 `ExcelJS`，PPTX 用 `@jvmr/pptx-to-html`。
  - 宿主接入点：`frontend/src/core/extensions/contracts.ts`、`frontend/src/core/extensions/artifact-previews.ts`、`frontend/src/components/workspace/artifacts/plugin-artifact-preview.tsx`、`frontend/docs/file-preview-ownership.md`。
  - 契约 `ArtifactPreviewContext` 提供 `filename/locale/signal/readFile/onError/getReadingState/saveReadingState`，**当前只读**，没有编辑/写回 API。

#### 本项目的叠加方式

本仓库提供 `integration/` 验证工程，不修改 DeerFlow 源码：

1. 通过 DeerFlow 官方 `artifactPreviews.mount(root, context)` 契约挂载 `office-preview` 扩展，用 `readFile()` 提供原文件字节，验证 DOCX/PPTX 预览渲染。
2. DOCX：`MiniDocCore.Docx.import(bytes)` → HTML → Univer `convertClipboardHtmlToDocumentData()` → Univer Docs 编辑（`FDocument.getTextRange().setText()`）→ `fDocument.save()`。
3. 适配回写：Univer 的 `body.dataStream` 包含表格单元格与尾部哨兵 LF，集成层会去掉表格块（表格 XML 原样保留）和尾部哨兵 LF，再交给 `MiniDocPatch.patchDocx` 按正文段落保真回写。
4. PPTX：DeerFlow 预览展示幻灯片；由于 Univer 1.6.3 没有 presentation 编辑器（无 `@univerjs/presentation` 包），编辑层使用 `MiniPptx.renderPptxHtml(model,{editable:true})` 的 contenteditable 幻灯片视图，DOM 改动经 `applyDomEdits` → `buildSnapshot` → `patchPptx` 回写。
5. 重新打开：引擎重读、DeerFlow 预览重新挂载、Univer 重新加载，并用 LibreOffice 导出 PDF 复核。

运行集成测试：

```bash
npm run build:integration
DEERFLOW_DIR=/path/to/deer-flow npm run test:integration
# 本环境默认参考路径为 ../univer-ooxml-kit-ref/deer-flow-main
```

测试生成的 `integration/output/word_patched.docx` 与 `pptx_patched.pptx` 可直接用 Office / LibreOffice 打开。真实接入 DeerFlow 时，由于当前预览契约没有写回接口，保存动作需要宿主扩展提供下载或文件写回能力，或在宿主侧通过本包 service 接上保存 API；本项目不擅自修改宿主契约。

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
- 快照需按正文段落顺序提供（不含表格内部段落，集成层负责过滤 Univer stream 中的表格块）。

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
- **PPTX 服务封装**（`tests/test-pkg.mjs`）：`detectFormat` 识别 pptx、`importFile/patchFile/importPptx` 全链路、`exportFile` 预期报错、preset 注册。
- **DOCX / XLSX**：原有回归脚本全绿（导入、复杂元素跳过、往返、共享字符串、空操作幂等、样式/公式）。
- **demo.html**（`tests/test-demo-browser.mjs`）：Playwright Chromium 打开 PPTX、编辑标题、点击回写下载、重新解析校验。
- **DeerFlow + Univer**（`integration/test-browser.mjs`）：挂载 DeerFlow 官方 `office-preview` 扩展验证 DOCX/PPTX 预览；Univer Docs 编辑 DOCX 两处（标题 + 混排行内文本）并回写，保留 strong/em/color/标题标签；MiniPptx 编辑 PPTX 标题与表格单元格并回写，仅重写 slide1/slide3；重新挂载 DeerFlow 预览、Univer、引擎重读校验；LibreOffice PDF 校验。

---

## 已知限制与注意事项

1. DOCX 快照需按正文段落顺序提供且不含表格内部段落；直接拿 Univer 流回写前需按集成层示例过滤表格块。
2. DOCX 整段改写会套用该段主导格式，不逐字继承。
3. PPTX 字体渲染依赖系统字体；HTML 预览为基于 OOXML 几何的近似渲染，不等同于 PowerPoint 排版引擎。
4. PPTX 组合内形状展平展示与编辑；未实现组合变换内旋转/裁剪等高级效果；SmartArt/动画/图表内容不编辑。
5. XLSX 行列增删不支持；XLSX 用 DOMParser 全量解析，超大数据量建议自行替换流式解析。
6. 集成验证中 Univer 使用 1.6.3；Univer 目前没有 presentation 编辑包，因此 PPTX 编辑层由本项目自带 `MiniPptx` 承担。

---

## License

MIT，见 [LICENSE](./LICENSE)。发布到 GitHub 前请确认仓库归属、仓库名与许可证选择；本仓库目前仅本地初始化，不包含远程配置。
