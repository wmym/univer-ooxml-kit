# OOXML Fidelity Kit · 可嵌入的自托管 OOXML 基础编辑与保真回写层

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](./LICENSE)
[![Version](https://img.shields.io/github/package-json/v/wmym/univer-ooxml-kit?color=blue&label=version)](./package.json)
[![Node](https://img.shields.io/badge/node-%3E%3D18-brightgreen.svg)](./package.json)
[![Tests](https://img.shields.io/badge/tests-npm%20test%20passing-brightgreen.svg)](#测试与验证)
[![Formats](https://img.shields.io/badge/formats-DOCX%20%7C%20XLSX%20%7C%20PPTX-4257d6.svg)](#格式支持与能力边界)
[![Zero deps](https://img.shields.io/badge/runtime%20deps-0-brightgreen.svg)](#亮点)
[![Self-hosted](https://img.shields.io/badge/self--hosted-embeddable-4257d6.svg)](#嵌入方式)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](#贡献与致谢)
[![Stars](https://img.shields.io/github/stars/wmym/univer-ooxml-kit?style=social)](https://github.com/wmym/univer-ooxml-kit)
[![Issues](https://img.shields.io/github/issues/wmym/univer-ooxml-kit)](https://github.com/wmym/univer-ooxml-kit/issues)

> 徽章说明：`version` 读取仓库根 `package.json`（当前 `1.4.0`）；`tests` 为仓库测试脚本状态的静态徽章（非 CI 状态），实际验证命令见[测试与验证](#测试与验证)。

**定位**：面向任意自托管前端的、可嵌入的 OOXML（`.docx` / `.xlsx` / `.pptx`）**基础编辑与保真回写层**。它用零运行时依赖的纯前端引擎在浏览器本地完成文件读取、基础文本/单元格/表格/幻灯片编辑，并只重写被修改的 OOXML 部件，把其余字节原样保留。**不依赖云端转换服务、不依赖商业 license、不绑定特定框架，也不绑定 DeerFlow**（DeerFlow 只是 `examples/deerflow` 中的一个示例集成）。

它可以**补足 Univer 开源版 / 替代部分 Univer Pro 文件交换能力**：在自托管场景下，用 Univer 开源版做预览/基础编辑，用本包完成 DOCX/XLSX/PPTX 的本地打开、基础编辑和原文件保真回写，从而无需接入 Univer Pro 的转换后端或购买商业授权；但它**不是 Univer Pro 的完整替代品**（边界见[格式支持与能力边界](#格式支持与能力边界)）。

---

## 标签 / Tags / 关键词

**中文**：OOXML、DOCX 编辑、XLSX 编辑、PPTX 编辑、Univer、Univer Pro 替代、自托管、可嵌入、浏览器编辑器、保真回写、Office 文件交换、DeerFlow、零依赖、字节级保留、工作表编辑、幻灯片编辑、表格编辑

**English / GitHub topics**：`ooxml` · `docx` · `xlsx` · `pptx` · `univer` · `univer-pro-alternative` · `office-editor` · `embeddable` · `self-hosted` · `deerflow` · `browser-editor` · `fidelity-writeback`

> 以上关键词同时写入 `package.json` / `ooxml-pro/package.json` 的 `keywords`，并同步到 GitHub 仓库 topics，便于检索。

---

## 目录

- [亮点](#亮点)
- [格式支持与能力边界](#格式支持与能力边界)
  - [Univer 公开支持的文件类型调研（2026-12-14 核实）](#univer-公开支持的文件类型调研2026-12-14-核实)
  - [本项目支持矩阵（DOCX / XLSX / PPTX）](#本项目支持矩阵docx--xlsx--pptx)
  - [未做项与原因](#未做项与原因)
- [快速开始](#快速开始)
- [嵌入方式](#嵌入方式)
  - [1. 最小嵌入 API：`mountOoxmlEmbed`](#1-最小嵌入-api-mountooxmlembed)
  - [2. 统一交换服务 API：`OoxmlExchangeService`](#2-统一交换服务-api-ooxmlexchangeservice)
  - [3. Univer 插件 / 预设形态](#3-univer-插件--预设形态)
  - [4. 裸引擎（浏览器 `<script>` 或 Node）](#4-裸引擎浏览器-script-或-node)
- [Demo 与示例](#demo-与示例)
- [DeerFlow 集成示例（仅示例，不绑定 DeerFlow）](#deerflow-集成示例仅示例不绑定-deerflow)
- [引擎详解：快照与回写协议](#引擎详解快照与回写协议)
  - [DOCX](#docx)
  - [XLSX](#xlsx)
  - [PPTX](#pptx)
- [特性对比表（客观边界）](#特性对比表客观边界)
- [仓库结构](#仓库结构)
- [测试与验证](#测试与验证)
- [已知限制与注意事项](#已知限制与注意事项)
- [公开资料参考](#公开资料参考)
- [贡献与致谢](#贡献与致谢)
- [License](#license)

---

## 亮点

- **零运行时依赖、纯前端**：不依赖 JSZip，不依赖云端转换服务；所有解析、编辑、回写都在浏览器/Node 本地完成，不上传文件。
- **字节级保真回写**：基于原文件字节只重写被修改的 OOXML 部件；未改动部件（母版、主题、字体、图片、页眉页脚、条件格式、数据验证、共享字符串等）按原字节带回。
- **三种格式覆盖**：DOCX / XLSX / PPTX 均可本地打开、基础编辑、保存为 `_patched` 文件并重新打开校验。
- **完整的基础编辑面**：
  - DOCX：正文段落文本/增删、行内格式保留、表格单元格文本编辑；
  - XLSX：单元格/公式/基础样式与数字格式、合并单元格更新、工作表新增/重命名/删除；
  - PPTX：段落/混排 run、段落增删、表格单元格与行列增删、文本框增删、幻灯片复制/新增空白页/删除/重排。
- **可嵌入 API**：`mountOoxmlEmbed()` 一行挂载预览 + 基础编辑 + 回写；统一 `OoxmlExchangeService`（`importFile` / `patchFile` / `exportFile`）；提供 Univer 插件/预设形态；事件回调、DOM 事件和保存回写契约明确。
- **自托管友好**：无需转换后端、无需商业授权，适合内网、知识库、文档协作原型、AI Agent 产物编辑（如 DeerFlow 示例）等场景。
- **可验证**：单元测试、Playwright 浏览器测试、DeerFlow 集成测试与 LibreOffice 打开/PDF 文本校验齐全；幂等与字节级保留有专门断言。

> 重要边界：这是“基础文本/单元格/表格/幻灯片编辑 + 原文件保真回写”，不是完整 Office 排版/渲染/转换引擎。详细支持与限制见下文。

---

## 格式支持与能力边界

### Univer 公开支持的文件类型调研（2026-12-14 核实）

以下结论基于 Univer 官方文档与定价页（链接见[公开资料参考](#公开资料参考)）；官方能力可能调整，接入前请以最新文档为准。

| 能力 / 格式 | 开源核心（Apache-2.0） | Pro / 商业 Office SDK | 预览 / 可编辑 | 说明 |
|---|---|---|---|---|
| Sheets | 基础表格编辑与渲染 | 高级功能、导入导出、协同等 | 预览 + 基础编辑（开源）；完整导入导出需 Pro | 导入 `.xls` / `.xlsx` / `.csv` / `.tsv`；导出 `.xlsx` / `.csv` / `.tsv`（CSV/TSV 仅单表）；浏览器 API 不接受 `.xlsm` |
| Docs | 基础文档编辑与渲染 | 高级 Docs 特性（脚注、增强表格、callout 等）与导入导出 | 预览 + 基础编辑（开源）；完整导入导出需 Pro | 导入 `.doc` / `.docx`；导出仅 `.docx` |
| Slides | 基础 Slides 模型/UI | 完整 Slides 能力与 PPTX 导入导出 | 基础预览/模型；完整编辑与交换需 Pro | 导入 `.ppt` / `.pptx`；导出 `.pptx`；服务端支持部分宏/模板/放映格式（如 `.pptm` / `.ppsx` / `.potx`） |
| PDF | 不在开源核心 | PDF viewer/editor 与转换后端（`UNIVER_PDF` 等） | 预览/编辑需商业能力或转换后端 | `.pdf` 导入导出依赖独立 conversion backend；不支持 PDF→Office |
| CSV / TSV | 作为 Sheets 格式处理 | 依赖转换后端 | Sheets 中打开 | 属于表格文本格式，多表/编码支持受后端限制 |
| 图片 | 作为文档/表格/幻灯片内部元素 | 同上 | 非独立“图片预览器” | Univer 文档列表未列独立图片预览类型 |
| Markdown | 未列为官方导入/预览格式 | 未列为 `ExchangeFormat` | — | 本包不把 Markdown 当作 OOXML 处理 |
| OFD | 未列为官方支持格式 | 未列为官方支持格式 | — | 本包不支持 OFD |
| Canvas (.mmd) | — | 支持 Mermaid `.mmd` 导入、导出 `.pptx` | 商业能力 | 非 OOXML 编辑范畴 |

Univer Pro 的 `@univerjs-pro/exchange-client` 是共享导入/导出客户端，`ExchangeFormat` 覆盖 `xlsx / csv / tsv / docx / pptx / pdf`，并有 `docs-exchange-client`、`sheets-exchange-client`、`slides-exchange-client` 等宿主 facade；文档导入/导出依赖转换后端，但不依赖协同服务。**Office 文件导入导出、PDF、协同、Server/AI SDK 属于商业能力，不能声称“开源免费即可完整转换”。**

### 本项目支持矩阵（DOCX / XLSX / PPTX）

| 格式 | 已支持（打开 / 编辑 / 回写） | 缺失 / 限制 | 主要边界 |
|---|---|---|---|
| **DOCX** | 导入为语义 HTML 预览；Univer Docs 或内嵌 contenteditable 编辑；正文段落文本 LCS 对齐 + 字符级差分回写；段落增删；表格单元格文本编辑；标题/列表/对齐/行内 run 样式保留；从 HTML 新建导出 | 表格整行/整列增删；图片替换；列表/标题级别变更（仅保留原级别）；复杂段落（超链接 `a:hyperlink`、域 `a:fld`、公式、图形等）文本变化时跳过并上报；批注/修订编辑；完整排版分页 | 只重写 `word/document.xml`，其余部件（样式表、编号、页眉页脚、图片、主题、关系）字节级保留 |
| **XLSX** | 读取工作表/单元格/公式缓存值/共享字符串/基础样式/合并区域；单元格改/增/删；公式写入并置 `fullCalcOnLoad`；基础样式（粗斜下划线删除线/颜色/字号/字族/填充/水平垂直对齐/自动换行）与数字格式（`nf` / `numFmt` / `numberFormat`，内置 id 或自定义格式码）；合并单元格区域更新；工作表新增/重命名/删除；从零新建 | 行/列插入删除；工作表重排；边框/保护等高级样式编辑；条件格式/数据验证/图表/透视表/图片锚点内容编辑；公式引用自动改写 | 字符串写 `inlineStr`，不碰 `sharedStrings.xml`；只重写改动的 sheet XML 及必要元数据（workbook/rels/styles/Content_Types）；其余部件字节级保留 |
| **PPTX** | 读取幻灯片/形状/表格/图片并渲染 HTML 预览；段落/混排 run/段落增删；表格单元格文本与表格行列增删（无合并单元格场景）；文本框新增/删除；幻灯片复制（新增）/空白新建/删除/重排；从原文件保真回写 | 图片替换；备注（notes）读写；图片/媒体部件新增；表格合并单元格场景的**结构**变更（会跳过并上报，仍按原坐标回写文本）；动画/图表/SmartArt 内容编辑；从零新建 PPTX | 只重写改动 slide XML 与必要的 `presentation.xml` / rels / `[Content_Types].xml`；母版、版式、主题、图片、备注（未改动时）等字节级保留；Univer 1.6.3 开源版无 presentation 编辑包，PPTX 编辑视图由自带 `MiniPptx` 提供 |

**其他格式边界**：本包只处理 OOXML 的 DOCX / XLSX / PPTX 本地基础编辑与保真回写；不提供 PDF/图片/Markdown/OFD 的预览或编辑，也不包含 Univer Pro 的云端转换/协同/服务端能力。

### 未做项与原因

| 未做项 | 原因 / 后续方向 |
|---|---|
| XLSX 行列插入/删除 | xlsx 没有“行”实体，插一行等于后续所有 `row/@r` 与公式引用、合并区、图表锚点整体重写；成本高且极易破坏保真，当前明确拒绝/不提供。 |
| PPTX 图片替换 | 需要处理二进制媒体部件、关系与 Content_Types（及格式变化时的扩展名/MIME），当前模型/快照聚焦文本与结构，图片保留原样。 |
| PPTX notes 读写 | 需要解析/重写 `notesSlide*.xml` 及备注占位符关系；当前仅保证未改动备注随包保留、删页/复制页时清理备注关系。 |
| PPTX 合并单元格表格结构变更 | 合并单元格跨行跨列，增删行列需同步重算 `gridSpan` / `rowSpan` / `hMerge` / `vMerge` 与边框；当前检测到合并单元格则跳过结构变更并上报，文本仍按原坐标回写。 |
| DOCX 表格整行/整列增删、图片替换 | 需处理 `tblGrid` / `tcPr` 合并、关系与媒体重写；当前表格单元格文本已支持，结构变更暂不做。 |
| DOCX 列表/标题级别变更 | 保真策略是“只改文字不动排版”，原编号/标题级别原样保留；新段落克隆相邻 `pPr`，但未提供改级别 API。 |
| PDF / 图片 / Markdown / OFD | 非 OOXML 基础编辑范畴或 Univer 未提供开源本地编辑能力；PDF 属 Univer 商业/转换后端能力，本包不替代。 |

---

## 快速开始

要求 Node.js ≥ 18（测试/构建需要 devDependencies；运行时引擎零依赖）。

```bash
npm install          # 安装测试/构建依赖（jsdom、esbuild、Univer、pptxgenjs 等）
npm run build        # 重新生成 demo.html
npm test             # 运行全部单元测试（含 DOCX 表格、XLSX 扩展、PPTX 扩展与 LibreOffice 校验）
npm run test:browser # demo.html 冒烟 + examples/vanilla 最小嵌入示例浏览器测试
npm run test:integration  # examples/deerflow 集成示例（DeerFlow office-preview + Univer）
npm run fixtures:deerflow # 重新生成 examples/deerflow/files 编辑前后样例
npm run serve:deerflow    # 手动运行 DeerFlow 示例宿主（需 DEERFLOW_DIR）
npm run record:gifs       # 重新录制 assets/ 演示 GIF（需 Playwright + ffmpeg）
```

本地静态服务打开 `demo.html` 可手动体验：DOCX 正文与表格单元格编辑、XLSX 单元格与工作表操作、PPTX 文本/表格/幻灯片操作；打开 `examples/vanilla/embed.html` 或将其中的宿主代码复制到任意前端项目即可接入。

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

**内嵌 UI 能力**（`editable: true` 时自动显示）：

- DOCX：正文段落与表格单元格均可直接 `contenteditable` 编辑。
- XLSX：网格单元格编辑；工具栏提供 `+ 工作表`、`重命名`、`删除当前表`。
- PPTX：可编辑幻灯片视图；工具栏提供幻灯片选择、`复制页`、`新增空白页`、`删除页`、`上移`、`下移`、`+ 文本框`、`表格+行/行-`、`表格+列/列-`（对当前页第一个表格生效）。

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
| `change` | 用户在编辑区输入改动或使用工作表/幻灯片工具栏 | `{ format, filename }` |
| `save` | `viewer.save()` 完成（包括无改动 / 失败返回） | `save()` 的返回结果对象 |
| `error` | 打开、回写或保存回调抛错（含工具栏操作失败） | `{ error, format, filename }` |

事件可通过三种方式接收：`options.onOpen/onChange/onSave/onError` 回调、`viewer.on(...)` 监听、以及 `viewer.root` 上冒泡的 DOM 自定义事件 `ooxml:open` / `ooxml:change` / `ooxml:save` / `ooxml:error`（`event.detail` 同上）。

**保存回写契约**

- 调用时机：仅当 `save()` 检测到实际改动且回写 `report.ok !== false` 时调用 `options.save(payload)`；无改动时直接返回 `{ changed:false, bytes:null, report }`，不调用回调。
- payload 字段：`{ bytes, filename, suggestedFilename, format, report, originalBytes }`。`bytes` 是新的完整 OOXML 字节，宿主持久化它即可；`suggestedFilename` 形如 `原文件名_patched.docx`。
- 返回值：`options.save` 的返回值（或其 Promise 结果）原样放入 `save()` 结果的 `saved` 字段。
- 不传 `options.save`：`save()` 仍会完成回写并返回 `bytes`，由宿主自行下载/上传。
- 失败语义：回写报告 `ok:false` 时返回 `{ ok:false, changed:false, bytes:null, report }` 并触发 `save` 事件，不抛错；解析异常、`patchFile` 抛错或 `options.save` 拒绝时触发 `error` 事件并 reject `save()`。
- 重复保存：`originalBytes` 始终保持本次打开时的基准文件；需要连续保存时请在成功后用返回的 `bytes` 重新 `open()` 或自行调用 service。

最小可运行示例见 [`examples/vanilla/embed.html`](./examples/vanilla/embed.html)。

**演示 GIF**（录制自 `examples/vanilla`，可用 `npm run record:gifs` 复现）：

| DOCX：打开 → 编辑文字 → 保存回写 → 重开校验 | XLSX：单元格编辑回写 |
|---|---|
| ![DOCX demo](./assets/docx-open-edit-save-reopen.gif) | ![XLSX demo](./assets/xlsx-edit-cell-save.gif) |

| PPTX：编辑标题与表格 → 回写 | DeerFlow 示例（详见下一节集成示例） |
|---|---|
| ![PPTX demo](./assets/pptx-edit-title-table-save.gif) | ![DeerFlow demo](./assets/deerflow-office-preview-edit-save.gif) |

> 新增的幻灯片/工作表/表格工具栏与 DOCX 表格单元格编辑已纳入单元/浏览器测试；GIF 仍展示核心编辑→回写流程，可按需执行 `npm run record:gifs` 重录。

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
// xlsx -> { sheets:[{sheetId,name,dimension,cells,merges}], styles }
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

在 Univer 宿主中，典型流程是：用 Univer 开源版做预览/基础 Docs 编辑，再用本包的 `service` 做导入快照与保真回写；`examples/deerflow/host.js` 展示了这种叠加方式（Univer Docs 编辑 DOCX + `MiniPptx` 可编辑视图编辑 PPTX）。注意：Univer Docs 侧 `dataStream` 会把表格块内联，示例宿主会过滤表格块；若需编辑 DOCX 表格单元格，可使用 `mountOoxmlEmbed` 的 HTML 表格快照（`snapshot.tables`）。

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

## Demo 与示例

- `demo.html`：单文件演示页（由 `build.mjs` 内联 `engines/` 生成），支持拖拽 DOCX/XLSX/PPTX，演示保真回写与新增的行列/工作表/幻灯片操作。
- `examples/vanilla/embed.html`：与 DeerFlow 无关的最小宿主嵌入示例，演示 `mountOoxmlEmbed` 挂载、事件、保存回写 hook。
- `examples/deerflow/`：DeerFlow 集成示例窗口，验证 DeerFlow `office-preview` 只读预览 + 本包编辑回写；**仅为示例，不绑定 DeerFlow**。

---

## DeerFlow 集成示例（仅示例，不绑定 DeerFlow）

> 这一节只是示例。本包的核心定位与 API 均不依赖 DeerFlow；没有 DeerFlow 也可以使用 `mountOoxmlEmbed` 或 `@ooxml/pro` 接入任意自托管前端。

### DeerFlow 现状结论（公开仓库核对）

- **DeerFlow 核心没有内建原生 DOCX 可视化解析/预览。**
- `uploads.auto_convert_documents` 开启时，上传文档会通过 MarkItDown / PyMuPDF4LLM 转成 Markdown 给模型阅读（`backend/packages/harness/deerflow/utils/file_conversion.py`，支持 docx/xlsx/pptx），这不属于可视化预览。
- 真正的“预览中间件”是可选前端扩展：`examples/deerflow-extension-office-preview`（默认不安装，需 `deerflow extensions install` 安装并重启 Gateway）。
  - 后端注册：`deerflow_extension_office_preview/__init__.py` 通过 `PluginContribution(BrowserAssets)` 注册静态前端模块。
  - 前端入口：`ui/index.js` 导出 `artifactPreviews` 契约（id `office`，支持 `xlsx/docx/pptx`）；`ui/office-worker.js` 在独立 Worker 中调用 `ui/prepare-document.js`。
  - 解析库：DOCX 用 `docx-preview`，XLSX 用 `ExcelJS`，PPTX 用 `@jvmr/pptx-to-html`。
  - 契约 `ArtifactPreviewContext` 提供 `filename/locale/signal/readFile/onError/getReadingState/saveReadingState`，**当前只读**，没有编辑/写回 API。

### `examples/deerflow/` 演示的叠加方式

本仓库的 `examples/deerflow/` 验证工程不修改 DeerFlow 源码：

1. 通过 DeerFlow 官方 `artifactPreviews.mount(root, context)` 契约挂载 `office-preview` 扩展，用 `readFile()` 提供原文件字节，验证 DOCX/XLSX/PPTX 预览渲染。
2. DOCX：`MiniDocCore.Docx.import(bytes)` → HTML → Univer `convertClipboardHtmlToDocumentData()` → Univer Docs 编辑（`FDocument.getTextRange().setText()`）→ `fDocument.save()`。
3. 适配回写：Univer 的 `body.dataStream` 包含表格单元格与尾部哨兵 LF，示例宿主会去掉表格块（表格 XML 原样保留）和尾部哨兵 LF，再交给 `MiniDocPatch.patchDocx` 按正文段落保真回写。
4. XLSX：用 `mountOoxmlEmbed` 挂载嵌入网格编辑单元格（例如 `F2` → `DeerFlow 编辑款`），`viewer.save()` 触发单元格级保真回写（仅重写变化的 sheet）；嵌入网格的 `+ 工作表 / 重命名 / 删除当前表` 工具栏同步可用。
5. PPTX：DeerFlow 预览展示幻灯片；由于 Univer 1.6.3 没有 presentation 编辑器（无 `@univerjs/presentation` 包），编辑层使用 `MiniPptx.renderPptxHtml(model,{editable:true})` 的 contenteditable 幻灯片视图，DOM 改动经 `applyDomEdits` → `buildSnapshot` → `patchPptx` 回写。`MiniPptx` 新增的 `duplicateModelSlide/deleteModelSlide/moveModelSlide/addTableRow/...` 可供宿主接入工具栏。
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

## 引擎详解：快照与回写协议

### DOCX

**打开 / 导出**

- 打开：`MiniDocCore.Docx.import(bytes)` → `{ html, stats, warnings }`；表格输出为 `<table><tr><th/td>...`，图片转 data URL。
- 从 HTML 新建：`MiniDocCore.Docx.export(rootEl, opts)` → `{ bytes, warnings, stats }`。

**回写快照**（`MiniDocPatch.patchDocx(originalBytes, snapshot, opts)`）

```js
const snapshot = {
  body: {
    dataStream: '第一段\r第二段\r', // 兼容 data_stream；按 \r 分段，按正文段落顺序（不含表格内部段落）
    textRuns: [],
    paragraphs: [],
  },
  // 可选：按文档顺序排列的表格（与 XML 物理行/单元格对齐；行列或段落数不匹配会跳过并上报）
  tables: [
    {
      rows: [
        { cells: [{ paragraphs: ['列A'] }, { paragraphs: ['列B'] }] },
        { cells: [{ paragraphs: ['数据1'] }, { paragraphs: ['数据2'] }] },
      ],
    },
  ],
};
```

- 段落级 LCS 对齐 + 字符级 LCS 差分；未修改字符保留原 `<w:rPr>`；新增段落克隆相邻段落格式（保留标题/列表/对齐等 `w:pPr`）。
- 表格单元格文本走同样的段落 LCS 差分；复杂单元格段落（超链接/域/图形等）有变化则跳过并写入 `report.skipped`。
- 复杂正文段落（超链接/域/图形等）文本变化会跳过并记入 `report.skipped`，不会破坏内部结构。
- 仅重写 `word/document.xml`；样式表、编号、页眉页脚、图片、主题、关系等部件字节级保留。
- 无实际更改时返回 `bytes: null` 且 `report.message = '无变化'`；`opts.minMatch` 默认 `0.5`，对齐率过低返回 `ok:false`。
- `report` 字段：`ok, paragraphs, matched, changed, skipped[], inserted, deleted, tables, tableCellsChanged, matchRate, rewritten?, message`。

### XLSX

**读取 / 回写 / 新建**

- `MiniXlsx.readXlsx(bytes)` → `{ sheets, sharedStrings, styles }`；每张表含 `sheetId/name/state/path/cells(Map)/dimension/rows/merges`，单元格含 `v,t,s,f,raw`。
- `MiniXlsx.patchXlsx(bytes, workbook)`：地址级 Map merge；无改动幂等返回 `bytes:null`。
- `MiniXlsx.buildXlsx(workbook)`：从零生成单文件 xlsx。

**快照结构**

```js
const snapshot = {
  sheets: {
    '1': {                       // 以 sheetId 为键；也可通过 name 匹配
      name: '销售汇总',           // 改名
      cellData: {
        2: { 3: { v: 5999 } },   // 修改
        9: {
          1: { v: 'Summary Cell' },
          2: { f: 'SUM(1,2)', v: 3 },
          3: { v: 1234.5, s: { bl: 1, cl: { rgb: '#ff0000' }, nf: '#,##0.00' } },
        },
      },
      merges: ['A7:D7', 'F9:G10'], // 合并区域更新（省略则不动）
    },
    '2': { name: '配置', deleted: true }, // 删除工作表（至少保留一张）
    new_1: {
      name: '新增表',
      new: true,
      cellData: { 1: { 1: { v: 'New Sheet Cell' } } },
      merges: ['A5:B5'],
    },
  },
};
```

- 字符串一律写 `inlineStr`，不碰 `sharedStrings.xml`；样式只追加 `cellXf/font/fill/numFmt`，原有条目不动，仅改被编辑单元格的 `s`。
- 基础样式字段：`bl` 加粗、`it` 斜体、`ul` 下划线、`st`/`strike` 删除线、`cl`/`color` 字体色、`fs` 字号、`ff` 字族、`bg`/`bgColor` 填充、`ht` 水平对齐、`vt` 垂直对齐、`tb` 自动换行、`nf`/`numFmt`/`numberFormat` 数字格式（内置 id 或自定义格式码）。
- 写公式会删除旧缓存值（除非显式传 `v`）并在 `workbook.xml` 置 `fullCalcOnLoad="1"`，让 Excel/LibreOffice 打开时重算；公式格删除需显式 `null` 或 `{ deleted:true }`。
- 合并区域内的空格子不会被删除；合并区按 `snapshot.merges` 规范化去重写入；`applyMerges` 保留 `sheetData` 外其他结构（条件格式/数据验证/图表/冻结窗格等）。
- 工作表新增/删除/重命名同步维护 `xl/workbook.xml`、`xl/_rels/workbook.xml.rels`、`[Content_Types].xml`，删除时清理对应 worksheet/rels 部件；未改动部件字节级保留。
- `report` 字段：`ok, sheets[], stylesAdded, numFmtsAdded, formulasTouched, sheetsAdded, sheetsDeleted, sheetsRenamed, mergesUpdated, changedParts[], skipped[], message`。

**明确不支持**：行/列插入删除（原因见[未做项与原因](#未做项与原因)）；样式不覆盖边框/保护/条件格式编辑；不做公式引用重写。

### PPTX

**读取与可编辑模型**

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

**模型级编辑辅助（供宿主 UI 调用）**

```js
MiniPptx.duplicateModelSlide(model, index, at?);  // 复制幻灯片（插入到 index+1 或 at）
MiniPptx.deleteModelSlide(model, index);          // 删除（至少保留 1 张）
MiniPptx.moveModelSlide(model, from, to);         // 重排
MiniPptx.addTableRow(shape, at?);                 // 表格尾部/指定位置加行
MiniPptx.deleteTableRow(shape, at?);              // 删行（至少保留 1 行）
MiniPptx.addTableColumn(shape, at?);              // 加列
MiniPptx.deleteTableColumn(shape, at?);           // 删列（至少保留 1 列）
```

**快照与回写协议**

```js
const snapshot = MiniPptx.buildSnapshot(model);
// {
//   width, height,
//   slides: [
//     {
//       index, part,
//       shapes: [
//         { id, name, order, kind:'shape', paragraphs:['...'] },
//         { id, name, order, kind:'table', rows:[[{ paragraphs:['...'] }]] },
//         { new:true, kind:'shape', name:'Added Box', x,y,cx,cy, paragraphs:['...'] }, // 新增文本框
//         { id, name, order, kind:'shape', deleted:true },                          // 删除形状
//       ],
//     },
//     { duplicateOf: 'ppt/slides/slide1.xml', shapes: [...] },                      // 复制页
//     { newSlide: true, layoutPart?, shapes: [...] },                               // 空白新页
//     { part: 'ppt/slides/slide2.xml', deleted: true },                             // 删除页
//   ],
// }

const { bytes: out, report } = await MiniPptx.patchPptx(originalBytes, snapshot);
```

- 无改动时返回 `bytes: null` 且 `report.changedParts=[]`（幂等）。
- `report` 字段：`ok, slides, slidesTouched, shapes, tables, paragraphsChanged, paragraphsInserted, paragraphsDeleted, rewritten, slidesAdded, slidesDeleted, slidesReordered, shapesAdded, shapesDeleted, tableRowsAdded, tableRowsDeleted, tableColsAdded, tableColsDeleted, deletedParts[], skipped[], changedParts[], message`。
- 只重写 `changedParts` 中列出的 slide XML 及必要的 `ppt/presentation.xml`、`ppt/_rels/presentation.xml.rels`、`[Content_Types].xml`；母版、版式、主题、图片、备注（未改动时）、图表、关系表等其余 ZIP 部件**逐字节原样带回**。
- 幻灯片复制：复制源 slide XML/rels，过滤 notes/comments/updateInfo 关系，重新分配 slide 部件与 `sldIdLst` / rels / Content_Types；删除页：移除 slide 节点、rels、notes 及 CT override。
- 表格行列增删：在无合并单元格场景按目标行列数克隆/裁剪行列，更新 `tblGrid` 与表框 ext；检测到合并单元格时跳过结构变更并上报 `skipped`，仍按原坐标回写单元格文本。
- 段内字符级 LCS 差分：未修改字符保留原 `<a:rPr>`；整段改写时套用该段主导 run 格式或 `endParaRPr`；段落增删克隆相邻段落格式。
- 同一页中出现重复 shape id（部分生成器会这样）按 `order` + `kind` + `name` 消歧，避免误配。
- 复杂段落（含 `a:fld` 域/公式/图形等）如果文本变化会跳过并记入 `report.skipped`。
- 不支持：图片替换、备注读写、动画/图表内容编辑、SmartArt 内容编辑；`exportFile` 不支持从零新建 PPTX。

---

## 特性对比表（客观边界）

| 维度 | Univer Pro / 商业 Office SDK | `docx-preview` 等纯预览库 | 本包（OOXML Fidelity Kit） |
|---|---|---|---|
| 授权 / 成本 | 商业授权（按官方定价页） | 开源/各自许可 | MIT，免费自托管 |
| 运行时依赖 | Univer + 转换后端/服务 | 轻量预览库，通常无后端 | 运行时零依赖，纯前端/Node 引擎 |
| 覆盖格式 | XLSX / DOCX / PPTX / PDF / CSV / TSV 等（受许可与后端限制） | 通常以 DOCX 只读预览为主 | DOCX / XLSX / PPTX（无 PDF/Markdown/OFD） |
| 预览 | 完整 Office 级渲染/编辑器 | DOCX 只读预览 | 语义 HTML / 网格 / MiniPptx HTML 近似预览 |
| 可编辑范围 | 完整的 Docs/Sheets/Slides 编辑能力 | 通常不提供编辑 | 基础文本、单元格、样式、表格、工作表、幻灯片结构编辑 |
| 保真回写 | 通过转换重新生成（非字节级原文件补丁） | 无写回 | 针对原文件字节只改目标部件，其余字节级保留 |
| 从零新建 / 格式转换 | 支持多格式导入导出与转换 | 无 | DOCX/XLSX 可从零新建；PPTX 仅基于原文件回写；不做格式互转 |
| 协同 / 服务端 / AI SDK | 支持（商业） | 无 | 无（仅本地引擎与嵌入 API） |
| 适合场景 | 需要完整 Office 能力的商业产品 | 只需要 DOCX 预览 | 自托管文档库、内网工具、Agent 产物基础编辑、需要保留原文件结构的场景 |

> 取舍：本包的目标不是复刻完整 Office 排版或转换引擎，而是在**不引入转换后端/商业许可**的前提下，尽可能保住原文件结构并补齐基础编辑。复杂排版、分页、图表/动画编辑和完整格式转换请使用专业 Office 引擎或 Univer Pro。

---

## 仓库结构

```
.
├── demo.html                     单文件功能演示（拖拽 docx/xlsx/pptx，演示回写与编辑工具栏）
├── build.mjs                     把 engines 内联成 demo.html
├── assets/                       演示 GIF（docx/xlsx/pptx + DeerFlow，960px / 10fps）
├── engines/                      零运行时依赖浏览器引擎
│   ├── core.js                   ZIP（手写 deflate-raw + CRC32）+ DOCX 导入/导出
│   ├── patch.js                  DOCX 文本级差分回写 + 表格单元格编辑
│   ├── xlsx.js                   XLSX 读取/回写（工作表/合并区/样式/数字格式）/新建
│   ├── pptx.js                   PPTX 读取/预览 HTML/模型编辑辅助/快照/回写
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

---

## 测试与验证

```bash
npm test             # 单元测试全量（Node 22 环境验证通过）
npm run test:browser # Playwright Chromium：demo.html + examples/vanilla
npm run test:integration  # DeerFlow 示例端到端（需 DEERFLOW_DIR，或使用默认参考路径）
```

单元测试与浏览器测试覆盖：

- **DOCX 基础**（`test-import-real` / `test-patch` / `test-patch-complex` / `test-roundtrip`）：导入语义 HTML；段落级对齐与字符级差分；复杂段落（超链接/域）跳过并上报；HTML → DOCX → HTML 往返 14/14 结构抽查。
- **DOCX 表格单元格**（`test-docx-tables.mjs`）：修改 2×3 表格单元格并重开校验；正文与非 `document.xml` 部件字节级一致；重开无改动幂等（`bytes:null`）；正文与表格混合编辑；表格行列数不匹配安全跳过；LibreOffice PDF 校验（文本包含改后单元格）。
- **XLSX 基础**（`test-xlsx` / `test-xlsx-sst` / `test-xlsx-noop`）：修改/新增/删除单元格、共享字符串不碰、样式与公式、无改动幂等。
- **XLSX 扩展**（`test-xlsx-extended.mjs`）：工作表重命名/删除/新增；合并区域读写更新；数字格式（内置/自定义格式码）；公式 + `fullCalcOnLoad`；条件格式/数据验证保留；非改动部件字节级一致；重开幂等；删除最后一张表被拒绝；LibreOffice PDF 校验。
- **PPTX 基础**（`test-pptx.mjs`）：无改动幂等；标题编辑保留 bold/color；混排 run 保留；项目符号段落增删；表格单元格回写；非改动部件字节级一致；重开幂等；非法输入报错；LibreOffice PDF 文本校验。
- **PPTX 扩展**（`test-pptx-extended.mjs`）：幻灯片复制/重排/删除/空白新建；仅必要元数据部件变化；删除页部件清理与新页部件创建；表格 3×3→4×4 与 2×2 行列增删；文本框新增/删除；LibreOffice PDF 校验；重开幂等。
- **服务封装**（`test-pkg.mjs`）：`detectFormat`、`importFile/patchFile` 全链路（含 XLSX merges 字段）、`exportFile` 预期行为、preset 注册。
- **demo.html**（`test-demo-browser.mjs`）：Playwright 打开 PPTX、编辑标题、回写下载、重新解析校验。
- **examples/vanilla**（`examples/vanilla/test-browser.mjs`）：`mountOoxmlEmbed` 挂载 DOCX/XLSX/PPTX 预览并编辑，调用 `save()` 触发宿主保存回调下载，输出文件重开校验（DOCX 保留 strong/em/color，XLSX 单元格改动生效，PPTX 保留标题样式），事件与保存 hook 均触发。
- **examples/deerflow**（`examples/deerflow/test-browser.mjs`）：挂载 DeerFlow 官方 `office-preview` 扩展验证 DOCX/XLSX/PPTX 预览；Univer Docs 编辑 DOCX 并回写；MiniPptx 编辑 PPTX 标题与表格单元格并回写；嵌入网格编辑 XLSX 并回写；重开校验与 LibreOffice PDF 校验。
- **GIF 录制脚本**（`scripts/record-demo-gifs.mjs`）：Playwright 截图帧 + ffmpeg 调色板生成 960px / 10fps 演示 GIF，并在录制过程中断言回写文件重开校验结果。

> 本仓库当前未配置 GitHub Actions CI；README 顶部的 tests 徽章是仓库脚本状态的静态说明，请以本地/流水线实际运行 `npm test` / `npm run test:browser` / `npm run test:integration` 的结果为准。

---

## 已知限制与注意事项

1. DOCX 快照需按正文段落顺序提供且不含表格内部段落；表格通过可选 `snapshot.tables` 单独提供（`mountOoxmlEmbed` 会自动收集 HTML 表格）。行列或段落数不匹配的表格会整体/逐格跳过并写入 `report.skipped`。
2. DOCX 整段改写会套用该段主导格式，不逐字继承；复杂段落（超链接/域/图形等）文本变化会跳过并记录；表格结构增删、图片替换、列表/标题级别变更未提供。
3. PPTX 字体渲染依赖系统字体；HTML 预览为基于 OOXML 几何的近似渲染，不等同于 PowerPoint 排版引擎。
4. PPTX 组合内形状展平展示与编辑；未实现组合变换内旋转/裁剪等高级效果；表格局限于无合并单元格结构变更；图片替换、备注读写、SmartArt/动画/图表内容不编辑。
5. XLSX 行列增删不支持；XLSX 用 DOMParser 全量解析，超大数据量建议自行替换流式解析；高级样式（边框/保护/条件格式编辑）未覆盖。
6. 嵌入视图中的 DOCX 编辑以正文段落与表格单元格文本为主，不提供富文本工具栏；需要更完整的 Docs 编辑体验时可像 `examples/deerflow` 那样叠加 Univer Docs。
7. 示例与验证中 Univer 使用 1.6.3；Univer 目前没有开源 presentation 编辑包，因此 PPTX 编辑层由本项目自带 `MiniPptx` 承担。
8. DeerFlow 的 `artifactPreviews` 预览契约当前只读，不含保存/写回 API；集成示例中的写回由宿主下载动作模拟，接入真实宿主时需自行提供保存接口。
9. `mountOoxmlEmbed` 的 `originalBytes` 在打开后保持基准不变；连续编辑多次保存时请以返回的 `bytes` 重新 `open()` 或调用底层 service。

---

## 公开资料参考

以下链接用于核实 Univer 能力与文件类型边界（核实日期：2026-12-14）：

- Univer 定价与开源/商业能力范围：<https://univer.ai/pricing/>
- Univer 文件转换总览（`ExchangeFormat`、转换后端）：<https://docs.univer.ai/overview/features/shared/file-conversion>
- Univer Docs 导入/导出：<https://docs.univer.ai/guides/docs/features/import-export>
- Univer Sheets 导入/导出：<https://docs.univer.ai/guides/sheets/features/import-export>
- Univer Slides 导入/导出：<https://docs.univer.ai/guides/slides/features/import-export>
- Univer Slides 指南：<https://docs.univer.ai/guides/slides>
- Univer PDF 指南：<https://docs.univer.ai/guides/pdfs>
- Univer PDF 导入/导出：<https://docs.univer.ai/guides/pdfs/features/import-export>
- Univer PDF 功能页：<https://docs.univer.ai/overview/features/pdf>
- `@univerjs-pro/exchange-client` 参考：<https://docs.univer.ai/reference/packages/plugins/univerjs-pro/exchange-client>
- Univer Server 导入/导出（Node）：<https://docs.univer.ai/server/import-export/node>

---

## 贡献与致谢

欢迎提交 Issue / PR 改进引擎、测试与文档。贡献前请尽量：

1. 保持零运行时依赖与“只重写改动部件、其余字节级保留”的保真原则；
2. 为新功能补充单元测试（幂等、重开校验、非改动部件字节一致、LibreOffice 可打开）并更新本 README 的能力/限制说明；
3. 如新增 UI 入口，同步更新 `demo.html`（`build.mjs`）、`examples/vanilla` 与相关浏览器测试。

---

## License

MIT，见 [LICENSE](./LICENSE)。

仓库地址：<https://github.com/wmym/univer-ooxml-kit>
