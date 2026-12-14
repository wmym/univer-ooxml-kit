# DeerFlow 集成示例（可运行案例，不绑定 DeerFlow）

本目录演示：当宿主是 DeerFlow 时，如何在不修改 DeerFlow 源码的前提下，把 OOXML Fidelity Kit 的本地编辑与保真回写能力叠加到 DeerFlow 官方 `office-preview` 预览扩展之上。它只是**宿主示例**，本仓库核心 API 不依赖 DeerFlow。

![DeerFlow office-preview + OOXML Fidelity Kit 集成演示](../../assets/deerflow-office-preview-edit-save.gif)

## 1. 前提与环境

- **Node.js + npm 依赖**：在仓库根目录执行 `npm install`（含 `esbuild`、Univer 1.6.3、`jsdom` 等）。
- **DeerFlow 的 office-preview 扩展**：DeerFlow 仓库中提供 `examples/deerflow-extension-office-preview`（默认不安装，需在 DeerFlow 中启用该扩展并重启 Gateway）。本示例读取其中的静态产物：
  - 静态入口：`<DEERFLOW_DIR>/examples/deerflow-extension-office-preview/deerflow_extension_office_preview/static/dist/index.mjs`
  - 若目录不存在，浏览器测试会打印原因后跳过；`serve.mjs` 会直接报错退出。
- **`artifactPreviews` 契约（只读预览）**：静态入口默认导出 `artifactPreviews` 数组，本示例查找 `id === 'office'` 的项并调用：
  ```js
  ext.mount(container, {
    filename,                // 当前文件名
    locale: 'en-US',
    signal,                  // AbortController.signal，卸载时 abort
    readFile: async () => buffer.slice(0), // 返回 ArrayBuffer 副本
    onError: (e) => {},
    getReadingState: () => undefined,
    saveReadingState: () => {},
  });
  ```
  `ext.extensions` 声明支持的扩展名（`docx` / `xlsx` / `pptx`），`ext.mount()` 返回带 `dispose()` 的预览实例。**该契约只读，没有保存或写回接口**。
- **浏览器自动化（测试 / 录制 GIF）**：Playwright + Chromium；若未安装全局 `playwright`，脚本会尝试从 `npm root -g` 加载。
- **LibreOffice + pdftotext（可选）**：`test-browser.mjs` 在 `/usr/bin/soffice`、`/usr/bin/pdftotext` 存在时额外导出 PDF 复核编辑结果。
- **ffmpeg / ffprobe（仅重新录制 GIF 需要）**：见根目录 `scripts/record-demo-gifs.mjs`。

## 2. 接入方式（宿主侧步骤）

真实 DeerFlow 中预览扩展由 `artifactPreviews` 契约托管；下面的最小改动示意在宿主工作区同时渲染“左侧只读预览 + 右侧可编辑层”。本目录的 `host.html` / `host.js` 是可直接运行的实现。

1. **挂载 DeerFlow office-preview（只读）**：
   ```js
   const mod = await import('/deerflow/static/dist/index.mjs');
   const ext = (mod.default?.artifactPreviews || []).find((p) => p.id === 'office');
   const controller = new AbortController();
   const bytes = await host.readArtifactBytes(filename); // 宿主已有文件读取逻辑
   const preview = ext.mount(previewEl, {
     filename,
     locale: 'en-US',
     signal: controller.signal,
     readFile: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
     onError: (e) => console.error(e),
     getReadingState: () => undefined,
     saveReadingState: () => {},
   });
   // 切换文件时：controller.abort(); preview.dispose();
   ```

2. **DOCX：本地编辑层 + 保真回写**
   - 用 `MiniDocCore.Docx.import(bytes)` 得到语义 HTML，导入 Univer Docs 编辑（示例中 `openDocxInUniver()`）。
   - 保存时取 `fDocument.save()` 的 `body.dataStream`，注意两处适配（`univerDocxSnapshot()`）：
     - Univer 会把表格单元格内联进 `dataStream`；`patchDocx` 按正文段落对齐、表格 XML 原样保留，因此先去掉 `\u001a...\u000f` 表格块；
     - 去掉 Univer 末尾多余的哨兵 LF（`dataStream` 以 `\r\n` 结束时裁掉末尾 `\n`）。
   - 调用 `MiniDocPatch.patchDocx(originalBytes, snapshot)`，只重写发生变化的段落，`<strong>`/`<em>`/颜色/标题等样式保留。
   - 没有 Univer 时，也可以直接用 `mountOoxmlEmbed` 的 DOCX contenteditable 预览编辑（见 `examples/vanilla`）。

3. **XLSX：`mountOoxmlEmbed` 单元格编辑 + 回写**
   ```js
   const viewer = await mountOoxmlEmbed(editorEl, { filename, bytes, editable: true });
   // 用户在表格中 contenteditable 编辑单元格后：
   const result = await viewer.save();
   // result = { ok, changed, bytes, report, ... }
   ```
   示例宿主还可以在挂载时传入 `save` 回调，让 `viewer.save()` 在检测到改动且 `report.ok !== false` 时直接把完整字节交给宿主持久化；`host.js` 为演示改为显式调用 `viewer.save()` 并下载 `book_real_patched.xlsx`。

4. **PPTX：MiniPptx 可编辑视图 + 回写**
   - Univer 1.6.3 没有 presentation 编辑包，因此用 `MiniPptx.readPptx(bytes)` + `MiniPptx.renderPptxHtml(model, { editable: true })` 渲染可编辑幻灯片。
   - 编辑标题（`[data-pptx-slide="0"] [data-pptx-edit="1"]`）与第 3 页表格单元格（`[data-pptx-slide="2"] ... [data-cell-r="1"][data-cell-c="1"]`）。
   - 保存时 `applyDomEdits(model, container)` → `buildSnapshot(model)` → `patchPptx(originalBytes, snapshot)`，只重写被修改的 `ppt/slides/slideN.xml`。

5. **宿主保存接口（写回契约）**
   - `artifactPreviews` 契约本身**只读**；保存动作需要宿主自己提供持久化能力：下载保存、`POST /api/...`、对象存储或宿主已有的 artifact 写接口。
   - 在示例中，保存按钮调用 `downloadBytes(bytes, suggestedFilename)` 模拟宿主拿到字节并保存/下载，状态栏显示 `保存回写成功：宿主保存接口已收到 N bytes ...`。接入真实 DeerFlow 时，将 `downloadBytes` 替换为宿主的保存 API 即可。
   - 如果使用 `mountOoxmlEmbed`，推荐直接传入 `save: async ({ bytes, filename, suggestedFilename, format, report }) => hostSave(...)`；保存回调只在有改动且回写成功时触发。

6. **重新打开校验**
   - 保存后重新挂载 DeerFlow 预览、重开编辑器，并用引擎重新解析回写字节；`test-browser.mjs` 还额外用 LibreOffice 转 PDF 检查文本。
   - 示例 `重新打开校验` 按钮会校验 DOCX（编辑文字 + strong/em/color）、XLSX（F2 = `DeerFlow 编辑款` + 2 个工作表）、PPTX（3 页 + 标题 `Quarterly Review 2026` + 表格单元格 `Very High`）。

> 最小改动伪代码（宿主侧，仅示意；本仓库未向 DeerFlow 提交源码补丁）：
> ```js
> // 在宿主 artifact 预览旁增加编辑区，复用同一个文件字节
> const preview = officePreview.mount(previewHost, context); // 保持只读
> const viewer = await mountOoxmlEmbed(editorHost, {
>   filename,
>   bytes: new Uint8Array(await context.readFile()),
>   editable: true,
>   save: async (payload) => hostArtifactApi.save(payload.bytes, payload.suggestedFilename),
> });
> ```
> DOCX 如需 Univer Docs 编辑体验，按上文第 2 步使用 Univer 插件形态与 `patchDocx`；PPTX 按第 4 步使用 `MiniPptx` 可编辑视图。

## 3. 真实前后样例（已提交，可离线打开）

`files/` 下的文件由 `make-files.mjs` 从仓库 `samples/` 生成，可直接用 Office / LibreOffice 打开对照：

| 格式 | 编辑前 | 编辑后 | 修改内容 |
|---|---|---|---|
| DOCX | `files/word_before.docx`（37,611 bytes） | `files/word_edited.docx`（37,412 bytes） | 二级标题 → `二级标题（DeerFlow 编辑）`；正文蓝色文字 → `以及DeerFlow编辑的蓝色`；加粗/斜体/颜色保留 |
| XLSX | `files/book_before.xlsx`（7,935 bytes） | `files/book_edited.xlsx`（7,985 bytes） | `销售明细` 工作表 `F2`：`旗舰款` → `DeerFlow 编辑款`；保留两个工作表及其他单元格 |
| PPTX | `files/pptx_before.pptx`（71,473 bytes） | `files/pptx_edited.pptx`（19,989 bytes） | 第 1 页标题 → `Quarterly Review 2026`；第 3 页表格单元格 → `Very High`；保留标题样式与未改动部件 |

说明：PPTX 输出经过引擎重新打包，ZIP 压缩后的文件体积可能变化；引擎测试会校验未修改的 ZIP 部件逐字节一致，编辑仅重写 `ppt/slides/slide1.xml`、`ppt/slides/slide3.xml`。

## 4. 运行与复现

```bash
# 在仓库根目录
npm install

# 生成 examples/deerflow/files/*（编辑前后真实样例）
npm run fixtures:deerflow

# 打包示例宿主（esbuild + Univer）
npm run build:deerflow

# 手动运行示例宿主（默认 http://127.0.0.1:8787/）
DEERFLOW_DIR=/path/to/deer-flow npm run serve:deerflow
# 可用 PORT=8790 修改端口；本环境默认参考目录为 ../univer-ooxml-kit-ref/deer-flow-main

# 自动化浏览器测试（DOCX / XLSX / PPTX + LibreOffice PDF 校验）
DEERFLOW_DIR=/path/to/deer-flow npm run test:integration

# 重新录制 GIF（可选；需要 ffmpeg/ffprobe，默认同时录制 3 张 vanilla + 1 张 DeerFlow）
npm run record:gifs
node scripts/record-demo-gifs.mjs deerflow
```

`serve.mjs` 只提供本地静态路由（宿主页、`/examples/deerflow/*`、`/engines/*`、`/fixtures/*` 和 `/deerflow/*` 扩展静态文件），不会启动或修改 DeerFlow 后端。

## 5. 自动化测试覆盖

`test-browser.mjs`（`npm run test:integration`）在真实 Chromium 中验证：

1. 通过 `artifactPreviews` 契约挂载 DeerFlow `office-preview`，确认 `docx` / `xlsx` / `pptx` 扩展声明且分别渲染预览内容。
2. DOCX：Univer Docs 打开并编辑两处文字 → 回写 `word_patched.docx`（校验 `report.changed === 2`）→ 预览/编辑器/引擎重读校验，保留 strong/em/color/标题标签。
3. PPTX：MiniPptx 打开 3 页 → 编辑标题与第 3 页表格单元格 → 回写 `pptx_patched.pptx`（只重写 `slide1.xml`、`slide3.xml`）→ 重开校验标题、表格单元格和标题样式。
4. XLSX：嵌入网格打开 2 个工作表 → 编辑 `F2` 为 `DeerFlow 编辑款` → 回写 `xlsx_patched.xlsx`（校验 `销售明细 modified >= 1`）→ 重开校验单元格、工作表数量、嵌入网格和 DeerFlow 预览。
5. 若存在 LibreOffice / pdftotext，将三个回写文件转 PDF 并检查编辑文本出现在 PDF 中。
6. 测试输出位于 `examples/deerflow/output/`（被 `.gitignore` 忽略），可手动打开检查。

## 6. 限制与注意事项

- **预览契约只读**：DeerFlow `artifactPreviews` 当前不提供保存/写回 API；写回必须由宿主提供保存接口（下载、后端文件 API、对象存储等），本示例用浏览器下载模拟。
- **不修改 DeerFlow**：本目录仅作为宿主集成示例，不包含对 DeerFlow 源码的修改，也不把 DeerFlow 作为依赖。
- **`readFile` 返回 ArrayBuffer**：示例中每次复制一份 `ArrayBuffer`，避免预览扩展持有共享缓冲区；切换文件时调用 `controller.abort()` 与 `preview.dispose()`。
- **DOCX 编辑边界**：Univer `dataStream` 中的表格块与末尾哨兵需按示例适配；复杂段落（超链接/域/图形等）文本变化会被跳过并记录在 `report.skipped`；整段改写套用该段主导格式。
- **PPTX 限制**：Univer 1.6.3 无 presentation 编辑包，PPTX 使用 `MiniPptx`；不支持幻灯片增删/重排、表格行列增删、图表/动画内容编辑、图片替换；HTML 预览是基于 OOXML 几何的近似渲染。
- **XLSX 限制**：嵌入网格提供单元格级编辑，不支持行列插入/删除；需要完整 Sheets 编辑能力可自行用 Univer Sheets + 本包 `service` 做导入/回写。
- **Univer Pro 边界**：本示例用开源 Univer 核心 + 本包保真回写替代部分文件交换能力，不包含实时协同、完整排版/打印/转换服务或高级 Docs 特性。

## 7. 目录文件

- `host.html` / `host.js`：可运行宿主页；左侧挂载 DeerFlow `office-preview`，右侧叠加 Univer Docs（DOCX）/ `mountOoxmlEmbed` 网格（XLSX）/ MiniPptx（PPTX），工具栏支持打开、编辑、保存回写、重开校验。
- `build.mjs`：用 esbuild 打包 `host.js`（输出到被忽略的 `dist/`）。
- `serve.mjs`：本地静态服务器（默认端口 8787，支持 `PORT` / `DEERFLOW_DIR`）。
- `make-files.mjs`：生成 `files/` 下的编辑前后样例文件。
- `files/`：真实 DOCX / XLSX / PPTX 编辑前后样例（已提交）。
- `test-browser.mjs`：Playwright 端到端自动化测试。
