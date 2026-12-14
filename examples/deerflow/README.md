# DeerFlow 集成示例（仅示例，不是本仓库的依赖）

本目录演示：如果宿主已经是 DeerFlow，如何把本仓库的 OOXML 编辑/回写能力叠加到 DeerFlow 的 `office-preview` 预览扩展上。它不修改 DeerFlow 源码，也不代表本包绑定 DeerFlow。

- `host.html` / `host.js`：挂载 DeerFlow 的 `artifactPreviews` 契约（只读预览），并用 Univer Docs（DOCX）与 `MiniPptx` 可编辑视图（PPTX）做基础编辑与保真回写。
- `build.mjs`：esbuild 打包宿主页与 Univer。
- `test-browser.mjs`：Playwright 端到端验证（打开、编辑、回写、重开、LibreOffice PDF 校验）。

运行：

```bash
npm install
npm run build:deerflow
DEERFLOW_DIR=/path/to/deer-flow npm run test:integration
```

本环境默认参考路径为 `../univer-ooxml-kit-ref/deer-flow-main`；如果不存在 DeerFlow 的 `examples/deerflow-extension-office-preview`，测试会跳过并说明原因。
