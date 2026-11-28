# 更新日志

## v1.4.0 — 直接下载 Excel（默认），保留单元格格式

### 新增

- **新增「Excel 工作簿（.xlsx）」导出，并设为默认格式。**
  - 直接在浏览器本地生成标准 `.xlsx`（OOXML + ZIP），无需装 Office、无需联网、无需第三方库。
  - 保留单元格格式：字体名 / 字号 / 字体颜色 / 加粗 / 斜体 / 下划线 / 删除线 / 上下标、单元格底色（纯色与常见图案填充）、四边框样式与颜色、水平 & 垂直对齐、自动换行、缩进、旋转角度、数字格式、合并单元格、行高、列宽。
  - 多选工作表时合并为**一个工作簿**，每张表一个工作表标签（名称自动处理 31 字符限制、非法字符和重名）。
  - 数字写成真正的数值单元格并套用原数字格式（百分比、小数位、日期等），可在 Excel 中继续计算。
- **单元格内嵌图片（WPS DISPIMG）会一起导出到 Excel。**
  - 从 `bookData.private.cellImgShapeLayer` 找到图片 shape，经 `shapeScheduler.shapeIdMapSha1` 取 sha1，再用 `_imageManager.getImageUrl()` 拿签名 URL；
  - 自动转成 PNG（兼容不支持 webp 的 Excel），写入 `xl/media/`，并用 `xl/drawings/drawingN.xml` 按原单元格范围（含合并单元格）锚定；
  - 图片加载有重试；实在取不到时会把 `=DISPIMG(...)` 原样保留为文本，避免丢信息。
- 修正 WPS 行高 / 列宽单位（内部 twips → 像素/磅），保证列宽、行高和图片锚定尺寸与页面一致。
- 金山/WPS 样式读取：`sheetData.getXf(row, col)` → `getFont()` / `getFill()` / `getDgTop()` / `getClrTop()` / `getAlcH()` / `getAlcV()` / `getWrap()` / `getNumfmt()`，并带 `getIxf()` 兜底。
- 腾讯文档样式读取：`cell.style` → `font` / `fill` / `alignment` / `border` / `numberFormat`，兼容 `fill.key` 中编码的颜色值。
- 内容脚本新增二进制下载通道（base64 → Blob），Excel 文件不会经过弹窗中转，避免大文件消息超限。

### 变更

- `manifest.json` 版本号升至 `1.4.0`，描述更新为「Excel（保留格式）/ TSV / CSV / JSON」。
- `popup.html` / `popup.js`：
  - 格式下拉默认选中 Excel，并显示格式说明；
  - Excel 模式文件名改为 `文档名.xlsx`（多表合一）；
  - 导出提示区分「生成 Excel」与普通格式。
- `content.js`：`export-download` 支持 `format: "xlsx"`，新增 `downloadBase64()`；Excel 超时放宽到 5 分钟。
- `README.md`：补充 Excel 导出原理、样式范围、数字格式和已知限制。

### 兼容性

- TSV / CSV / JSON / 剪贴板的行为保持不变（仍然只含文本，不带格式）。
- 金山文档 / WPS 365：样式读取失败时（引擎版本差异）自动降级为「只导出数值/文本」，不会影响原有导出。
- 腾讯文档：同样支持新增的 `cell.style`；老版本模型没有 `style` 时自动降级。
- 需要 Chrome / Edge 111+ 的部分与 v1.3.0 相同。

## v1.3.0 — 支持腾讯文档在线表格

### 新增

- 支持 `docs.qq.com/sheet/...` 腾讯文档在线表格的扫描与导出（TSV / CSV / JSON / 剪贴板）。
- 腾讯文档适配层：
  - 工作表列表：`SpreadsheetApp.workbook.worksheetManager.getSheetList()`
  - 有效范围：`sheet.cellDataGrid.usedRange`
  - 单元格：`sheet.getCellDataAtPosition(row, col).formattedValue.value / .value`
- 腾讯文档专用「表格模型诊断」：比较显示值与底层值，判断打码发生在显示层还是数据/模型层。
- `console-fallback.js` 同步支持腾讯文档（控制台免安装版）。
- 多工作表导出 JSON 时合并为一个文件（修复原有多表 JSON 文件名不匹配的问题）。
- JSON 下载不再添加 UTF-8 BOM，避免部分解析器 `JSON.parse` 失败。
- 工作表名称在弹窗中做 HTML 转义，避免特殊字符破坏 UI。

### 变更

- `manifest.json`：
  - 新增 `*://*.docs.qq.com/*` host permission / content script 匹配；
  - 腾讯文档使用 `"world": "MAIN"` 在页面世界注入 `inject.js`（Chrome / Edge 111+），避开页面 CSP 对脚本标签注入的限制；
  - 版本号升至 `1.3.0`。
- `inject.js`：重构为「平台适配层」，金山/WPS 与腾讯文档共用抽取、序列化和下载协议。
- `popup.js` / `popup.html`：平台识别、腾讯文档模型诊断 UI、错误提示和 URL 校验。

### 兼容性

- 金山文档 / WPS 365：行为保持不变，仍使用原有的 `APP.workbook` 数据模型和 `probe.js` 网络探针。
- 腾讯文档：仅支持「在线表格」`/sheet/`，暂不支持 `/smartsheet/` 智能表格、文字文档和幻灯片。
- 腾讯文档的 `world: "MAIN"` 需要 Chrome / Edge 111+；更老版本会尝试脚本标签兜底，但可能被 CSP 拦截。
