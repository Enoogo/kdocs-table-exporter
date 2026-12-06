<p align="center">  
  <img src="Pictures/hero.png" alt="KDocs 表格导出器">  
</p>

<p align="center">  
  <a href="#更新日志"><img src="https://img.shields.io/badge/version-v1.4.0-1a7f37?style=flat-square" alt="version"></a>  
  <a href="manifest.json"><img src="https://img.shields.io/badge/manifest-v3-1a7f37?style=flat-square" alt="manifest v3"></a>  
  <img src="https://img.shields.io/badge/Chrome%20%7C%20Edge-111%2B-1a7f37?style=flat-square" alt="platform">  
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-2563eb?style=flat-square" alt="license"></a>  
  <img src="https://img.shields.io/badge/data-never%20leaves%20browser-0f172a?style=flat-square" alt="privacy">  
</p>

<p align="center">  
  把 canvas 渲染、禁止复制的在线表格，一键变成<b>保留格式的 Excel</b>。  
</p>

---

## 目录

[它治什么病](#它治什么病) · [能力一览](#能力一览) · [导出效果](#导出效果) · [支持范围](#支持范围) · [安装](#安装) · [使用](#使用) · [格式怎么选](#四种格式怎么选) · [工作原理](#工作原理) · [脱敏探针](#probe) · [已知限制](#已知限制) · [常见问题](#常见问题) · [项目结构](#项目结构)

---

## 它治什么病

| 你遇到的情况                  | 常规办法                             | 这里                                  |
| ----------------------- | -------------------------------- | ----------------------------------- |
| 表格用 canvas 画出来，框选复制全是乱的 | SuperCopy、Simple Allow Copy 一类插件 | 不依赖选区，直接读页面的 JS 数据模型                |
| 文档被设为**只读 / 禁止复制**      | 基本无解                             | 只锁了 UI，数据仍在模型里，照样导出                 |
| 几百行 × 几十列，想整表拿走         | 手动分屏复制、一列列粘                      | 一次导出整表，自动裁掉尾部空行空列                   |
| 粘进 Excel 后颜色、合并、边框全丢    | 再手动排一遍版                          | Excel 模式复刻字体、底色、边框、合并、行高列宽          |
| 报名表里贴的截图要一起带走           | 一张张另存再插回去                        | WPS 单元格内嵌图片（DISPIMG）转 PNG 一起嵌进 xlsx |
| 想喂给脚本处理                 | 复制出来再清洗                          | CSV / TSV / JSON 直出                 |

## 能力一览

**导出** — 金山文档 / WPS 365 / 腾讯文档在线表格，任意工作表，四种格式任选，或直接复制到剪贴板。

**保真** — Excel 模式会带上：单元格底色（含常见图案填充）、字体名与字号、字体颜色、加粗 / 斜体 / 下划线 / 删除线 / 上下标、四边框样式与颜色、水平与垂直对齐、自动换行、缩进、旋转角度、数字格式、合并单元格、行高、列宽、多工作表合并成一本、单元格内嵌图片。

**工程** — 内置零依赖 XLSX 生成器，不联网、不调第三方库、不申请 `downloads` 权限；只读，不修改原文档；数据不出浏览器。

## 导出效果

<p align="center">  
  <img src="Pictures/style-fidelity.png" alt="导出前后对照：网页表格 → 保留格式的 xlsx">  
</p>

数字写成**真正的数值单元格**并套用原数字格式（百分比、两位小数、日期），所以导出后还能在 Excel 里继续算；日期、货币等按表格里看到的样子落地。

## 支持范围

| 平台             | URL 形态                       | 状态                              |
| -------------- | ---------------------------- | ------------------------------- |
| 金山文档 / WPS 365 | `365.kdocs.cn/l/xxxxx`       | 完整支持（含内嵌图片）                     |
| 腾讯文档在线表格       | `docs.qq.com/sheet/xxxxx`    | 支持（需 Chrome / Edge 111+，图片暂不导出） |
| 腾讯文档智能表格       | `docs.qq.com/smartsheet/...` | 暂不支持                            |
| 文字 / 演示 / 幻灯片  | —                            | 不支持，只做「表格」                      |
| 只读 SVG 预览页     | 部分金山分享链接                     | 不支持：页面里没有数据模型，取不到值              |

## 安装

1. 新建一个空文件夹，例如 `D:\chrome-ext\kdocs-table-exporter`。
2. 把仓库里的 `manifest.json`、`content.js`、`inject.js`、`popup.html`、`popup.js` 放进去（`probe.js` 可选，只有金山 / WPS 的网络探针用得到）。
3. 打开 `chrome://extensions`（Edge 是 `edge://extensions`），右上角打开**开发者模式**。
4. 点**加载已解压的扩展程序**，选中刚才那个文件夹。
5. 打开在线表格页面并**刷新**（首次安装、更新后都必须刷新已经开着的页面）。

> 想固定在工具栏：点浏览器右上角的拼图图标 → 找到「KDocs 表格导出器」→ 点图钉。

## 使用

<p align="center">  
  <img src="Pictures/popup.png" alt="扩展弹窗：选择工作表、格式、导出">  
</p>

1. 打开一个在线表格文档。
2. 点工具栏上的扩展图标，弹窗自动扫描出所有工作表（金山 / WPS 会自动跳过引擎保留表 `WpsReserved_*`）。
3. 勾选要导出的表，选格式（默认 Excel）。
4. 点**导出并下载所选工作表**，或**复制第一个所选表（TSV）到剪贴板**。

| 参数  | 默认      | 说明                                            |
| --- | ------- | --------------------------------------------- |
| 最大行 | `20000` | 扫描上限。表特别大时可调大，但提取和生成都在页面内存里完成，几十万格以上建议调小后分批导出 |
| 最大列 | `256`   | 同上                                            |
| 格式  | Excel   | 见下一节                                          |

弹窗里显示的 `≈行×列` 只是估算（WPS 按 64 行 × 32 列的块存储，腾讯文档用 `usedRange`），实际导出会自动裁掉尾部空行空列。

## 四种格式怎么选

<p align="center">  
  <img src="Pictures/formats.png" alt="四种导出格式对比">  
</p>

| 格式      | 保留格式 | 多选工作表时       | 适合                           |
| ------- | ---- | ------------ | ---------------------------- |
| `.xlsx` | 是    | 合并成**一个**工作簿 | 存档、给同事、要继续排版计算               |
| `.tsv`  | 否    | 分别下载多个文件     | 直接粘进 Excel、体积最小              |
| `.csv`  | 否    | 分别下载多个文件     | 通用交换，带 UTF-8 BOM，Excel 打开不乱码 |
| `.json` | 否    | 合并成**一个**文件  | 形如 `{ 表名: [[行], [行]] }`，喂程序  |

> 复制到剪贴板、TSV、CSV、JSON 天生只承载文本；要底色和字体，请用 Excel 模式。

## 工作原理

<p align="center">  
  <img src="Pictures/architecture.png" alt="三层结构：弹窗 / 隔离世界 / 页面世界">  
</p>

在线表格虽然拿 canvas 画格子，但数据一直活在页面的 JS 数据模型里。内容脚本的隔离世界看不到这些全局对象，所以 `inject.js` 会被注入到**页面世界**读取模型，再通过 `postMessage` 桥把结果交给 `content.js` 落盘。

**金山文档 / WPS 365**

```js
APP.workbook._worksheets._sheets[i]           // 工作表对象
  .sheetData.getName()                        // 表名
  .sheetData.private.gridCells.getLastRow()   // 有效行数
  .getCell(row, col).getValue()               // 取值（0 基下标）
  .sheetData.getXf(row, col)                  // 单元格格式 XF
    ├─ .getFont()   -> 字体名、字号、颜色、粗斜体、下划线、删除线
    ├─ .getFill()   -> 填充类型 / 前景色 / 背景色
    ├─ .getDgTop() /.getClrTop() ...          // 四边框样式与颜色
    ├─ .getAlcH() /.getAlcV() /.getWrap()     // 对齐、自动换行
    └─ .getNumfmt()                           // 数字格式
  .sheetData.getMergeCells(row, col)          // 合并单元格
  .sheetData.getColWidth(col) / .getRowHeight(row)
```

**腾讯文档在线表格**

```js
SpreadsheetApp.workbook.worksheetManager.getSheetList()
  -> sheet.getSheetName()                     // 表名
  -> sheet.cellDataGrid.usedRange             // 有效范围（0 基，含首尾）
  -> sheet.getCellDataAtPosition(row, col)    // 单元格对象
       .formattedValue.value                  // 显示值（日期/百分比按格式）
       .value                                 // 底层值
       .style                                // 字体 / 填充 / 对齐 / 边框 / 数字格式
       .getMergeReference()                   // 合并单元格
```

**Excel 是怎么生成的**：`inject.js` 里内置了一个零依赖的 XLSX 生成器——手写 ZIP（store，无压缩）+ CRC32 拼出标准 OOXML 包；`xl/styles.xml` 里按需建立字体表、填充表、边框表、数字格式表和 cellXfs，相同格式自动去重；单元格格式按对象缓存，大表不会因为逐格解析而明显变慢。WPS 的内嵌图片会先转成 PNG（兼容不支持 webp 的 Excel），写入 `xl/media/`，再用 `xl/drawings/drawingN.xml` 按原单元格范围锚定；实在取不到时会把 `=DISPIMG(...)` 原样保留为文本，避免丢信息。

<a id="probe"></a>

## 附带工具：脱敏层级探针

导出时如果看到字段是 `●●●●●` 或 `****`，想知道打码发生在**服务端**还是**浏览器端**，可以用内置探针（只统计次数和打码预览，不保存任何号码原文）。

| 平台             | 手段                                                                        | 判断依据                                           |
| -------------- | ------------------------------------------------------------------------- | ---------------------------------------------- |
| 金山文档 / WPS 365 | `probe.js` 在 `document_start` 挂钩 `WebSocket` / `fetch` / `XMLHttpRequest` | 下发数据只有圆点、没有号码形态 → 服务端脱敏；下发数据里能搜到号码形态 → 真值到过浏览器 |
| 腾讯文档           | 直接检查表格模型（数据是 zlib + protobuf，网络层看不到明文）                                    | 显示值打码但底层值未打码 → 显示层打码；两者都打码 → 数据下发阶段已打码         |

探针结论只说明**打码位置**，不会、也无法还原被打码的原值。

## 已知限制

| 情况      | 说明                                                                      |
| ------- | ----------------------------------------------------------------------- |
| 公式      | 导出的是计算结果（显示值），不是公式本身                                                    |
| 单元格内富文本 | 整格取一个格式；同一格内多段不同颜色的富文本会合并成一段                                            |
| 图片      | 金山 / WPS 的单元格内嵌图片会嵌入 Excel；浮动在表格上的形状和图片不导出；腾讯文档的图片暂不导出                  |
| 隐藏工作表   | 会正常导出（数据仍在模型里）                                                          |
| 表格未加载完  | 提示「未找到表格数据模型」时，等几秒或刷新页面重试                                               |
| 只读分享预览页 | 部分分享链接只渲染 SVG 预览，页面里没有数据模型，读不到                                          |
| 老版本浏览器  | 腾讯文档依赖 `world: "MAIN"`，需要 Chrome / Edge 111+；更老版本会尝试脚本标签兜底，可能被页面 CSP 拦截 |
| 超大表     | 生成过程在页面内存中完成，请调小「最大行 / 最大列」后分批导出                                        |

## 常见问题

**导出后数字变成文本了？** 不会。Excel 模式把数值单元格写成真数字并套用原数字格式，可以直接参与计算。

**多选工作表，Excel 会下载几个文件？** 一个。每张表是一个工作表标签，名称会自动处理 31 字符限制、非法字符和重名。

**`****` 或 `●●●●●` 能还原吗？** 不能，也不尝试。探针只告诉你打码发生在哪一层。

**更新文件后为什么没生效？** 扩展需要「重新加载」，已经打开的页面还需要硬刷新（`Ctrl+Shift+R`）。

**支持 Firefox / Safari 吗？** 目前只按 Chrome / Edge 的 MV3 适配，其他浏览器未验证。

## 装不了插件？用控制台脚本

同目录的 `console-fallback.js`：在表格页按 `F12` → Console → 粘贴回车，即可把**当前第一个工作表**导出成 TSV。功能比扩展少，但零安装。

## 项目结构

```
.
├── manifest.json          MV3 清单：权限、内容脚本、页面世界注入
├── inject.js              页面世界：平台适配 + 数据提取 + 内置 XLSX 生成器
├── content.js             隔离世界：请求桥 + Blob 下载
├── popup.html / popup.js  弹窗：选表、选格式、探针诊断
├── probe.js               金山 / WPS 网络探针（诊断用，可选）
├── console-fallback.js    控制台免安装版（仅 TSV）
├── CHANGELOG.md           更新日志
├── UPGRADE.md             从旧版本升级的步骤
└── LICENSE                MIT
```

## 隐私与权限

| 项目   | 内容                                      |
| ---- | --------------------------------------- |
| 权限   | `clipboardWrite`（复制到剪贴板）、`activeTab`    |
| 站点访问 | `*.kdocs.cn`、`*.wps.cn`、`*.docs.qq.com` |
| 数据   | 完全本地处理，不收集、不上传，不请求任何第三方服务               |
| 文档   | 只读，不写入、不修改                              |

> 请只导出你有权访问和保存的数据，并遵守对应平台的服务条款与相关法律法规。作者不对使用本工具造成的任何后果负责。

## 更新日志

见 [CHANGELOG.md](CHANGELOG.md)：v1.4.0 支持直接下载保留格式的 Excel；v1.3.0 起支持腾讯文档在线表格。

## 许可

[MIT](LICENSE)
