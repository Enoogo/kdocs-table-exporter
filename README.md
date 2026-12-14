<p align="center"><img src="icons/128.png" width="80" alt="KDocs 表格导出器图标"></p>
<h1 align="center">KDocs 表格导出器</h1>
<p align="center">Chrome 扩展 · v1.5.1 · 金山文档 / WPS 365 / 腾讯文档</p>

把在线表格保存为 Excel 工作簿、CSV、TSV 或 JSON，也可以直接复制一张表到剪贴板。需要保留样式和图片时，优先选择 **Excel**。

[下载源码 ZIP](https://github.com/Enoogo/kdocs-table-exporter/archive/refs/heads/main.zip) · [安装与更新](#安装与更新) · [导出示例](#导出示例) · [常见问题](#常见问题)

<p align="center">
  <img src="Pictures/overview-151.png" width="44%" alt="浅色模式下勾选华东区和华南区">
  <img src="Pictures/copy-151.png" width="44%" alt="深色模式下展开复制首表说明">
</p>

上图使用示例数据展示实际弹窗。界面跟随系统明暗主题。点击圆圈问号展开说明，再点一次收起。

## 安装与更新

### 首次安装

1. 下载上方 ZIP 并完整解压到长期保留的目录。打开目录，确认能看到 `manifest.json`、`icons` 和 `symbols`。
2. 在 Chrome 地址栏输入 `chrome://extensions/`，打开右上角的「开发者模式」。
3. 点击「加载已解压的扩展程序」（Load unpacked），选中直接包含 `manifest.json` 的文件夹。如果解压后有两层目录，选择内层。
4. 找到带有 <img src="icons/24.png" width="20" alt="青绿色表格"> 图标的 **KDocs 表格导出器**。打开浏览器工具栏的扩展程序菜单，点击名称旁的固定按钮，图标就会常驻工具栏。
5. 刷新安装前已打开的在线表格，等待数据加载，再点击扩展图标。

### 从旧版更新

用新版文件覆盖原加载目录，保留完整目录结构。在扩展管理页找到本扩展，点击「重新加载」，确认版本为 **1.5.1**，然后刷新在线表格。若将新版解压到了其他目录，可先停用旧版，再加载新版目录，避免两个版本同时运行。

## 导出示例

假设「季度销售汇总」有三张工作表，只需要把「华东区」和「华南区」交给同事。

1. 打开在线表格，点击扩展图标，核对标题、平台和工作表数量。
2. 工作表默认全选。取消「汇总」的勾选，或点击「清空」后只勾选两个地区。表名右侧的 `≈168×8` 表示估计有 168 行、8 列。
3. 选择 **Excel (.xlsx)**。检查最大行、最大列是否覆盖两张表的范围。默认每张表最多读取 20,000 行、256 列。
4. 点击「导出下载」，保持弹窗打开。完成后核对下载提示和文件名。
5. 打开「季度销售汇总.xlsx」，检查两个工作表的名称、末行和末列。如果表中有图片，也请抽查图片是否完整。

如果只想把「华南区」粘贴到现有工作簿，单独勾选它，点击 **复制首表**，在目标单元格按 Ctrl+V。复制按列表顺序取第一张勾选的表，与勾选先后及下载格式无关。

## 如何选择格式

| 格式 | 多选工作表时 | 适合场景 |
| --- | --- | --- |
| Excel (.xlsx) | 一个工作簿，内含多张工作表 | 保留排版，继续编辑 |
| CSV | 每表一个文件 | 导入数据库或分析软件 |
| TSV | 每表一个文件 | 使用制表符分隔文本 |
| JSON | 多张表合并到一个文件 | 脚本处理或数据交换 |
| 复制首表 | 仅第一张选中的表 | 直接粘贴到 Excel 或 WPS |

Excel 会尽量保留底色、字体颜色、字号、粗体、斜体、边框、对齐、合并单元格、行高、列宽和数字格式。可读取的 WPS 单元格内嵌图片（DISPIMG）也会嵌入工作簿。其他格式和剪贴板只包含文本数据。

<p align="center">
  <img src="Pictures/format-151.png" width="44%" alt="点击格式旁的问号查看 Excel 保留的样式">
  <img src="Pictures/diagnosis-151.png" width="44%" alt="点击脱敏诊断旁的问号查看平台差异">
</p>

左图展示格式说明，切换格式后内容会同步变化。右图展示诊断说明，正常导出无需运行诊断。

## 脱敏诊断

- **金山文档和 WPS 365** 使用网络探针。点击「读取统计」查看结果。如果尚无统计，可点击「触发加载」，等待几秒后重新读取。「清零」用于清除本次探针统计。
- **腾讯文档** 使用页面中的表格模型。直接点击「读取统计」即可。大表诊断可能只覆盖前 5,000 行和 64 列，请留意结果中的范围提示。

诊断结果仅供参考。浏览器无法恢复服务端未下发的内容。请只处理已获授权的文档，分享截图或诊断信息前先检查是否包含敏感数据。

## 常见问题

| 现象 | 处理方法 |
| --- | --- |
| 工具栏看不到图标 | 在扩展程序菜单中固定本扩展。若管理页也没有正确图标，检查加载目录中的 icons 文件夹并重新加载扩展 |
| 弹窗提示当前页面不支持导出 | 确认已进入在线表格页面，文档列表、普通文字文档和演示文稿不适用 |
| 无法连接或工作表为空 | 刷新表格页面，等待内容显示，点击工作表右侧的刷新图标重新扫描 |
| 数据在末尾被截断 | 调高行列上限，确认页面已加载所需区域，再次导出并核对末行 |
| 多张表只下载了一个文件 | Excel 和多表 JSON 会合并下载。CSV 和 TSV 分表下载，请检查浏览器的多文件下载提示 |
| 复制后没有样式或图片 | 剪贴板使用 TSV 纯文本，需要保留样式时请选择 Excel 下载 |

## 权限与项目文件

扩展使用活动标签页权限定位当前页面，使用剪贴板写入权限执行复制。站点访问范围包括 `*.kdocs.cn`、`*.wps.cn` 和 `*.docs.qq.com`，用于在支持的页面加载脚本并读取表格。

| 文件 | 用途 |
| --- | --- |
| manifest.json | Manifest V3 配置、版本、权限和图标 |
| popup.html / popup.css / popup.js | 弹窗布局、主题和交互 |
| content.js / inject.js | 页面通信、表格读取和导出 |
| probe.js | 金山文档和 WPS 网络诊断 |
| icons/ / symbols/ | 扩展 PNG 图标和弹窗 SVG 图标 |

## 版本与许可

**1.5.1** 新增扩展管理页和工具栏图标，支持加载已解压的扩展程序。**1.5.0** 引入 Material Design 3 弹窗、明暗主题和按需展开的说明。

项目许可见 [LICENSE](LICENSE)。图标使用 Google [Material Symbols](https://fonts.google.com/icons) Outlined，由 `@material-symbols/svg-400` 0.51.0 提供。扩展图标基于 `table_chart` 添加青绿色圆角背景并导出为多尺寸 PNG。图标许可见 [Apache 2.0](symbols/LICENSE)。


## ⭐ Star History

<a href="https://www.star-history.com/?repos=Enoogo%2Fkdocs-table-exporter&type=date">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=Enoogo/kdocs-table-exporter&type=date&theme=dark" />
    <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=Enoogo/kdocs-table-exporter&type=date" />
    <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=Enoogo/kdocs-table-exporter&type=date" />
  </picture>
</a>
