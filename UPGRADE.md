# 升级到 v1.4.0（Excel 导出，保留格式）

## 1. 备份

先把原来的插件目录复制一份，例如：

```
D:\chrome-ext\kdocs-table-exporter.bak
```

## 2. 替换文件

把下面这些文件覆盖到原插件目录（`D:\chrome-ext\kdocs-table-exporter`）：

必需：

- `manifest.json`
- `content.js`
- `inject.js`
- `popup.html`
- `popup.js`

建议一并更新：

- `probe.js`（金山/WPS 网络探针，未改动也可继续用）
- `console-fallback.js`（控制台免安装版，仍然只导出 TSV）
- `README.md`
- `CHANGELOG.md`

## 3. 重新加载扩展

1. 打开 `chrome://extensions`（Edge 是 `edge://extensions`）。
2. 找到「KDocs 表格导出器」。
3. 点卡片上的 **重新加载** 按钮。
4. 回到在线表格页面，按 `Ctrl+Shift+R` 硬刷新（首次更新后必须刷新）。

## 4. 验证 Excel 导出

1. 打开一个金山文档 / WPS 365 / 腾讯文档在线表格。
2. 点扩展图标。
3. 「格式」保持默认的 **Excel 工作簿（.xlsx，保留格式）**。
4. 勾选工作表 → **导出并下载**。
5. 打开下载的 `.xlsx`，检查：
   - 单元格底色是否还在；
   - 字体颜色、字号、加粗/斜体是否还在；
   - 边框、对齐、合并单元格是否还在；
   - 数字是否仍可参与计算（不是文本）；
   - 表里如果有 `=DISPIMG(...)` 的**单元格内嵌图片**，图片应该出现在对应单元格上；浮动形状/图片暂不导出。

> Excel 模式只下载一个文件：`文档名.xlsx`。多选工作表会在同一个工作簿里生成多个工作表标签。
> Word/WPS 的「文字」文档、PPT、腾讯文档智能表格（`/smartsheet/`）仍然不支持。

## 5. 常见问题

| 现象 | 处理 |
|---|---|
| 弹窗提示「无法连接页面」 | 确认已在 `chrome://extensions` 重新加载，并硬刷新页面 |
| 提示「未找到表格数据模型」 | 确认打开的是「表格」文档（不是文字/幻灯片/智能表格），等表格加载完再点「重新扫描工作表」 |
| Excel 里没有颜色 | 确认格式选择的是 **Excel 工作簿（.xlsx，保留格式）**；TSV/CSV/JSON/剪贴板只导出文本，不带格式 |
| 提示「表格响应超时」 | 表格较大或尚未加载完，等几秒后重试；必要时把「最大行/最大列」调小 |
| 老版本 Chrome | 腾讯文档需要 Chrome / Edge 111+（`world: "MAIN"`）；更老版本会尝试兜底，但可能被页面 CSP 拦截 |
| 生成的 xlsx 打不开 | 请确认下载的文件以 `.xlsx` 结尾、大小不是 0；必要时在 `chrome://extensions` 重新加载插件后重试 |

## 6. 回滚

如果升级后有问题，把备份目录（`D:\chrome-ext\kdocs-table-exporter.bak`）覆盖回来，并在 `chrome://extensions` 点「重新加载」即可。
