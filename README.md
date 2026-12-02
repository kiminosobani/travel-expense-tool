# 差旅报销单生成器

纯前端、纯本地的差旅报销工具。所有票据解析、费用计算、Excel/PDF 生成都在浏览器里完成，文件不会上传到任何服务器。

## 功能

- **发票识别**：拖入滴滴行程单/电子发票、高铁票、酒店发票等 PDF，自动解析出金额、日期、发票号
- **差补自动计算**：按城市等级（一线/省会及计划单列市/其他）、职级（高层/中层/白领/蓝领）套用伙食、住宿、市内交通标准
- **报销单生成**：按内置 Excel 模板填充并导出 `.xlsx`，支持自定义上传模板
- **票据合并打印**：把多张发票按 A4 上下两张排版合并成一个 PDF
- **本地记忆**：填过的信息存在浏览器 localStorage，下次打开自动带出

## 使用

无需安装、无需联网（除首次加载字体/依赖文件），直接双击打开 `差旅报销工具.html` 即可。

也可以起一个本地静态服务：

```bash
python -m http.server 8000
# 然后访问 http://localhost:8000/差旅报销工具.html
```

## 目录结构

```
差旅报销工具.html     入口页面（界面 + 样式）
lib/app.js            核心逻辑：票据解析、费用计算、Excel/PDF 生成
lib/exceljs.min.js    Excel 读写
lib/pdf.min.js        PDF 文本层解析
lib/pdf.worker.min.js
lib/pdf-lib.min.js    PDF 合并/生成
lib/template-b64.js   内置报销单 Excel 模板（base64 内嵌）
lib/cmaps-b64.js      PDF 中文字体映射表
```

## 说明

- 报销材料（发票、行程单、申请表）涉及个人隐私，已在 `.gitignore` 中排除，不入库。
- 报销标准（住宿、伙食、市内交通额度）在 `lib/app.js` 顶部的 `MEAL` / `HOTEL` / `LOCAL_TRANS` 中，可按公司政策自行调整。
