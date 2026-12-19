# 分卷 · PDF 与 Word 拆分修复

在 Windows 本机拆分 PDF、DOCX 和 DOC。可以保留可编辑的 Word 片段，也可以用 Word 整稿导出 PDF，修复部分 MathType 公式字距，并从同版 DOCX 恢复插图。

**[下载 Windows x64 一体版](https://github.com/ZZZZZZbh/fenjuan-pdf-word/releases/latest)** · [使用说明](docs/USAGE.md) · [源码运行与构建](docs/BUILD.md) · [实测结果](docs/VALIDATION.md) · [更新记录](CHANGELOG.md)

## 怎么选

| 目标 | 打开文件 | 窗口操作 |
| --- | --- | --- |
| 保持现有页面外观 | PDF | 拆分文档 → 原样 |
| 单独编辑某一章 | DOCX 或 DOC | 拆分文档 → 仅 Word |
| 保留可编辑稿和对照稿 | DOCX | 拆分文档 → Word + PDF → 原样 |
| 导出高清整稿 | DOCX | 整份修复 / Word 转 PDF → 公式 + 高清图 |
| 只修复公式字距 | Word 直接导出的 PDF | 整份修复 / Word 转 PDF → 仅修公式字距 |
| 恢复已有 PDF 中的图片 | 同一版本的 PDF 与 DOCX | 同时拖入 → 核对配对文件 → 公式 + 高清图 |

下载发布页中的 EXE，双击运行，无需安装 Python。打开 Word 文件要有桌面版 Microsoft Word。拆分现有 PDF 或把已有 PDF 和 DOCX 配对修复时，无需启动 Word。

## 第一次拆分

1. 把文件拖入窗口，或按 `Ctrl+O`。
2. 输入 `1-5, 8, 10-末页` 会生成三份。第 1 页从封面算起。也可以按固定页数、逐页、书签或标题拆分。
3. 单击清单定位首页，单击预览放大。选好输出格式、处理方式和保存目录。
4. 完成后打开 **核对记录**。先确认计划份数和生成份数，再查找“未输出”和“待核”。每次运行会新建结果目录。

使用“公式 + 高清图”时，记录会逐张对齐输入和输出像素，列出横向 PPI、总像素的倍率和增幅。可按 PDF 页码或图片名查找。[如何读懂图片倍率](docs/USAGE.md#插图核对明细)

## 保真范围

- **PDF** 直接复制页面对象，校验内容流、版面、渲染和范围内导航。跨出分卷的内部跳转会移除。页内附件仍可能存在。
- **Word** 用本机 Word 分页和回读。跨页段落、表格、域和浮动图可能重新排版。需要固定版式时保留 PDF 对照稿。
- **公式** 处理 Word 导出 PDF 时部分图形对象继承的异常字符间距。不会校对数学推导或补回缺失字体。
- **插图** 使用 DOCX 已保存的可见原图像素。原稿已压缩的细节无法凭空恢复。外配文档须为同一稿件的同一版本。

## 开发入口

| 文件 | 用途 |
| --- | --- |
| [splitter.py](splitter.py) · [PYW 启动器](分卷_拆分与修复.pyw) | 桌面界面、后台任务和命令行 |
| [engine.py](engine.py) | 拆分计划、Word 定位与校准、成品核对 |
| [pdfcopy.py](pdfcopy.py) | 原始页面复制、书签、链接、页码标签和图层 |
| [enhance.py](enhance.py) | 公式识别、图片匹配、增量写入和逐像素核验 |
| [build.ps1](build.ps1) · [PyInstaller 配置](分卷_拆分与修复.spec) | 测试并构建单文件程序 |
| [tests](tests) · [核对脚本](tools/verify_pdf.py) | 临时样本测试、PDFium 独立渲染比对 |

程序在本机处理文档。仓库不含私人原稿、第三方测试文档、分卷成品和运行日志。第三方组件许可文本见 [third_party](third_party)。
