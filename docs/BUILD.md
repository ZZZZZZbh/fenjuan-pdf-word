# 源码运行与构建

[返回首页](../README.md) · [使用说明](USAGE.md) · [实测结果](VALIDATION.md)

## 环境

使用 Windows x64 和含 Tk 的 CPython 3.12。实测环境为 Windows 10 x64、Python 3.12.10、Microsoft Word 2013 桌面版。Word 通过 pywin32 调用。处理 PDF 不依赖云服务。

在项目根目录打开 PowerShell。源码入口需要同目录下的 `engine.py`、`pdfcopy.py`、`enhance.py`、`splitter.py`。`分卷_拆分与修复.pyw` 为无控制台的启动器，应与这些文件一起使用。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -B -X utf8 splitter.py
```

## 构建一个 EXE

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\build.ps1
```

脚本先运行测试，再调用仓库内的 PyInstaller 配置。成功后在 `dist` 目录生成 `分卷_拆分与修复.exe` 并打印 SHA-256。如使用已有环境，可运行 `.\build.ps1 -Python "路径\python.exe"`。也可执行下列等效命令。

```powershell
.\.venv\Scripts\python.exe -B -X utf8 -m unittest discover -s tests -v
.\.venv\Scripts\python.exe -X utf8 -m PyInstaller --noconfirm --clean "分卷_拆分与修复.spec"
Get-FileHash -LiteralPath ".\dist\分卷_拆分与修复.exe" -Algorithm SHA256
```

运行期版本见 [requirements.txt](../requirements.txt)，构建依赖见 [requirements-build.txt](../requirements-build.txt)。构建时间、工具链与打包上下文可能影响二进制哈希。发布页的校验值用于校验那次上传的 EXE。请在发布自己构建的版本前重新验收。

## 命令行

在 PowerShell 中运行，多路径参数需分别加引号。命令中的输入和目录名可自行替换。

```powershell
$python = ".\.venv\Scripts\python.exe"
& $python splitter.py --cli "原稿.pdf" --ranges "1-5,8,10-末页" --out "结果"
& $python splitter.py --cli "原稿.pdf" --step 25 --out "结果"
& $python splitter.py --cli "原稿.docx" --outline 1 --format docx --out "结果"
& $python splitter.py --cli "原稿.docx" --ranges "2-5" --format both --quality plain --out "结果"
& $python splitter.py --cli "原稿.docx" --whole --quality hd --out "结果"
& $python splitter.py --cli "原稿.pdf" --whole --quality formula --out "结果"
& $python splitter.py --cli "原稿.pdf" --word "原稿.docx" --whole --quality hd --out "结果"
```

| 参数 | 说明 |
| --- | --- |
| `--cli` | 必须是第一个程序参数。省略后启动图形界面 |
| `--ranges`、`--step`、`--outline`、`--whole` | 四选一。逐页拆分用 `--step 1`，标题层级为 1 到 9 |
| `--out` | 必填。程序在指定目录下创建本次的结果子目录 |
| `--format` | `pdf`、`docx` 或 `both`。Word 分卷默认两种，已有 PDF 或整份导出只支持 PDF |
| `--quality` | `plain` 原样、`formula` 仅修字距、`hd` 字距和高清图。只输出 DOCX 时不指定增强参数 |
| `--word` | 已有 PDF 配对高清修复时指定同版 DOCX。命令行不会再次弹窗确认 |
| `--status` | 可选。指定父目录已存在、文件尚未存在的 `.log` 或 `.txt` 路径 |

默认情况下，直接拆分 PDF 用原样，整份修复已有 PDF 用仅修字距，Word 输入或指定配对原稿时优先使用高清模式。仅 Word 输出不处理 PDF。整份原样导出适用于 Word。

单文件 EXE 也接受同样的 `--cli` 参数。图形程序没有常驻控制台，建议通过 `--status` 保存进度并等待程序退出。

```powershell
$log = "run-" + [guid]::NewGuid().ToString("N") + ".log"
$p = Start-Process -FilePath ".\dist\分卷_拆分与修复.exe" -ArgumentList @("--cli","原稿.pdf","--step","1","--out","结果","--status",$log) -Wait -PassThru
$p.ExitCode
Get-Content -LiteralPath $log -Encoding utf8
```

返回码 `0` 表示正常结束，包括无需重复生成的情况。`1` 表示失败或输入被拦截。`2` 表示存在待核项、未完成的分卷或参数解析错误。先检查实际生成数量和核对记录，再决定是否采用。

## 独立核对 PDF 分卷

可选的 PDFium 复核工具在 144 dpi 下逐页比较尺寸、方向和含批注的渲染像素。用程序生成的原始分卷文件名，不要混入其他 PDF。若先增强再拆分，应与同样处理后的整份 PDF 比较。

```powershell
.\.venv\Scripts\python.exe -m pip install pypdfium2==5.13.0
.\.venv\Scripts\python.exe tools\verify_pdf.py "整稿.pdf" "本次分卷目录" --require-all
```

只抽取个别页段时去掉 `--require-all`。该脚本仅作外观核对，书签目标、附件、可编辑公式和 Word 分页需分别验证。
