# 简文 Jianwen

Windows 桌面文档阅读器和基础编辑器。[下载简文 v2.0.0 单文件版](https://github.com/nxy100/jianwen/releases/download/v2.0.0/Jianwen2.0.exe)，双击 `Jianwen2.0.exe` 即可启动，无需单独安装 Java、Python 或 Office。可以把文件拖进窗口，也可以用 `Ctrl+O` 打开。

| 文件 | 支持的操作 |
| --- | --- |
| DOCX、DOC | 编辑正文和表格文字，设置基本文字样式。旧版 DOC 以文本导入，另存为 DOCX |
| XLSX、CSV | 浏览和编辑单元格，保存修改 |
| PDF | 连续滚动、缩放、在页面上添加文字 |
| PPT、PPTX | 只读预览 |
| XLS | 只读查看旧版二进制工作簿，公式显示文件中的已有结果 |
| DOCM、XLSM、PPTM | 只读预览，宏不会执行 |

按 **Alt+S** 在当前窗口进入阅读模式。编辑工具、文件操作和底部状态栏会隐藏，系统标题栏、边框和窗口大小保持原样。再按 **Alt+S** 或 **Esc** 返回编辑。表格阅读时可用 `Ctrl+PageUp/PageDown` 纵向翻页，用 `Ctrl+←/→` 切换列区间。

## 兼容性说明

普通和 Strict 命名空间的 DOCX、XLSX 都可打开。左下角的「兼容性说明」列出预览限制。检测到数学公式、复杂对象或其他可能无法完整还原的内容时，「兼容性 · 另存副本」会提示首次保存选择新文件，后续保存继续写入该副本。检测范围有限，重要文件请保留原件。

- Word 集中显示页眉和页脚，预览常见编号、项目符号和目录文字。数学公式以线性文本展示，鼠标停在脚注、尾注和批注标记上可查看文字。这些内容只供预览，分页、复杂列表和修订可能与原件有差异。
- Excel 识别常见百分比、货币、日期时间和补零格式，跳过隐藏的行列。带百分号的单元格可直接输入 `25%`。公式以表达式显示，不在简文中重算。
- XLSX 的「图片与图表」按单元格位置列出工作表对象。普通柱形图和折线图取用文档缓存或当前页可见数据，缓存可能过期。复杂图形、跨表引用和无数据的图表可能无法预览。旧版 XLS 不预览图表或图片。

## 预览范围

PPTX 通过 WPF 绘制当前可见页面及附近内容，支持常用文字、图片、形状、表格和部分基础图表。旧版 PPT 优先呈现正文和常见图形。复杂母版、SmartArt、矢量图片、图表和特殊字体可能与原稿有差异，动画、视频和宏不会播放或执行。旧版 DOC 主要导入正文，保存为 DOCX 时不能还原原排版。

## 文件读写

简文使用 C#、WPF 和 Windows PDF 接口。运行和构建都不需要 Python 或 Java，测试工具中的 Python 脚本只用于独立校验。程序不启动文档转换子进程。

- XLSX 读取时只加载当前区域。保存时以原始工作簿为基础合并单元格改动，要求 Excel 打开时重新计算公式。共享公式、数组公式、受保护的锁定单元格和合并区域的从属单元格不可直接编辑。
- 旧版 XLS 由内嵌的 ExcelDataReader 读取，无需安装其他程序。
- PDF 文字在窗口内预览，保存时用内嵌的 PDFsharp-GDI 写入文本并嵌入字体子集。添加中文需要 Windows 中可用的等线、黑体、楷体或仿宋等 TrueType 字体。已签名、加密或限制修改的文件不能通过此功能改写。未编辑的 PDF 另存时直接复制字节。
- 旧版 DOC 使用系统复合文档接口和 C# 解析。少数使用快速保存、加密或损坏的旧文档可能无法导入。HTML 和 RTF 伪装为 DOC 的文件会按内容识别。

## 从源码构建

使用 64 位 Windows 10 或 11、.NET Framework 4.8 和 PowerShell。在项目目录运行以下命令。

```powershell
.\build.ps1
```

首次构建从 NuGet 恢复 `packages.lock.txt` 中固定的依赖并校验 SHA-256。缓存保存在 `obj/`。输出的 `Jianwen.exe` 内嵌所需的托管程序集及其许可信息，只需复制这个文件。

## 本地验证

在单独的 `verify` 目录运行测试，测试会写入示例文档、另存结果和窗口截图。脚本生成 DOCX、XLS、XLSX、PDF、严格版及只读格式样本，测试程序在没有 CSV 时自动生成示例。

还需要从 Apache POI 的 [document](https://github.com/apache/poi/tree/trunk/test-data/document) 和 [slideshow](https://github.com/apache/poi/tree/trunk/test-data/slideshow) 测试资料中取出 `Word6.doc`、`Word95.doc`、`simple.doc`、`basic_test_ppt_file.ppt` 和 `shapes.pptx`。将它们放在 `verify` 中，并将 `basic_test_ppt_file.ppt` 命名为 `basic.ppt`。

```powershell
py -3.10 -m venv .venv
$python = '.\.venv\Scripts\python.exe'
& $python -m pip install -r requirements.txt
& $python .\sample.py .\verify
.\build.ps1 -Verify
.\VerifyJianwen.exe (Resolve-Path .\verify).Path
.\VerifyJianwen.exe (Resolve-Path .\verify).Path --edits
& $python .\check_saved.py .\verify
```
