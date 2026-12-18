# 简文 Jianwen

Windows 桌面文档阅读器和基础编辑器。可以把文件拖进窗口，也可以用 `Ctrl+O` 打开。

| 文件 | 支持的操作 |
| --- | --- |
| DOCX、DOC | 编辑正文和表格文字，设置基本文字样式。旧版 DOC 以文本导入，另存为 DOCX |
| XLSX、CSV | 浏览和编辑单元格，保存修改 |
| PDF | 连续滚动、缩放、在页面上添加文字 |
| PPT、PPTX | 只读预览 |

按 **Alt+S** 在当前窗口进入阅读模式。编辑工具、文件操作和底部状态栏会隐藏，系统标题栏、边框和窗口大小保持原样。再按 **Alt+S** 或 **Esc** 返回编辑。表格阅读时可用 `Ctrl+PageUp/PageDown` 纵向翻页，用 `Ctrl+←/→` 切换列区间。

## 构建

在 64 位 Windows 10 或 11 上使用 PowerShell，准备 .NET Framework 4.8、64 位 CPython 3.10、带 antiword 的 Git for Windows 和 JDK 8。将 `git`、`java`、`javac` 加入 PATH。首次构建会从 Maven 下载 Apache POI 等依赖。

```powershell
py -3.10 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\build.ps1 -PythonExe .\.venv\Scripts\python.exe
```

输出为 `Jianwen.exe`。分发时只需复制这个文件。程序按需解包内嵌组件，查看演示文稿和读取部分旧版 DOC 还需要系统能找到 Java 8 或更高版本。若用新版 JDK 编译，运行时请使用相同版本或更高版本。

界面和快捷键在 `Editor.xaml`、`Editor.cs`。文件读写由各格式的 C# 模块、`engine.py` 和 `Slides.java` 处理。更换 Python 依赖后移除本地 `engine.zip` 再构建。修改 Java 依赖后清理 `slides/` 和 `slides.zip` 再构建。

## 本地验证

在单独的 `verify` 目录运行测试，测试会写入示例文档、另存结果和窗口截图。脚本生成 DOCX、XLSX 和 PDF 样本，测试程序在没有 CSV 时自动生成示例。

还需要从 Apache POI 的 [document](https://github.com/apache/poi/tree/trunk/test-data/document) 和 [slideshow](https://github.com/apache/poi/tree/trunk/test-data/slideshow) 测试资料中取出 `Word6.doc`、`Word95.doc`、`simple.doc`、`basic_test_ppt_file.ppt` 和 `shapes.pptx`。将它们放在 `verify` 中，并将 `basic_test_ppt_file.ppt` 命名为 `basic.ppt`。

```powershell
$python = '.\.venv\Scripts\python.exe'
& $python -m pip install python-docx Pillow
& $python .\sample.py .\verify
.\build.ps1 -Verify -PythonExe $python
.\VerifyJianwen.exe (Resolve-Path .\verify).Path
& $python .\check_saved.py .\verify
```
