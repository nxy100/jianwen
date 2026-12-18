# 简文 Jianwen

Windows 桌面文档阅读器和基础编辑器。使用时只需复制 `Jianwen.exe`，无需单独安装 Java、Python 或 Office。可以把文件拖进窗口，也可以用 `Ctrl+O` 打开。

| 文件 | 支持的操作 |
| --- | --- |
| DOCX、DOC | 编辑正文和表格文字，设置基本文字样式。旧版 DOC 以文本导入，另存为 DOCX |
| XLSX、CSV | 浏览和编辑单元格，保存修改 |
| PDF | 连续滚动、缩放、在页面上添加文字 |
| PPT、PPTX | 只读预览 |

按 **Alt+S** 在当前窗口进入阅读模式。编辑工具、文件操作和底部状态栏会隐藏，系统标题栏、边框和窗口大小保持原样。再按 **Alt+S** 或 **Esc** 返回编辑。表格阅读时可用 `Ctrl+PageUp/PageDown` 纵向翻页，用 `Ctrl+←/→` 切换列区间。

## 预览范围

PPTX 通过 WPF 绘制当前可见页面及附近内容，支持常用文字、图片、形状、表格和部分基础图表。旧版 PPT 优先呈现正文和常见图形。复杂母版、SmartArt、矢量图片、图表和特殊字体可能与原稿有差异，动画、视频和宏不会播放或执行。旧版 DOC 主要导入正文，保存为 DOCX 时不能还原原排版。

程序按需解包内置组件到临时目录。普通浏览优先使用 C#、WPF 和 Windows PDF 接口。部分旧版 Word 文档会用到内置 antiword，编辑 Excel、PDF 或读取部分特殊格式时会调用内置 Python。关闭程序时会清理该次运行的临时目录。

## 从源码构建

以下依赖仅供开发者编译使用。

在 64 位 Windows 10 或 11 上使用 PowerShell，准备 .NET Framework 4.8、64 位 CPython 3.10 和带 antiword 的 Git for Windows。将 `git` 加入 PATH。

```powershell
py -3.10 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\build.ps1 -PythonExe .\.venv\Scripts\python.exe
```

输出为 `Jianwen.exe`。界面和快捷键在 `Editor.xaml`、`Editor.cs`。演示文稿的解析和绘制在 `SlideReader.cs`、`LegacySlides.cs` 和 `SlideDrawing.cs`，旧版 Office 文件通过 `OfficeStorage.cs` 读取。更换 Python 依赖后移除本地 `engine.zip` 再构建。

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
