using Microsoft.Win32;
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

internal sealed partial class EditorWindow
{
    private const string Filter = "支持的文件|*.docx;*.docm;*.doc;*.xlsx;*.xls;*.xlsm;*.csv;*.pdf;*.ppt;*.pptx;*.pptm|Word 文档|*.docx;*.docm;*.doc|表格|*.xlsx;*.xls;*.xlsm;*.csv|PDF 文档|*.pdf|幻灯片|*.ppt;*.pptx;*.pptm";
    private static bool IsSlides(string path)
    {
        string extension = Path.GetExtension(path ?? "").ToLowerInvariant();
        return extension == ".ppt" || extension == ".pptx" || extension == ".pptm";
    }
    private string importedName;
    internal readonly Window Window;
    internal readonly RichTextBox TextArea;
    private readonly TextBlock title, status, count, findResult;
    private readonly Border findBar;
    private readonly TextBox findInput;
    private readonly DispatcherTimer feedback;
    private WordFile file;
    private bool dirty, replacing;
    private bool reading;

    internal EditorWindow()
    {
        using (var asset = Assembly.GetExecutingAssembly().GetManifestResourceStream("Editor.xaml"))
            Window = (Window)XamlReader.Load(asset);
        using (var icon = Assembly.GetExecutingAssembly().GetManifestResourceStream("Jianwen.ico"))
        {
            var decoder = new IconBitmapDecoder(icon, BitmapCreateOptions.None, BitmapCacheOption.OnLoad);
            Window.Icon = decoder.Frames[0];
            Find<Image>("AppLogo").Source = decoder.Frames.Last();
        }
        TextArea = Find<RichTextBox>("Editor");
        TextArea.PreviewTextInput += ReplaceStyledRun;
        Find<TextBlock>("AppCaption").Text = "简文 v" + JianwenVersion.Number + "  ·  Word / Excel / PDF / PPT";
        title = Find<TextBlock>("FileTitle");status = Find<TextBlock>("Status");count = Find<TextBlock>("Count");
        findBar = Find<Border>("FindBar");findInput = Find<TextBox>("FindInput");findResult = Find<TextBlock>("FindResult");
        feedback = new DispatcherTimer(DispatcherPriority.Background, Window.Dispatcher) { Interval = TimeSpan.FromMilliseconds(220) };
        feedback.Tick += delegate { feedback.Stop();UpdateCount(); };
        TextArea.TextChanged += (sender, args) => {
            if (replacing) return;
            if (!dirty) { dirty = true;Describe(); }
            feedback.Stop();feedback.Start();
        };
        Find<Button>("OpenFile").Click += delegate { ChooseFile(); };
        Find<Button>("NewFile").Click += delegate { if (MayClose()) SetFile(WordFile.Create()); };
        Find<Button>("Compatibility").Click += delegate {
            MessageBox.Show(Window, CompatibilityText, "兼容性说明", MessageBoxButton.OK, MessageBoxImage.Information);
        };
        Find<Button>("SaveFile").Click += delegate { Save(false); };
        Find<Button>("SaveAs").Click += delegate { Save(true); };
        Find<Button>("FindButton").Click += delegate { ShowFind(); };
        Find<Button>("FindNext").Click += delegate { FindText(); };
        Find<Button>("FindClose").Click += delegate { CloseFind(); };
        findInput.KeyDown += (sender, args) => { if (args.Key == Key.Enter) { FindText();args.Handled = true; } };
        Window.PreviewKeyDown += Shortcuts;
        Find<Button>("ReadMode").Click += delegate { ToggleReading(); };
        Find<Image>("DropLogo").Source = Find<Image>("AppLogo").Source;
        Window.AddHandler(DragDrop.PreviewDragEnterEvent, new DragEventHandler(FileDrag), true);
        Window.AddHandler(DragDrop.PreviewDragOverEvent, new DragEventHandler(FileDrag), true);
        Window.AddHandler(DragDrop.PreviewDropEvent, new DragEventHandler(FileDrag), true);
        Window.PreviewDragLeave += delegate { Find<Border>("DropHint").Visibility = Visibility.Collapsed; };
        Window.Closing += (sender, args) => { if (!MayClose()) args.Cancel = true; };
        Window.Closed += delegate { feedback.Stop(); pdf = false; if (engine != null) engine.Dispose(); };
        SetupWordTools();
        foreach (var command in new[] { EditingCommands.ToggleBullets, EditingCommands.ToggleNumbering })
            TextArea.CommandBindings.Add(new CommandBinding(command, (sender, args) => { args.Handled = true; },
                (sender, args) => { args.CanExecute = false;args.Handled = true; }));
        DataObject.AddPastingHandler(TextArea, (sender, args) => {
            if (args.DataObject.GetDataPresent(DataFormats.UnicodeText)) args.FormatToApply = DataFormats.UnicodeText;
            else if (args.DataObject.GetDataPresent(DataFormats.Text)) args.FormatToApply = DataFormats.Text;
            else args.CancelCommand();
        });
        SetupOffice();
        SetFile(WordFile.Create());
    }

    private void ReplaceStyledRun(object sender, TextCompositionEventArgs e)
    {
        // WPF otherwise inherits the preceding run's style when replacing an entire run.
        var selection = TextArea.Selection;
        if (TextArea.IsReadOnly || selection.IsEmpty || string.IsNullOrEmpty(e.Text) ||
            e.Text.Any(char.IsControl) || selection.Start.Paragraph == null ||
            selection.Start.Paragraph != selection.End.Paragraph) return;
        var run = selection.Start.Paragraph.Inlines.OfType<Run>().FirstOrDefault(r =>
            selection.Contains(r.ContentStart) && selection.Contains(r.ContentEnd) && r.Text == selection.Text);
        if (run == null) return;
        using (TextArea.DeclareChangeBlock())
        {
            run.Text = e.Text;
            TextArea.CaretPosition = run.ContentEnd;
        }
        e.Handled = true;
    }

    private void SetupWordTools()
    {
        Action<string, RoutedCommand> bind = (name, command) => {
            var button = Find<Button>(name);
            button.Focusable = false;
            button.CommandTarget = TextArea;
            button.Command = command;
        };
        bind("Bold", EditingCommands.ToggleBold);
        bind("Italic", EditingCommands.ToggleItalic);
        bind("Underline", EditingCommands.ToggleUnderline);
        bind("Left", EditingCommands.AlignLeft);
        bind("Center", EditingCommands.AlignCenter);
        bind("Right", EditingCommands.AlignRight);
        bind("Undo", ApplicationCommands.Undo);
        bind("Redo", ApplicationCommands.Redo);
        var fonts = Find<ComboBox>("FontChoice");
        var sizes = Find<ComboBox>("SizeChoice");
        fonts.ItemsSource = new[] { "微软雅黑", "宋体", "黑体", "楷体", "仿宋", "Microsoft YaHei UI", "Arial", "Calibri", "Times New Roman", "Consolas" };
        sizes.ItemsSource = new double[] { 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 48, 72 };
        bool syncing = false;
        Action sync = delegate {
            syncing = true;
            var family = TextArea.Selection.GetPropertyValue(TextElement.FontFamilyProperty) as System.Windows.Media.FontFamily;
            var size = TextArea.Selection.GetPropertyValue(TextElement.FontSizeProperty);
            fonts.SelectedItem = family == null ? null : family.Source.Split(',')[0];
            sizes.SelectedItem = size is double ? (object)Math.Round((double)size * .75, 1) : null;
            syncing = false;
        };
        TextArea.SelectionChanged += delegate { sync(); };
        fonts.SelectionChanged += delegate {
            if (syncing || fonts.SelectedItem == null) return;
            TextArea.Selection.ApplyPropertyValue(TextElement.FontFamilyProperty, new System.Windows.Media.FontFamily((string)fonts.SelectedItem));
            TextArea.Focus();
        };
        sizes.SelectionChanged += delegate {
            if (syncing || sizes.SelectedItem == null) return;
            TextArea.Selection.ApplyPropertyValue(TextElement.FontSizeProperty, (double)sizes.SelectedItem * 4 / 3);
            TextArea.Focus();
        };
    }

    private T Find<T>(string name) where T : class { return (T)Window.FindName(name); }

    internal void SetFile(WordFile opened)
    {
        replacing = true;
        try { TextArea.Document = opened.View(); }
        finally { replacing = false; }
        file = opened;
        ShowMargin("PageHead", "页眉", opened.Header);
        ShowMargin("PageFoot", "页脚", opened.Footer);
        importedName = null;
        SwitchView(null, opened.PathName);
        dirty = false;
        findBar.Visibility = Visibility.Collapsed;
        Describe();UpdateCount();
        Window.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(delegate { TextArea.Focus(); }));
    }

    private void ChooseFile()
    {
        var choose = new OpenFileDialog { Filter = Filter, CheckFileExists = true, Title = "打开文档、表格、幻灯片或 PDF" };
        if (choose.ShowDialog(Window) == true) Open(choose.FileName, true);
    }

    internal bool Open(string path, bool confirm, Task<Engine> prepared = null, Task<WordFile> word = null)
    {
        try
        {
            if (confirm && !MayClose()) return false;
            string extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension == ".xlsx" || extension == ".xlsm" || extension == ".xls" || extension == ".csv" || extension == ".pdf" || IsSlides(path)) OpenOffice(Path.GetFullPath(path), prepared);
            else if (extension == ".doc")
            {
                var imported = word == null ? null : word.GetAwaiter().GetResult();
                SetFile(imported ?? ImportLegacy(path));
                importedName = Path.GetFileName(path);
                Describe();
            }
            else if (extension == ".docx" || extension == ".docm") SetFile(word == null ? WordFile.Open(path) : word.GetAwaiter().GetResult());
            else throw new NotSupportedException("简文暂不支持这种文件格式：" + extension);
            return true;
        }
        catch (Exception e)
        {
            if (!confirm && Window.IsVisible && Application.Current.ShutdownMode == ShutdownMode.OnExplicitShutdown) throw;
            MessageBox.Show(Window, e.Message, "打不开文档", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }
    }

    internal static WordFile ImportLegacy(string path)
    {
        var header = new byte[8];
        using (var source = File.OpenRead(path))
        {
            if (source.Length > 96 * 1024 * 1024) throw new IOException("文件超过 96 MB。");
            source.Read(header, 0, header.Length);
            string signature = System.Text.Encoding.ASCII.GetString(header);
            if (signature.StartsWith("PK")) return WordFile.Open(path);
            if (header[0] == 0xD0 && header[1] == 0xCF) return WordFile.Import(OfficeStorage.WordText(path));
            if (signature.StartsWith(@"{\rtf"))
            {
                if (System.Threading.Thread.CurrentThread.GetApartmentState() != System.Threading.ApartmentState.STA) return null;
                source.Position = 0;
                var flow = new FlowDocument();
                var range = new TextRange(flow.ContentStart, flow.ContentEnd);
                range.Load(source, DataFormats.Rtf);
                return WordFile.Import(new TextRange(flow.ContentStart, flow.ContentEnd).Text);
            }
        }
        return WordFile.Import(LegacyText.Read(path));
    }

    private bool savedCopy;
    private bool ProtectSource { get { return !previewOnly && !savedCopy && (engine == null ? file.NeedsCopy : engine.NeedsCopy); } }
    private string CompatibilityText
    {
        get
        {
            string info = engine == null ? file.Compatibility : engine.Compatibility;
            if (previewOnly)
                return (legacySheet ? "旧版 XLS 以只读方式打开，公式只显示已有结果，图片和复杂排版可能省略。"
                    : "带宏文档以只读方式打开，宏不会执行。") + (string.IsNullOrEmpty(info) ? "" : "\n"+info);
            return ProtectSource ? info + "\n\n为保留原件，首次保存将另存副本。" : info;
        }
    }

    private void ShowMargin(string control, string title, string text)
    {
        var label = Find<TextBlock>(control);
        label.Text = title + "  ·  " + text;
        label.ToolTip = text;
        label.Visibility = string.IsNullOrWhiteSpace(text) ? Visibility.Collapsed : Visibility.Visible;
    }

    private bool Save(bool saveAs)
    {
        if (slides || previewOnly) return false;
        if (!CommitCell()) return false;
        string path = CurrentPath;
        string extension = engine == null ? ".docx" : Path.GetExtension(path).ToLowerInvariant();
        if (ProtectSource || path == null || saveAs || (engine == null && importedName != null))
        {
            var choose = new SaveFileDialog { Filter = extension + "|*" + extension, DefaultExt = extension, AddExtension = true,
                OverwritePrompt = true, FileName = engine == null && importedName != null ? Path.ChangeExtension(importedName, ".docx") :
                    path == null ? "未命名.docx" : ProtectSource ? Path.GetFileNameWithoutExtension(path) + "-副本" + extension : Path.GetFileName(path) };
            if (choose.ShowDialog(Window) != true) return false;
            path = choose.FileName;
            if (ProtectSource && string.Equals(path,CurrentPath,StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(Window,"请使用其他文件名保留原件。","另存副本");
                return false;
            }
        }
        if (!string.Equals(Path.GetExtension(path), extension, StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(Window, "请选择以 " + extension + " 结尾的文件名。", "保存文件", MessageBoxButton.OK);
            return false;
        }
        if (string.Equals(path, CurrentPath, StringComparison.OrdinalIgnoreCase) && File.Exists(path) &&
            File.GetLastWriteTimeUtc(path) != (engine == null ? file.LastWrite : officeTime) &&
            MessageBox.Show(Window, "文件已被其他程序修改，仍要覆盖吗？", "文档有外部修改",
                MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return false;
        try { Write(path);return true; }
        catch (Exception e)
        {
            if (!FileProblem(e)) throw;
            MessageBox.Show(Window, e.Message, "保存失败", MessageBoxButton.OK, MessageBoxImage.Information);
            return false;
        }
    }

    internal void Write(string path)
    {
        if (slides || previewOnly) throw new InvalidOperationException("此文件仅供阅读。");
        if (engine == null) { file.Save(TextArea.Document, path); importedName = null; }
        else
        {
            if (!CommitCell()) throw new InvalidDataException("请先完成单元格编辑。");
            engine.Save(path);
            officePath = path;
            officeTime = File.GetLastWriteTimeUtc(path);
        }
        savedCopy = true;
        dirty = false;
        Describe();
    }

    private static bool FileProblem(Exception e)
    {
        return e is IOException || e is InvalidDataException || e is UnauthorizedAccessException ||
            e is ArgumentException || e is System.Xml.XmlException || e is NotSupportedException;
    }

    private bool MayClose()
    {
        if (!CommitCell()) return false;
        if (!dirty) return true;
        var action = MessageBox.Show(Window, "要保存当前文档的改动吗？", "未保存的改动",
            MessageBoxButton.YesNoCancel, MessageBoxImage.Question, MessageBoxResult.Yes);
        return action == MessageBoxResult.No || (action == MessageBoxResult.Yes && Save(false));
    }

    private void Describe()
    {
        string name = CurrentPath == null ? importedName ?? "未命名" : Path.GetFileName(CurrentPath);
        var notice = Find<Button>("Compatibility");
        notice.ToolTip = CompatibilityText;
        notice.Content = ProtectSource ? "兼容性 · 另存副本" : "兼容性说明";
        notice.Visibility = string.IsNullOrEmpty(CompatibilityText) ? Visibility.Collapsed : Visibility.Visible;
        title.Text = name;
        title.ToolTip = CurrentPath;
        Window.Title = (dirty ? "● " : "") + name + " — 简文";
        status.Text = dirty ? "未保存" : CurrentPath == null ? "新文档" : "已保存";
        if (slides) status.Text = "幻灯片 · 只读";
        if (previewOnly) status.Text = legacySheet ? "XLS · 只读" : "只读 · 宏已禁用";
        if (engine == null && importedName != null) status.Text = (dirty ? "未保存 · " : "") + "已导入 Word 纯文本，保存为 DOCX";
    }

    private void UpdateCount()
    {
        if (engine != null) return;
        var range = new TextRange(TextArea.Document.ContentStart, TextArea.Document.ContentEnd);
        count.Text = range.Text.Count(ch => !char.IsWhiteSpace(ch)).ToString("N0") + " 字符";
    }

    private void ShowFind()
    {
        findBar.Visibility = Visibility.Visible;
        findInput.Focus();findInput.SelectAll();
    }

    private void CloseFind()
    {
        findBar.Visibility = Visibility.Collapsed;TextArea.Focus();
    }

    private void FindText()
    {
        string needle = findInput.Text;
        if (needle.Length == 0) { findResult.Text = "";return; }
        var end = TextArea.Document.ContentEnd;
        var match = Locate(TextArea.Selection.End, end, needle) ?? Locate(TextArea.Document.ContentStart, end, needle);
        findResult.Text = match == null ? "没有找到" : "已找到";
        if (match != null)
        {
            TextArea.Selection.Select(match.Start, match.End);
            var paragraph = match.Start.Paragraph;
            if (paragraph != null) paragraph.BringIntoView();
        }
    }

    private static TextRange Locate(TextPointer start, TextPointer end, string value)
    {
        var pointer = start;
        while (pointer != null && pointer.CompareTo(end) < 0)
        {
            if (pointer.GetPointerContext(LogicalDirection.Forward) == TextPointerContext.Text)
            {
                var run = pointer.GetTextInRun(LogicalDirection.Forward);
                int index = run.IndexOf(value, StringComparison.CurrentCultureIgnoreCase);
                if (index >= 0)
                    return new TextRange(pointer.GetPositionAtOffset(index), pointer.GetPositionAtOffset(index + value.Length));
                pointer = pointer.GetPositionAtOffset(run.Length);
            }
            else pointer = pointer.GetNextContextPosition(LogicalDirection.Forward);
        }
        return null;
    }

    internal void ToggleReading()
    {
        if (!reading && !CommitCell()) return;
        reading = !reading;
        foreach (string name in new[] { "Header", "WordHeader", "SheetHeader", "PageHeader", "Footer" })
            Find<FrameworkElement>(name).Visibility = reading ? Visibility.Collapsed : Visibility.Visible;
        TextArea.IsReadOnly = reading || previewOnly;
        cells.IsReadOnly = reading || previewOnly;
        if (pdf) scroll.Focus();
        else if (engine != null) cells.Focus();
        else TextArea.Focus();
    }

    private void Shortcuts(object sender, KeyEventArgs e)
    {
        Key key = e.Key == Key.System ? e.SystemKey : e.Key;
        if ((key == Key.S && Keyboard.Modifiers == ModifierKeys.Alt) || (reading && key == Key.Escape))
        {
            e.Handled = true;
            if (!e.IsRepeat) ToggleReading();
            return;
        }
        bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
        if (reading && engine != null && !pdf && ctrl &&
            (key == Key.PageDown || key == Key.PageUp || key == Key.Right || key == Key.Left))
        {
            int rows = key == Key.PageDown ? 200 : key == Key.PageUp ? -200 : 0;
            int columns = key == Key.Right ? 26 : key == Key.Left ? -26 : 0;
            TryOffice(() => Navigate(index, rowStart + rows, colStart + columns, 1));
            e.Handled = true;
            return;
        }
        if (reading && ctrl && (key == Key.N || (key == Key.F && engine == null))) ToggleReading();
        bool shift = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;
        if (e.Key == Key.Escape && findBar.Visibility == Visibility.Visible) CloseFind();
        else if (e.Key == Key.F3 && engine == null) FindText();
        else if (!ctrl) return;
        else if (e.Key == Key.O) ChooseFile();
        else if (e.Key == Key.S) Save(shift);
        else if (e.Key == Key.N) { if (MayClose()) SetFile(WordFile.Create()); }
        else if (e.Key == Key.F && engine == null) ShowFind();
        else if (e.Key == Key.W) Window.Close();
        else return;
        e.Handled = true;
    }

    private void FileDrag(object sender, DragEventArgs args)
    {
        if (!args.Data.GetDataPresent(DataFormats.FileDrop)) return;
        var hint = Find<Border>("DropHint");
        string path = Dropped(args.Data);
        args.Handled = true;
        args.Effects = path == null ? DragDropEffects.None : DragDropEffects.Copy;
        if (args.RoutedEvent == DragDrop.PreviewDropEvent)
        {
            hint.Visibility = Visibility.Collapsed;
            if (path != null)
                Window.Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => Open(path, true)));
            return;
        }
        Find<TextBlock>("DropAction").Text = path == null ? "请拖入一个支持的文件" : "松开即可打开";
        Find<TextBlock>("DropName").Text = path == null ? "Word、Excel、CSV、PDF、PowerPoint" : Path.GetFileName(path);
        hint.Visibility = Visibility.Visible;
    }

    private static string Dropped(IDataObject data)
    {
        var files = data.GetData(DataFormats.FileDrop) as string[];
        return files != null && files.Length == 1 && new[] { ".docx", ".docm", ".doc", ".xlsx", ".xlsm", ".xls", ".csv", ".pdf", ".ppt", ".pptx", ".pptm" }.Contains(Path.GetExtension(files[0]).ToLowerInvariant())
            ? files[0] : null;
    }
}

internal static class Program
{
    static Program() { ManagedDependencies.Register(); }

    [STAThread]
    public static void Main(string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnMainWindowClose };
        app.Run(CreateWindow(args.Length == 0 ? null : args[0]).Window);
    }

    internal static EditorWindow CreateWindow(string path)
    {
        System.Windows.Media.RenderOptions.ProcessRenderMode = System.Windows.Interop.RenderMode.SoftwareOnly;
        bool open = File.Exists(path);
        Task<Engine> prepared = null;
        Task<WordFile> word = null;
        if (open)
        {
            path = Path.GetFullPath(path);
            switch (Path.GetExtension(path).ToLowerInvariant())
            {
                case ".docm": case ".docx": word = Task.Run(() => WordFile.Open(path)); break;
                case ".doc": word = Task.Run(() => EditorWindow.ImportLegacy(path)); break;
                case ".pdf": case ".csv": case ".xls": case ".xlsm": case ".xlsx": case ".pptm": case ".ppt": case ".pptx":
                    prepared = Task.Run(() => Engine.Open(path, true));
                    break;
            }
        }
        var editor = new EditorWindow();
        if (open)
            editor.Window.Dispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(() => editor.Open(path, false, prepared, word)));
        return editor;
    }
}
