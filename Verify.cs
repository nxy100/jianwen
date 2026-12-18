using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;

internal static class Verify
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static void Expect(bool value, string message)
    {
        if (!value) throw new InvalidOperationException(message);
    }

    private static void Capture(Window window, string file)
    {
        var visual = (FrameworkElement)window.Content;
        var size = new Size((int)visual.ActualWidth, (int)visual.ActualHeight);
        var drawing = new DrawingVisual();
        using (var context = drawing.RenderOpen())
        {
            var bounds = new Rect(size);
            context.DrawRectangle(window.Background, null, bounds);
            context.DrawRectangle(new VisualBrush(visual), null, bounds);
        }
        var target = new RenderTargetBitmap((int)size.Width, (int)size.Height, 96, 96, PixelFormats.Pbgra32);
        target.Render(drawing);
        var png = new PngBitmapEncoder();png.Frames.Add(BitmapFrame.Create(target));
        using (var stream = File.Create(file)) png.Save(stream);
    }

    private static byte[] Entry(string path, string name)
    {
        using (var source = File.OpenRead(path))
        using (var zip = new ZipArchive(source))
        using (var entry = zip.GetEntry(name).Open())
        using (var buffer = new MemoryStream())
        {
            entry.CopyTo(buffer);return buffer.ToArray();
        }
    }

    private static async Task Drop(EditorWindow editor, UIElement target, string path)
    {
        Expect(target.AllowDrop, "accept drops on " + target.GetType().Name);
        var data = new DataObject(DataFormats.FileDrop, new[] { path });
        var constructor = typeof(DragEventArgs).GetConstructors(System.Reflection.BindingFlags.NonPublic |
            System.Reflection.BindingFlags.Instance).Single();
        foreach (var route in new[] { DragDrop.PreviewDragEnterEvent, DragDrop.PreviewDragOverEvent, DragDrop.PreviewDropEvent })
        {
            var args = (DragEventArgs)constructor.Invoke(new object[] { data, DragDropKeyStates.None,
                DragDropEffects.Copy, target, new Point(10, 10) });
            args.RoutedEvent = route;
            target.RaiseEvent(args);
            Expect(args.Handled && args.Effects == DragDropEffects.Copy, route.Name);
            Expect(((Border)editor.Window.FindName("DropHint")).Visibility ==
                (route == DragDrop.PreviewDropEvent ? Visibility.Collapsed : Visibility.Visible), "drop hint");
        }
        await editor.Window.Dispatcher.InvokeAsync(delegate { }, DispatcherPriority.ApplicationIdle);
        Expect(editor.Window.Title.Contains(Path.GetFileName(path)), "drop " + path);
        Console.WriteLine("PASS drop on " + target.GetType().Name);
    }

    private static async Task CheckReading(EditorWindow editor)
    {
        var state = editor.Window.WindowState;
        var style = editor.Window.WindowStyle;
        var resize = editor.Window.ResizeMode;
        Func<Rect> bounds = () => new Rect(editor.Window.Left, editor.Window.Top,
            editor.Window.ActualWidth, editor.Window.ActualHeight);
        var originalBounds = bounds();
        string title = editor.Window.Title;
        editor.ToggleReading();
        await editor.Window.Dispatcher.InvokeAsync(delegate { }, DispatcherPriority.ApplicationIdle);
        foreach (string name in new[] { "Header", "WordHeader", "SheetHeader", "PageHeader", "Footer" })
            Expect(!((FrameworkElement)editor.Window.FindName(name)).IsVisible, "reading hides " + name);
        Expect(editor.Window.WindowStyle == style && editor.Window.WindowState == state &&
            editor.Window.ResizeMode == resize && bounds() == originalBounds, "reading keeps window frame and bounds");
        Expect(editor.TextArea.IsReadOnly && ((DataGrid)editor.Window.FindName("Cells")).IsReadOnly, "read only");
        var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor.Window),
            Environment.TickCount, Key.Escape) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
        editor.Window.RaiseEvent(escape);
        await editor.Window.Dispatcher.InvokeAsync(delegate { }, DispatcherPriority.ApplicationIdle);
        Expect(escape.Handled && bounds() == originalBounds && editor.Window.WindowState == state && editor.Window.Title == title &&
            ((FrameworkElement)editor.Window.FindName("Header")).IsVisible && ((FrameworkElement)editor.Window.FindName("Footer")).IsVisible &&
            !editor.TextArea.IsReadOnly && !((DataGrid)editor.Window.FindName("Cells")).IsReadOnly, "reading restores editor");
        Console.WriteLine("PASS reading mode " + title);
    }

    private static async Task Run(EditorWindow editor, string folder)
    {
        string original = Path.Combine(folder, "会议纪要.docx");
        string edited = Path.Combine(folder, "会议纪要-已编辑.docx");
        Expect(editor.Open(original, false), "open external Word document");
        await Task.Delay(180);
        await CheckReading(editor);
        editor.Window.UpdateLayout();
        var blocks = editor.TextArea.Document.Blocks.ToArray();
        var notes = (Paragraph)blocks[1];
        var marked = notes.Inlines.OfType<Run>().Single(run => run.Text == "待审阅");
        Expect(marked.FontWeight == FontWeights.Bold, "original bold run appears in editor");
        Expect(blocks.OfType<Paragraph>().Any(p => p.Inlines.OfType<InlineUIContainer>().Any(o => o.Child is Image)), "embedded picture is shown");
        editor.TextArea.Focus();
        editor.TextArea.Selection.Select(marked.ContentStart, marked.ContentEnd);
        TextCompositionManager.StartComposition(new TextComposition(InputManager.Current, editor.TextArea, "已审阅"));
        await editor.Window.Dispatcher.InvokeAsync(delegate { }, DispatcherPriority.ApplicationIdle);
        var editedRuns = notes.Inlines.OfType<Run>().ToArray();
        Expect(editedRuns.Any(r => r.Text == "已审阅" && r.FontWeight == FontWeights.Bold),
            "typing over selected bold text preserves its weight: " +
            string.Join(", ", editedRuns.Select(r => r.Text + "/" + r.FontWeight)));
        Expect(editor.TextArea.Undo() && notes.Inlines.OfType<Run>().Any(r => r.Text == "待审阅" &&
            r.FontWeight == FontWeights.Bold), "undo styled replacement");
        Expect(editor.TextArea.Redo() && notes.Inlines.OfType<Run>().Any(r => r.Text == "已审阅" &&
            r.FontWeight == FontWeights.Bold), "redo styled replacement");
        var table = blocks.OfType<Table>().Single();
        var cell = (Paragraph)table.RowGroups[0].Rows[1].Cells[1].Blocks.FirstBlock;
        var cellText = new TextRange(cell.ContentStart, cell.ContentEnd);
        cellText.Text = "周五上午";

        editor.TextArea.Focus();
        var closing = blocks.OfType<Paragraph>().Last();
        editor.TextArea.CaretPosition = closing.ContentEnd;
        EditingCommands.EnterParagraphBreak.Execute(null, editor.TextArea);
        editor.TextArea.Selection.Text = "补充说明：本次修改已确认。";
        editor.Write(edited);
        Expect(Entry(original, "word/header1.xml").SequenceEqual(Entry(edited, "word/header1.xml")), "header part is untouched");
        Expect(Entry(original, "word/media/image1.png").SequenceEqual(Entry(edited, "word/media/image1.png")), "image remains byte-identical");
        XDocument latest;
        using (var bytes = new MemoryStream(Entry(edited, "word/document.xml"))) latest = XDocument.Load(bytes);
        var paragraphs = latest.Root.Element(W + "body").Elements(W + "p").ToArray();
        Expect(paragraphs.Length == blocks.OfType<Paragraph>().Count() + 1, "Enter creates a native Word paragraph");
        Expect(latest.Descendants(W + "t").Any(t => t.Value == "周五上午"), "table edit reaches the saved XML");
        var change = latest.Descendants(W + "t").Single(t => t.Value == "已审阅");
        var bold = change.Parent.Element(W + "rPr").Element(W + "b");
        Expect(bold != null && new[] { null, "1", "on", "true" }.Contains((string)bold.Attribute(W + "val")),
            "bold survives a text edit");
        Expect(editor.Open(edited, false), "saved document reopens");
        Expect(editor.TextArea.Document.Blocks.OfType<Paragraph>().Any(p =>
            new TextRange(p.ContentStart, p.ContentEnd).Text.Contains("补充说明")), "new text appears after reopening");
        await Task.Delay(80);
        editor.Window.UpdateLayout();
        Capture(editor.Window, Path.Combine(folder, "preview.png"));
        editor.Write(edited);
        Expect(Entry(edited, "word/header1.xml").SequenceEqual(Entry(original, "word/header1.xml")), "repeated saves preserve package parts");
        editor.SetFile(WordFile.Create());
        editor.TextArea.Selection.Text = "用简文新建的 Word 文档。";
        string created = Path.Combine(folder, "新建文档.docx");
        editor.Write(created);
        Expect(editor.Open(created, false), "new Word document reopens");
        Action<string> click = name => ((Button)editor.Window.FindName(name)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        await Drop(editor, editor.TextArea, Path.Combine(folder, "账目.xlsx"));
        await Task.Delay(200);
        var grid = (DataGrid)editor.Window.FindName("Cells");
        grid.UpdateLayout();
        grid.Focus();
        grid.CurrentCell = new DataGridCellInfo(grid.Items[1], grid.Columns[1]);
        Expect(grid.BeginEdit(), "start cell edit");
        grid.UpdateLayout();
        var input = (TextBox)grid.Columns[1].GetCellContent(grid.Items[1]);
        Expect(input.Text == "32", "read existing number");
        input.Text = "57";
        string workbook = Path.Combine(folder, "保存.xlsx");
        editor.Write(workbook);
        await Drop(editor, grid, workbook);
        await Task.Delay(150);
        grid.UpdateLayout();
        Expect(((TextBlock)grid.Columns[1].GetCellContent(grid.Items[1])).Text == "57", "saved number");
        Capture(editor.Window, Path.Combine(folder, "sheet.png"));
        await CheckReading(editor);
        ((ComboBox)editor.Window.FindName("Sheets")).SelectedIndex = 1;
        click("DownRows"); click("RightCols");
        Expect(((System.Data.DataRowView)grid.Items[21])[2].ToString() == "测试", "switch sheets, page rows and columns");
        Console.WriteLine("PASS XLSX");
        string csvSource = Path.Combine(folder, "sample.csv");
        if (!File.Exists(csvSource)) File.WriteAllText(csvSource, "\"id\",\"item\"\r\n\"001\",\"a,b\"\r\n");
        await Drop(editor, grid, csvSource);
        await CheckReading(editor);
        string csvCopy = Path.Combine(folder, "roundtrip.csv");
        editor.Write(csvCopy);
        Expect(File.ReadAllBytes(csvSource).SequenceEqual(File.ReadAllBytes(csvCopy)), "CSV byte preservation");
        grid.UpdateLayout();
        grid.Focus();
        grid.CurrentCell = new DataGridCellInfo(grid.Items[1], grid.Columns[0]);
        Expect(grid.BeginEdit(), "CSV edit");
        grid.UpdateLayout();
        ((TextBox)grid.Columns[0].GetCellContent(grid.Items[1])).Text = "001,中文";
        editor.Write(csvCopy);
        editor.Open(csvCopy, false);
        Expect(((System.Data.DataRowView)grid.Items[1])[0].ToString() == "001,中文", "CSV quoted text");
        Console.WriteLine("PASS CSV " + ((TextBlock)editor.Window.FindName("Extent")).Text);
        foreach (var legacy in new[] { "Word6.doc", "Word95.doc" })
        {
            editor.Open(Path.Combine(folder, legacy), false);
            var body = new TextRange(editor.TextArea.Document.ContentStart, editor.TextArea.Document.ContentEnd).Text;
            Expect(body.Contains("quick brown fox") && !body.Contains("Log4j"), legacy);
            Console.WriteLine("PASS " + legacy);
        }
        string disguised = Path.Combine(folder, "兼容测试.doc");
        File.WriteAllText(disguised, @"{\rtf1\ansi Legacy RTF\par Second paragraph}");
        editor.Open(disguised, false);
        Expect(new TextRange(editor.TextArea.Document.ContentStart, editor.TextArea.Document.ContentEnd).Text.Contains("Second paragraph"), "RTF");
        File.WriteAllText(disguised, "<html><head><style>hidden</style></head><body><p>中文正文</p></body></html>", System.Text.Encoding.GetEncoding(936));
        editor.Open(disguised, false);
        Expect(new TextRange(editor.TextArea.Document.ContentStart, editor.TextArea.Document.ContentEnd).Text.Trim() == "中文正文", "GBK HTML");
        Console.WriteLine("PASS RTF and HTML");
        editor.Open(Path.Combine(folder, "simple.doc"), false);
        Expect(new TextRange(editor.TextArea.Document.ContentStart, editor.TextArea.Document.ContentEnd).Text.Contains("Word 97-SR2"), "legacy Word text");
        editor.TextArea.AppendText("中文修改");
        string converted = Path.Combine(folder, "导入.docx");
        editor.Write(converted);
        editor.Open(converted, false);
        Expect(new TextRange(editor.TextArea.Document.ContentStart, editor.TextArea.Document.ContentEnd).Text.Contains("中文修改"), "legacy edit");
        Console.WriteLine("PASS DOC import and save as DOCX");
        var pages = (Canvas)editor.Window.FindName("Pages");
        editor.Open(Path.Combine(folder, "阅读.pdf"), false);
        var cleanCopy = Path.Combine(folder, "阅读副本.pdf");
        editor.Write(cleanCopy);
        Expect(File.ReadAllBytes(cleanCopy).SequenceEqual(File.ReadAllBytes(Path.Combine(folder, "阅读.pdf"))), "unchanged PDF copy");
        editor.Open(cleanCopy, false);
        editor.Write(cleanCopy);
        editor.Open(Path.Combine(folder, "阅读.pdf"), false);
        var scroll = (ScrollViewer)editor.Window.FindName("PageScroll");
        for (int retry = 0; retry < 100 && !pages.Children.OfType<Border>().Any(panel => panel.Child is Image); retry++)
            await Task.Delay(50);
        Expect(pages.Children.OfType<Border>().Any(panel => panel.Child is Image), "render after rapid PDF switch");
        scroll.ScrollToVerticalOffset(950);
        await editor.Window.Dispatcher.InvokeAsync(delegate { }, DispatcherPriority.ApplicationIdle);
        click("Larger");
        await editor.Window.Dispatcher.InvokeAsync(delegate { }, DispatcherPriority.ApplicationIdle);
        Expect(scroll.VerticalOffset > 1100 && scroll.VerticalOffset < 1400, "zoom keeps reading location");
        double position = scroll.VerticalOffset;
        var note = (TextBox)editor.Window.FindName("Note");
        note.Text = "撤销";
        editor.AddText(1, 60, 120);
        click("UndoNote");
        note.Text = "已确认";
        editor.AddText(1, 60, 90);
        await Task.Delay(350);
        Expect(Math.Abs(position - scroll.VerticalOffset) < 2, "edit preserves scroll");
        string saved = Path.Combine(folder, "保存.pdf");
        editor.Write(saved);
        await Drop(editor, scroll, saved);
        await Task.Delay(150);
        scroll.ScrollToVerticalOffset(910);
        for (int retry = 0; retry < 40; retry++)
        {
            await Task.Delay(100);
            if (pages.Children.OfType<Border>().Count(panel => panel.Child is Image) == 2) break;
        }
        Expect(pages.Children.OfType<Border>().Count(panel => panel.Child is Image) == 2, "two rendered pages");
        Expect(scroll.VerticalOffset > 900 && scroll.VerticalOffset < 920, "continuous scrolling");
        Capture(editor.Window, Path.Combine(folder, "pdf.png"));
        await CheckReading(editor);
        Console.WriteLine("PASS PDF");
        foreach (var name in new[] { "basic.ppt", "shapes.pptx" })
        {
            using (var deck = new SlideReader(Path.Combine(folder, name)))
            {
                Expect(deck.Layout.sizes.Length == (name == "basic.ppt" ? 2 : 6), name + " page order");
                for (int page = 0; page < deck.Layout.sizes.Length; page++)
                {
                    var image = await Task.Run(() => deck.Draw(page, 1));
                    var drawing = (DrawingGroup)((DrawingImage)image).Drawing;
                    Expect(image.IsFrozen && drawing.Children.Count > 1, name + " page " + (page + 1));
                    var visual = new DrawingVisual();
                    using (var context = visual.RenderOpen()) context.DrawImage(image, new Rect(0,0,720,540));
                    var pixels = new RenderTargetBitmap(720,540,96,96,PixelFormats.Pbgra32);
                    pixels.Render(visual);
                    byte[] data = new byte[720*540*4];
                    pixels.CopyPixels(data, 720*4, 0);
                    Expect(data.Count(b => b < 235) > 200, "nonblank slide " + page);
                    var output = new PngBitmapEncoder();
                    output.Frames.Add(BitmapFrame.Create(pixels));
                    using (var stream = File.Create(Path.Combine(folder, name + "-" + (page+1) + ".png"))) output.Save(stream);
                }
            }
            editor.Open(Path.Combine(folder, name), false);
            for (int retry = 0; retry < 120; retry++)
            {
                await Task.Delay(100);
                if (pages.Children.OfType<Border>().Any(panel => panel.Child is Image)) break;
            }
            Expect(pages.Children.OfType<Border>().Any(panel => panel.Child is Image), name + " preview");
            Expect(!((Button)editor.Window.FindName("SaveFile")).IsVisible, "read only");
            Capture(editor.Window, Path.Combine(folder, name + ".png"));
            await CheckReading(editor);
            Console.WriteLine("PASS " + name);
        }
        editor.SetFile(WordFile.Create());
        editor.TextArea.Focus();
        editor.TextArea.Selection.Text = "标题正文";
        var firstRun = ((Paragraph)editor.TextArea.Document.Blocks.FirstBlock).Inlines.OfType<Run>().First();
        editor.TextArea.Selection.Select(firstRun.ContentStart, firstRun.ContentStart.GetPositionAtOffset(2));
        EditingCommands.ToggleBold.Execute(null, editor.TextArea);
        EditingCommands.ToggleItalic.Execute(null, editor.TextArea);
        EditingCommands.ToggleUnderline.Execute(null, editor.TextArea);
        EditingCommands.AlignCenter.Execute(null, editor.TextArea);
        ((ComboBox)editor.Window.FindName("SizeChoice")).SelectedItem = 18.0;
        ((ComboBox)editor.Window.FindName("FontChoice")).SelectedItem = "宋体";
        string styled = Path.Combine(folder, "格式.docx");
        editor.Write(styled);
        editor.Open(styled, false);
        var paragraph = (Paragraph)editor.TextArea.Document.Blocks.FirstBlock;
        var runs = paragraph.Inlines.OfType<Run>().ToArray();
        Expect(paragraph.TextAlignment == TextAlignment.Center && runs[0].FontWeight == FontWeights.Bold &&
            runs[0].FontStyle == FontStyles.Italic && runs[0].TextDecorations.Count > 0 &&
            runs[0].FontSize == 24 && runs[0].FontFamily.Source.StartsWith("宋体") &&
            runs.Last().FontWeight == FontWeights.Normal, "Word formatting");
        await CheckCompatibility(editor,folder);
        Console.WriteLine("PASS Word formatting");
        Console.WriteLine("PASS external DOCX, native paragraph editing, table cells, formatting, intact header and picture, Save As, repeated save and new DOCX.");
    }

    private static async Task CheckCompatibility(EditorWindow editor,string folder)
    {
        string dir=Path.Combine(folder,"compat-check");
        if (!Directory.Exists(dir)) return;
        var window=editor.Window;
        var notice=(Button)window.FindName("Compatibility");
        foreach (string name in new[]{"features","strict"})
        {
            string doc=Path.Combine(dir,name+".docx");
            Expect(editor.Open(doc,false),"open "+doc);
            window.UpdateLayout();
            Expect(((TextBlock)window.FindName("PageHead")).Text.Contains("HeaderMarker") &&
                ((TextBlock)window.FindName("PageFoot")).Text.Contains("FooterMarker"),"header/footer");
            var tags=editor.TextArea.Document.Blocks.OfType<Paragraph>().SelectMany(p=>p.Inlines.OfType<InlineUIContainer>())
                .Select(c=>c.Child).OfType<TextBlock>().ToArray();
            Expect(tags.Select(t=>t.Text).SequenceEqual(new[]{"1.","2.","•","EquationMarker","(a)/(b)","〔脚注〕","ContentsMarker"}),
                "lists/math/content controls "+string.Join("|",tags.Select(t=>t.Text)));
            Expect(((TextBlock)tags[5].ToolTip).Text=="NoteMarker","footnote");
            Expect(notice.IsVisible && notice.Content.ToString().Contains("副本"),"copy notice");
            Capture(window,Path.Combine(folder,"compat-word.png"));
            ((Paragraph)editor.TextArea.Document.Blocks.FirstBlock).Inlines.Add(new Run(" edited"));
            editor.Write(Path.Combine(dir,"edited-"+name+".docx"));
            Expect(!notice.Content.ToString().Contains("副本"),"save copy only once");
            string sheet=Path.Combine(dir,name+".xlsx");
            Expect(editor.Open(sheet,false),"open "+sheet);
            await Task.Delay(100);
            var grid=(DataGrid)window.FindName("Cells");
            grid.UpdateLayout();
            Func<int,int,string> read=(r,c)=>((System.Data.DataRowView)grid.Items[r])[c].ToString();
            Expect(grid.Items.Count==199 && grid.Columns[5].Visibility==Visibility.Collapsed && read(2,0)=="Merged","hidden rows and columns");
            Expect(read(1,1)=="25%" && read(1,3)=="000123" && read(1,4)=="2026-12-15 09:05:12","number formats");
            Expect(read(3,0)=="¥1,234.56" && read(3,1)=="12.50%" && read(3,2)=="84:00:00","currency & elapsed time");
            Expect(((Button)window.FindName("SheetObjects")).IsVisible,"gallery button");
            Capture(window,Path.Combine(folder,"compat-grid.png"));
            using (var book=Engine.Open(sheet,false))
            {
                var panel=(DockPanel)book.Workbook.ObjectPanel(0,0,0);
                var select=panel.Children.OfType<ComboBox>().Single();
                var image=panel.Children.OfType<Image>().Single();
                Expect(select.Items.Count==2 && image.Source is BitmapSource,"worksheet image");
                select.SelectedIndex=1;
                var chart=image.Source as DrawingImage;
                Expect(chart!=null && ((DrawingGroup)chart.Drawing).Children.Count>6,"worksheet chart");
            }
            Action<int,int,string> edit=(r,c,text)=>{
                grid.Focus();
                grid.CurrentCell=new DataGridCellInfo(grid.Items[r],grid.Columns[c]);
                Expect(grid.BeginEdit(),"start format edit");
                grid.UpdateLayout();
                ((TextBox)grid.Columns[c].GetCellContent(grid.Items[r])).Text=text;
                Expect(grid.CommitEdit(DataGridEditingUnit.Cell,true) && grid.CommitEdit(DataGridEditingUnit.Row,true),"commit edit");
            };
            edit(1,1,"37.5%");
            edit(3,0,"¥2,456.78");
            edit(3,3,"after-hidden");
            edit(1,4,"2026-12-16 10:01:02");
            string copy=Path.Combine(dir,"edited-"+name+".xlsx");
            editor.Write(copy);
            Expect(editor.Open(copy,false),"reopen edited sheet");
            Expect(read(1,1)=="38%" && read(3,0)=="¥2,456.78" && read(3,3)=="after-hidden" &&
                read(1,4)=="2026-12-16 10:01:02","saved edited values "+read(1,1)+" "+read(3,0)+" "+read(3,3)+" "+read(1,4));
            Console.WriteLine("PASS "+name+" Word and Excel compatibility, gallery and edits");
        }
        var cells = (DataGrid)window.FindName("Cells");
        await Drop(editor,cells,Path.Combine(dir,"legacy.xls"));
        var sheets = (ComboBox)window.FindName("Sheets");
        Expect(sheets.Items.Count==2 && cells.IsReadOnly && cells.Items.Count==199 &&
            cells.Columns[2].Visibility==Visibility.Collapsed,"XLS visibility "+sheets.Items.Count+" "+cells.Items.Count+" "+cells.Columns[2].Visibility);
        var first = (System.Data.DataRowView)cells.Items[0];
        Expect(first[0].ToString()=="中文" && first[1].ToString()=="25%" &&
            ((System.Data.DataRowView)cells.Items[1])[0].ToString()=="第三行","XLS values");
        sheets.SelectedIndex=1;
        Expect(((System.Data.DataRowView)cells.Items[0])[0].ToString()=="合计","XLS sheet navigation");
        Console.WriteLine("PASS read-only XLS, hidden sheets, rows and columns");
        foreach (var ext in new[]{"docm","xlsm","pptm"})
        {
            string path=Path.Combine(dir,"preview."+ext);
            if (ext=="pptm" && !File.Exists(path)) continue;
            Expect(editor.Open(path,false),ext);
            editor.ToggleReading(); editor.ToggleReading();
            Expect(editor.TextArea.IsReadOnly && cells.IsReadOnly && !((Button)window.FindName("SaveFile")).IsVisible,ext+" read-only");
            bool rejected=false;
            try { editor.Write(Path.Combine(dir,"refused."+ext)); } catch (InvalidOperationException) { rejected=true; }
            Expect(rejected,ext+" write rejected");
            Console.WriteLine("PASS read-only "+ext);
        }
        editor.SetFile(WordFile.Create());
        Expect(!editor.TextArea.IsReadOnly && !cells.IsReadOnly,"restore editing");
    }

    private static void MeasureEdits(string folder)
    {
        ManagedDependencies.Register();
        foreach (var name in new[] { "账目.xlsx", "large.xlsx", "阅读.pdf", "rotation.pdf", "check-edit.xlsx" })
        {
            var path=Path.Combine(folder,name);
            if (!File.Exists(path)) continue;
            Console.WriteLine(name);
            using (var engine=Engine.Open(path,false))
            {
                bool pdf=name.EndsWith(".pdf");
                int column=name=="large.xlsx"?3:2;
                var timer=System.Diagnostics.Stopwatch.StartNew();
                if(pdf) engine.AddText(0,60,90,"已确认");
                else engine.EditCell(0,2,column,"41");
                Console.WriteLine("first edit {0:F2}ms",timer.Elapsed.TotalMilliseconds);
                if(pdf)
                {
                    for(int i=1;i<engine.First.sizes.Length && i<4;i++) engine.AddText(i,60,90,"已确认");
                    engine.AddText(0,10,20,"撤销");
                    bool more;
                    Expect(engine.UndoText(out more)==0 && more,"undo note");
                }
                if(name=="check-edit.xlsx")
                {
                    engine.EditCell(0,1,1,"修改");
                    engine.EditCell(0,5,3,"0012");
                    engine.EditCell(0,8,2,"=SUM(A2:B2)");
                    engine.EditCell(0,9,3,"TRUE");
                    engine.EditCell(0,12,27,"中文");
                    bool rejected=false;
                    try {engine.EditCell(0,4,2,"bad");} catch(InvalidDataException){rejected=true;}
                    Expect(rejected,"merged cell");
                    engine.Sheet(1,0,0);
                    rejected=false;
                    try {engine.EditCell(1,1,1,"bad");} catch(InvalidDataException){rejected=true;}
                    Expect(rejected,"sheet protection");
                    engine.EditCell(1,1,2,"允许");
                    Expect(engine.Sheet(0,0,26).cells.Any(c=>(string)c[2]=="中文"),"pending changes");
                }
                string target=Path.Combine(folder,"test-"+name);
                engine.Save(target);
                engine.Save(target);
                using(var check=Engine.Open(target,false))
                {
                    if(pdf)Expect(check.Render(0,1)!=null,"reopen PDF");
                    else Expect(check.First.cells.Any(c=>(int)c[0]==1 && (int)c[1]==column-1 && (string)c[2]=="41"),"reopen workbook");
                }
            }
        }
    }

    [STAThread]
    public static void Main(string[] args)
    {
        if(args.Length==2 && args[1]=="--edits")
        {
            try { MeasureEdits(args[0]); }
            catch(Exception e) { Console.Error.WriteLine(e);Environment.ExitCode=1; }
            return;
        }
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var editor = Program.CreateWindow(args.Length == 2 ? args[1] : null);
        if (args.Length == 2)
        {
            DateTime started = System.Diagnostics.Process.GetCurrentProcess().StartTime;
            var pages = (Canvas)editor.Window.FindName("Pages");
            var grid = (DataGrid)editor.Window.FindName("Cells");
            string extension = Path.GetExtension(args[1]).ToLowerInvariant();
            var timer = new DispatcherTimer(DispatcherPriority.ApplicationIdle) { Interval = TimeSpan.FromMilliseconds(12) };
            timer.Tick += delegate {
                var elapsed = DateTime.Now - started;
                var first = pages.Children.OfType<Border>().FirstOrDefault();
                var image = first == null ? null : first.Child as Image;
                bool ready = image != null && image.ActualHeight > 0 && image.IsVisible;
                if (extension == ".doc" || extension == ".docx")
                    ready = editor.TextArea.IsVisible && editor.TextArea.ActualHeight > 0 &&
                        !new TextRange(editor.TextArea.Document.ContentStart, editor.TextArea.Document.ContentEnd).IsEmpty;
                if (extension == ".xlsx" || extension == ".csv")
                    ready = grid.IsVisible && grid.Items.Count > 0 && grid.Columns[0].GetCellContent(grid.Items[0]) != null;
                if (ready && editor.Window.Title.Contains(Path.GetFileName(args[1])))
                {
                    timer.Stop();
                    Console.WriteLine("{0} first frame {1:F0} ms", Path.GetFileName(args[1]), elapsed.TotalMilliseconds);
                    Capture(editor.Window, Path.Combine(args[0], "startup.png"));
                    app.Shutdown();
                }
                else if (elapsed.TotalSeconds > 30)
                {
                    Console.Error.WriteLine("No visible frame");
                    app.Shutdown(1);
                }
            };
            timer.Start();
            app.Run(editor.Window);
            return;
        }
        editor.Window.Show();
        app.Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(async delegate {
            try { await Run(editor, args[0]); }
            catch (Exception e) { Console.Error.WriteLine(e);Environment.ExitCode = 1; }
            finally { app.Shutdown(); }
        }));
        app.Run();
    }
}
