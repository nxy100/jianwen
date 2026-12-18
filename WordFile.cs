using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml;
using System.Xml.Linq;

internal sealed partial class WordFile
{
    private XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private XNamespace Frame = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private const string Part = "word/document.xml";
    private const int MaxFile = 96 * 1024 * 1024;
    private readonly Dictionary<string, XElement> styles = new Dictionary<string, XElement>();
    private readonly Dictionary<string, ImageSource> images = new Dictionary<string, ImageSource>();
    private byte[] package;
    private XDocument document;
    private readonly Dictionary<Paragraph, string> formats = new Dictionary<Paragraph, string>();
    internal string PathName { get; private set; }
    internal DateTime LastWrite { get; private set; }

    internal static WordFile Open(string path)
    {
        var info = new FileInfo(path);
        if (info.Length > MaxFile) throw new IOException("文件超过 96 MB。");
        var file = new WordFile { package = File.ReadAllBytes(info.FullName), PathName = info.FullName,
            LastWrite = info.LastWriteTimeUtc };
        using (var bytes = new MemoryStream(file.package, false))
        using (var zip = new ZipArchive(bytes, ZipArchiveMode.Read))
        {
            file.document = Load(zip, Part);
            if (file.document != null && file.document.Root != null &&
                file.document.Root.Name.NamespaceName == "http://purl.oclc.org/ooxml/wordprocessingml/main")
            {
                file.W = file.document.Root.Name.Namespace;
                file.R = "http://purl.oclc.org/ooxml/officeDocument/relationships";
                file.Drawing = "http://purl.oclc.org/ooxml/drawingml/main";
                file.Frame = "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing";
            }
            var W = file.W;
            if (file.document == null || file.document.Root == null || file.document.Root.Element(W + "body") == null)
                throw new InvalidDataException("这个文件没有可编辑的 Word 正文。");
            if (zip.Entries.Any(entry => entry.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("此 DOCX 有数字签名。请先用原办公软件另存副本。");
            var settings = Load(zip, "word/settings.xml");
            var protection = settings == null ? null : settings.Root.Element(W + "documentProtection");
            if (protection != null && ((string)protection.Attribute(W + "enforcement") == "1" ||
                (string)protection.Attribute(W + "enforcement") == "true"))
                throw new InvalidDataException("该文档限制编辑。");
            var layout = Load(zip, "word/styles.xml");
            if (layout != null)
                foreach (var style in layout.Root.Elements(W + "style"))
                {
                    string id = (string)style.Attribute(W + "styleId");
                    if (id != null) file.styles[id] = style;
                }
            file.LoadImages(zip);
            file.LoadCompatibility(zip);
        }
        return file;
    }

    internal static WordFile Import(string text)
    {
        var file = Create();
        var W = file.W;
        var body = file.document.Root.Element(W + "body");
        body.Element(W + "p").ReplaceWith(text.Replace("\r", "").Split('\n').Select(line =>
            new XElement(W + "p", new XElement(W + "r", new XElement(W + "t",
                new XAttribute(XNamespace.Xml + "space", "preserve"), new string(line.Where(XmlConvert.IsXmlChar).ToArray()))))));
        return file;
    }

    internal static WordFile Create()
    {
        var file = new WordFile();
        var W = file.W;
        var section = new XElement(W + "sectPr",
            new XElement(W + "pgSz", new XAttribute(W + "w", 12240), new XAttribute(W + "h", 15840)),
            new XElement(W + "pgMar", new XAttribute(W + "top", 1440), new XAttribute(W + "right", 1440),
                new XAttribute(W + "bottom", 1440), new XAttribute(W + "left", 1440),
                new XAttribute(W + "header", 720), new XAttribute(W + "footer", 720), new XAttribute(W + "gutter", 0)));
        var body = new XElement(W + "body", new XElement(W + "p"), section);
        file.document = new XDocument(new XElement(W + "document",
            new XAttribute(XNamespace.Xmlns + "w", W), body));
        return file;
    }

    private static XDocument Load(ZipArchive zip, string name)
    {
        var entry = zip.GetEntry(name);
        if (entry == null) return null;
        if (entry.Length > 16 * 1024 * 1024) throw new InvalidDataException("文档结构太大。");
        using (var stream = entry.Open())
        using (var xml = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null, MaxCharactersInDocument = 16L * 1024 * 1024 }))
            return XDocument.Load(xml, LoadOptions.PreserveWhitespace);
    }

    private void LoadImages(ZipArchive zip)
    {
        var relations = Load(zip, "word/_rels/document.xml.rels");
        if (relations == null) return;
        var origin = new Uri("https://docx.invalid/word/document.xml");
        int total = 0;
        foreach (var relation in relations.Root.Elements())
        {
            string type = (string)relation.Attribute("Type"), target = (string)relation.Attribute("Target");
            string id = (string)relation.Attribute("Id");
            Uri location;
            if (id == null || type == null || !type.EndsWith("/image", StringComparison.Ordinal) ||
                (string)relation.Attribute("TargetMode") == "External" || target == null ||
                !Uri.TryCreate(origin, target, out location) || location.Host != origin.Host) continue;
            var image = zip.GetEntry(Uri.UnescapeDataString(location.AbsolutePath).TrimStart('/'));
            if (image == null || image.Length > 16 * 1024 * 1024 || total + image.Length > 48 * 1024 * 1024) continue;
            try
            {
                using (var stream = image.Open())
                using (var copy = new MemoryStream())
                {
                    stream.CopyTo(copy);copy.Position = 0;
                    var frame = BitmapFrame.Create(copy, BitmapCreateOptions.DelayCreation, BitmapCacheOption.None);
                    if ((long)frame.PixelWidth * frame.PixelHeight > 50000000) continue;
                    copy.Position = 0;
                    var bitmap = new BitmapImage();
                    bitmap.BeginInit();bitmap.CacheOption = BitmapCacheOption.OnLoad;bitmap.StreamSource = copy;
                    if (frame.PixelWidth > 960) bitmap.DecodePixelWidth = 960;
                    bitmap.EndInit();bitmap.Freeze();
                    images[id] = bitmap;total += (int)image.Length;
                }
            }
            catch (FileFormatException) { }
            catch (NotSupportedException) { }
            catch (System.Runtime.InteropServices.COMException) { }
        }
    }

    internal FlowDocument View()
    {
        listCounts.Clear();
        var flow = new FlowDocument { FontFamily = new FontFamily("Times New Roman, Microsoft YaHei UI"), FontSize = 16,
            Foreground = new SolidColorBrush(Color.FromRgb(33, 43, 57)), ColumnWidth = double.PositiveInfinity,
            PagePadding = new Thickness(58, 44, 58, 60) };
        LoadBlocks(document.Root.Element(W + "body"), flow.Blocks);
        if (flow.Blocks.Count == 0) flow.Blocks.Add(new Paragraph());
        RecordFormats(flow.Blocks);
        return flow;
    }

    private void RecordFormats(BlockCollection blocks)
    {
        foreach (var block in blocks)
        {
            var paragraph = block as Paragraph;
            if (paragraph != null) formats[paragraph] = Signature(paragraph);
            var table = block as Table;
            if (table == null) continue;
            foreach (var group in table.RowGroups)
                foreach (var row in group.Rows)
                    foreach (var cell in row.Cells) RecordFormats(cell.Blocks);
        }
    }

    private void LoadBlocks(XElement source, BlockCollection view)
    {
        foreach (var element in source.Elements())
        {
            if (element.Name == W + "p") view.Add(LoadParagraph(element));
            else if (element.Name == W + "tbl") view.Add(LoadTable(element));
            else if (element.Name != W + "sectPr" && element.Name != W + "tcPr")
            {
                string label = element.Name == W+"sdt" ? ParagraphText(element) : "";
                var notice = new Paragraph(new InlineUIContainer(new TextBlock {
                    Text = label.Length == 0 ? "〔文档对象〕" : label, MaxWidth=510, TextWrapping=TextWrapping.Wrap,
                    Foreground = Brushes.SlateGray, ToolTip="文档对象 · 只读预览" }));
                notice.Tag = element;
                view.Add(notice);
            }
        }
    }

    private int? Number(XElement element, string name)
    {
        int value;
        return element != null && int.TryParse((string)element.Attribute(W + name), NumberStyles.Integer,
            CultureInfo.InvariantCulture, out value) ? (int?)value : null;
    }

    private bool IsOn(XElement element)
    {
        if (element == null) return false;
        string val = (string)element.Attribute(W + "val");
        return val != "0" && val != "false" && val != "off";
    }

    private XElement Style(XElement properties, string kind)
    {
        var name = properties == null ? null : properties.Element(W + kind);
        string id = name == null ? null : (string)name.Attribute(W + "val");
        XElement value;
        return id != null && styles.TryGetValue(id, out value) ? value : null;
    }

    private Paragraph LoadParagraph(XElement source)
    {
        var p = new Paragraph { Tag = source, Margin = new Thickness(0, 0, 0, 9) };
        var properties = source.Element(W + "pPr");
        var style = Style(properties, "pStyle");
        var styleProps = style == null ? null : style.Element(W + "pPr");
        var jc = (properties == null ? null : properties.Element(W + "jc")) ??
            (styleProps == null ? null : styleProps.Element(W + "jc"));
        if (jc != null)
        {
            var align = (string)jc.Attribute(W + "val");
            p.TextAlignment = align == "center" ? TextAlignment.Center : align == "right" || align == "end" ? TextAlignment.Right :
                align == "both" ? TextAlignment.Justify : TextAlignment.Left;
        }
        if (style != null) ApplyRun(p, style.Element(W + "rPr"));
        if (properties != null) ApplyRun(p, properties.Element(W + "rPr"));
        AddNumber(p, properties, styleProps);
        foreach (var item in source.Descendants().Where(node => node.Ancestors(W + "p").FirstOrDefault() == source))
        {
            if (item.Name == W+"footnoteReference" || item.Name == W+"endnoteReference" || item.Name == W+"commentReference")
                p.Inlines.Add(new InlineUIContainer(NoteMarker(item)));
            else if (item.Name.LocalName == "oMath")
            {
                string formula = MathText(item, 0);
                p.Inlines.Add(new InlineUIContainer(new TextBlock { Text = formula.Length == 0 ? "〔公式〕" : formula,
                    FontFamily = new FontFamily("Cambria Math"), FontSize = p.FontSize + 1, ToolTip = "数学公式 · 线性预览" }));
            }
            else if (item.Ancestors().Any(x => x.Name.LocalName == "oMath")) continue;
            else if (VisiblePart(item))
            {
                if (item.Name == W + "br" || item.Name == W + "cr") { p.Inlines.Add(new LineBreak());continue; }
                var run = new Run(Value(item));
                var original = item.Parent.Element(W + "rPr");
                var character = Style(original, "rStyle");
                if (character != null) ApplyRun(run, character.Element(W + "rPr"));
                ApplyRun(run, original);
                p.Inlines.Add(run);
            }
            else if (item.Name == W + "drawing" || item.Name == W + "object" || item.Name == W + "pict")
            {
                var imageRef = item.Descendants(Drawing + "blip").FirstOrDefault();
                var id = imageRef == null ? null : (string)imageRef.Attribute(R + "embed");
                ImageSource image;
                FrameworkElement display = id != null && images.TryGetValue(id, out image)
                    ? (FrameworkElement)ImageView(item, image)
                    : new TextBlock { Text = ObjectText(item), Foreground = Brushes.SlateGray };
                p.Inlines.Add(new InlineUIContainer(display));
            }
        }
        return p;
    }

    private Image ImageView(XElement drawing, ImageSource source)
    {
        var extent = drawing.Descendants(Frame + "extent").FirstOrDefault();
        long width;
        return new Image { Source = source, MaxWidth = 560, MaxHeight = 310, Stretch = Stretch.Uniform,
            StretchDirection = StretchDirection.DownOnly,
            Width = extent != null && long.TryParse((string)extent.Attribute("cx"), out width) && width > 0
                ? Math.Min(560, width / 9525.0) : double.NaN };
    }

    private void ApplyRun(TextElement view, XElement style)
    {
        if (style == null) return;
        if (style.Element(W + "b") != null) view.FontWeight = IsOn(style.Element(W + "b")) ? FontWeights.Bold : FontWeights.Normal;
        if (style.Element(W + "i") != null) view.FontStyle = IsOn(style.Element(W + "i")) ? FontStyles.Italic : FontStyles.Normal;
        int? size = Number(style.Element(W + "sz"), "val");
        if (size.HasValue && size.Value >= 8 && size.Value <= 300) view.FontSize = size.Value * 2.0 / 3;
        var fonts = style.Element(W + "rFonts");
        string name = fonts == null ? null : (string)fonts.Attribute(W + "ascii");
        if (!string.IsNullOrWhiteSpace(name)) view.FontFamily = new FontFamily(name + ", Microsoft YaHei UI");
        var color = style.Element(W + "color");
        int bgr;
        if (color != null && int.TryParse((string)color.Attribute(W + "val"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out bgr))
            view.Foreground = new SolidColorBrush(Color.FromRgb((byte)(bgr >> 16), (byte)(bgr >> 8), (byte)bgr));
        var inline = view as Inline;
        var underline = style.Element(W + "u");
        if (inline != null && underline != null && (string)underline.Attribute(W + "val") != "none")
            inline.TextDecorations = TextDecorations.Underline;
    }

    private Table LoadTable(XElement source)
    {
        var table = new Table { Tag = source, CellSpacing = 0, Margin = new Thickness(0, 2, 0, 12) };
        var rows = new TableRowGroup();
        table.RowGroups.Add(rows);
        foreach (var row in source.Elements(W + "tr"))
        {
            var view = new TableRow { Tag = row };
            rows.Rows.Add(view);
            foreach (var cell in row.Elements(W + "tc"))
            {
                var paper = new TableCell { Tag = cell, Padding = new Thickness(8, 6, 8, 4),
                    BorderThickness = new Thickness(.5), BorderBrush = Brushes.LightSlateGray };
                view.Cells.Add(paper);
                var props = cell.Element(W + "tcPr");
                int? span = props == null ? null : Number(props.Element(W + "gridSpan"), "val");
                if (span.HasValue && span.Value >= 1 && span.Value <= 64) paper.ColumnSpan = span.Value;
                LoadBlocks(cell, paper.Blocks);
            }
        }
        return table;
    }

    private bool VisiblePart(XElement item)
    {
        return item.Parent != null && item.Parent.Name == W + "r" && !item.Ancestors().Any(n => n.Name.LocalName == "oMath") &&
            (item.Name == W + "t" || item.Name == W + "tab" || item.Name == W + "br" || item.Name == W + "cr") &&
            !item.Ancestors().Any(node => node.Name == W + "del" || node.Name == W + "moveFrom");
    }

    private string Value(XElement item)
    {
        return item.Name == W + "tab" ? "\t" : item.Name == W + "br" || item.Name == W + "cr" ? "\n" : item.Value;
    }

    private string Text(InlineCollection inlines)
    {
        var result = new StringBuilder();
        foreach (var inline in inlines)
        {
            var run = inline as Run;
            var span = inline as Span;
            if (run != null) result.Append(run.Text);
            else if (span != null) result.Append(Text(span.Inlines));
            else if (inline is LineBreak) result.Append('\n');
        }
        return result.ToString().Replace("\r\n", "\n").Replace('\r', '\n');
    }

    private IEnumerable<XElement> TextElements(string value)
    {
        int start = 0;
        for (int i = 0; i < value.Length; i++)
        {
            if (value[i] != '\n' && value[i] != '\t') continue;
            if (i > start) yield return new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value.Substring(start, i - start));
            yield return new XElement(W + (value[i] == '\t' ? "tab" : "br"));
            start = i + 1;
        }
        if (start < value.Length) yield return new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value.Substring(start));
    }

    private void UpdateText(XElement paragraph, string value)
    {
        var parts = paragraph.Descendants().Where(item => item.Ancestors(W + "p").FirstOrDefault() == paragraph && VisiblePart(item)).ToArray();
        string old = string.Concat(parts.Select(Value));
        if (old == value) return;
        if (parts.Length == 0) { paragraph.Add(new XElement(W + "r", TextElements(value)));return; }
        int start = 0;
        while (start < old.Length && start < value.Length && old[start] == value[start]) start++;
        if (start > 0 && char.IsHighSurrogate(old[start - 1])) start--;
        int suffix = 0;
        while (suffix < old.Length - start && suffix < value.Length - start &&
            old[old.Length - 1 - suffix] == value[value.Length - 1 - suffix]) suffix++;
        if (suffix > 0 && char.IsLowSurrogate(old[old.Length - suffix])) suffix--;
        int stop = old.Length - suffix;
        string extra = value.Substring(start, value.Length - start - suffix);
        int cursor = 0;
        bool inserted = false;
        foreach (var part in parts)
        {
            string raw = Value(part);
            int next = cursor + raw.Length;
            bool anchor = !inserted && (start < next || (start == next && (start == stop || part == parts[parts.Length - 1])));
            if (anchor || (next > start && cursor < stop))
            {
                int prefix = Math.Max(0, Math.Min(raw.Length, start - cursor));
                int remain = Math.Max(prefix, Math.Min(raw.Length, stop - cursor));
                var nextText = raw.Substring(0, prefix) + (anchor ? extra : "") + raw.Substring(remain);
                if (nextText != raw) part.ReplaceWith(TextElements(nextText));
                if (anchor) inserted = true;
            }
            cursor = next;
        }
    }

    private IEnumerable<Inline> Leaves(InlineCollection collection)
    {
        foreach (var inline in collection)
        {
            var span = inline as Span;
            if (span != null)
            {
                foreach (var child in Leaves(span.Inlines)) yield return child;
            }
            else if (inline is LineBreak || inline is Run) yield return inline;
        }
    }

    private bool Underlined(Inline inline)
    {
        for (; inline != null; inline = inline.Parent as Inline)
            if (inline.TextDecorations != null && inline.TextDecorations.Any(item => item.Location == TextDecorationLocation.Underline)) return true;
        return false;
    }

    private string Signature(Paragraph paragraph)
    {
        return paragraph.TextAlignment + "|" + string.Join("|", Leaves(paragraph.Inlines).Select(inline =>
            string.Join("/", inline is Run ? ((Run)inline).Text.Length : 1, inline.FontFamily.Source, inline.FontSize,
                inline.FontWeight, inline.FontStyle, Underlined(inline))));
    }

    private XElement StyledRun(XElement original, Inline inline, string text)
    {
        var originalProps = original.Element(W + "rPr");
        var props = originalProps == null ? new XElement(W + "rPr") : new XElement(originalProps);
        string font = inline.FontFamily.Source.Split(',')[0];
        props.Elements(W + "rFonts").Remove();
        props.AddFirst(new XElement(W + "rFonts", new XAttribute(W + "ascii", font),
            new XAttribute(W + "hAnsi", font), new XAttribute(W + "eastAsia", font)));
        Action<string, string> set = (key, value) => {
            props.Elements(W + key).Remove();
            props.Add(new XElement(W + key, new XAttribute(W + "val", value)));
        };
        set("b", inline.FontWeight.ToOpenTypeWeight() >= 600 ? "1" : "0");
        set("i", inline.FontStyle == FontStyles.Normal ? "0" : "1");
        set("sz", Math.Round(inline.FontSize * 1.5).ToString(CultureInfo.InvariantCulture));
        set("u", Underlined(inline) ? "single" : "none");
        return new XElement(W + "r", original.Attributes(), props, TextElements(text));
    }

    private void FormatParagraph(XElement target, Paragraph paragraph)
    {
        var props = target.Element(W + "pPr");
        if (props == null) { props = new XElement(W + "pPr"); target.AddFirst(props); }
        string alignment = paragraph.TextAlignment == TextAlignment.Justify ? "both" : paragraph.TextAlignment.ToString().ToLowerInvariant();
        props.Elements(W + "jc").Remove();
        var jc = new XElement(W + "jc", new XAttribute(W + "val", alignment));
        var tail = props.Elements().FirstOrDefault(node => node.Name == W + "sectPr" || node.Name == W + "rPr");
        if (tail == null) props.Add(jc); else tail.AddBeforeSelf(jc);
        var leaves = Leaves(paragraph.Inlines).ToArray();
        int cursor = 0, used = 0;
        var runs = target.Descendants(W + "r").Where(run => run.Ancestors(W + "p").FirstOrDefault() == target &&
            run.Elements().Any(VisiblePart)).ToArray();
        foreach (var run in runs)
        {
            var replacement = new List<XElement>();
            foreach (var part in run.Elements().Where(node => node.Name != W + "rPr"))
            {
                if (!VisiblePart(part))
                {
                    replacement.Add(new XElement(W + "r", run.Attributes(), run.Element(W + "rPr"), part));
                    continue;
                }
                string raw = Value(part);
                int offset = 0;
                while (offset < raw.Length && cursor < leaves.Length)
                {
                    var inline = leaves[cursor];
                    int length = inline is Run ? ((Run)inline).Text.Length : 1;
                    int take = Math.Min(raw.Length - offset, length - used);
                    if (take > 0) replacement.Add(StyledRun(run, inline, raw.Substring(offset, take)));
                    used += take;
                    offset += take;
                    if (used == length) { cursor++; used = 0; }
                }
                if (offset != raw.Length) throw new InvalidDataException("段落格式无法保存。");
            }
            run.ReplaceWith(replacement);
        }
    }

    private bool ProtectedBlock(XElement block)
    {
        return block.Name != W + "p" || block.Descendants().Any(node => node.Name == W + "drawing" ||
            node.Name == W+"footnoteReference" || node.Name == W+"endnoteReference" || node.Name == W+"commentReference" ||
            node.Name.LocalName == "oMath" || node.Name == W + "sectPr" || node.Name == W + "object" || node.Name == W + "pict");
    }

    private IEnumerable<XElement> WriteBlocks(XElement original, BlockCollection blocks, List<Action> refresh)
    {
        var seen = new HashSet<XElement>();
        var children = original.Elements().Where(e => e.Name != W + "sectPr" && e.Name != W + "tcPr").ToArray();
        var output = new List<XElement>();
        foreach (var item in blocks)
        {
            var previous = item.Tag as XElement;
            bool known = previous != null && children.Contains(previous) && seen.Add(previous);
            XElement next;
            var paragraph = item as Paragraph;
            var table = item as Table;
            if (paragraph != null)
            {
                if (known && previous.Name != W + "p")
                {
                    if (Text(paragraph.Inlines).Length != 0) throw new InvalidDataException("请在文档对象前后添加新段落。");
                    next = new XElement(previous);
                }
                else
                {
                    var format = previous == null ? null : previous.Element(W + "pPr");
                    var copied = format == null || known ? null : new XElement(format);
                    if (copied != null) copied.Elements(W + "sectPr").Remove();
                    next = known ? new XElement(previous) : new XElement(W + "p", copied);
                    UpdateText(next, Text(paragraph.Inlines));
                    string signature = Signature(paragraph);
                    string prior;
                    if (!known || !formats.TryGetValue(paragraph, out prior) || prior != signature)
                        FormatParagraph(next, paragraph);
                    refresh.Add(delegate { formats[paragraph] = signature; });
                }
            }
            else if (table != null && known && previous.Name == W + "tbl")
                next = WriteTable(previous, table, refresh);
            else throw new InvalidDataException("此版本支持修改现有表格的文字。请保留原来的表格结构。");
            output.Add(next);
            refresh.Add(delegate { item.Tag = next; });
        }
        if (children.Any(child => ProtectedBlock(child) && !seen.Contains(child)))
            throw new InvalidDataException("请保留表格、图片和分节所在段落。");
        if (output.Count == 0) output.Add(new XElement(W + "p"));
        return output;
    }

    private XElement WriteTable(XElement original, Table table, List<Action> refresh)
    {
        var result = new XElement(original);
        var oldRows = original.Elements(W + "tr").ToArray();
        var newRows = result.Elements(W + "tr").ToArray();
        var rows = table.RowGroups.SelectMany(group => group.Rows).ToArray();
        if (rows.Length != oldRows.Length) throw new InvalidDataException("请保留原来的表格行。");
        for (int row = 0; row < rows.Length; row++)
        {
            var cells = rows[row].Cells.ToArray();
            var originals = oldRows[row].Elements(W + "tc").ToArray();
            var saved = newRows[row].Elements(W + "tc").ToArray();
            if (cells.Length != originals.Length || !ReferenceEquals(rows[row].Tag, oldRows[row]))
                throw new InvalidDataException("请保留原来的表格结构。");
            var currentRow = rows[row];var nextRow = newRows[row];
            refresh.Add(delegate { currentRow.Tag = nextRow; });
            for (int col = 0; col < cells.Length; col++)
            {
                var cell = cells[col];var updated = saved[col];var source = originals[col];
                if (!ReferenceEquals(cell.Tag, source)) throw new InvalidDataException("请保留原来的单元格。");
                var props = updated.Element(W + "tcPr");
                var content = WriteBlocks(source, cell.Blocks, refresh);
                updated.ReplaceNodes(props, content);
                refresh.Add(delegate { cell.Tag = updated; });
            }
        }
        return result;
    }

    internal void Save(FlowDocument view, string path)
    {
        if (PathName != null && PathName.EndsWith(".docm",StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("带宏文档仅供阅读。");
        var destination = System.IO.Path.GetFullPath(path);
        var latest = new XDocument(document);
        var body = document.Root.Element(W + "body");
        var output = latest.Root.Element(W + "body");
        var refresh = new List<Action>();
        var content = WriteBlocks(body, view.Blocks, refresh);
        var section = output.Element(W + "sectPr");
        output.ReplaceNodes(content, section);
        var temporary = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(destination), ".jianwen-" + Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                if (package != null) { stream.Write(package, 0, package.Length);stream.Position = 0; }
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
                {
                    if (package == null) AddPackageParts(zip);
                    var previous = zip.GetEntry(Part);
                    if (previous != null) previous.Delete();
                    using (var word = zip.CreateEntry(Part).Open()) latest.Save(word, SaveOptions.DisableFormatting);
                }
                stream.Flush(true);
            }
            byte[] archived = File.ReadAllBytes(temporary);
            if (File.Exists(destination)) File.Replace(temporary, destination, null);
            else File.Move(temporary, destination);
            package = archived;document = latest;PathName = destination;LastWrite = File.GetLastWriteTimeUtc(destination);
            foreach (var action in refresh) action();
        }
        finally
        {
            try { File.Delete(temporary); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    private static void AddPackageParts(ZipArchive zip)
    {
        AddPart(zip, "[Content_Types].xml",
            @"<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml""/><Override PartName=""/word/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml""/></Types>");
        AddPart(zip, "_rels/.rels",
            @"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/></Relationships>");
        AddPart(zip, "word/_rels/document.xml.rels",
            @"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>");
        AddPart(zip, "word/styles.xml",
            @"<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=""Times New Roman"" w:hAnsi=""Times New Roman"" w:eastAsia=""Microsoft YaHei""/><w:sz w:val=""24""/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=""120"" w:line=""264"" w:lineRule=""auto""/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>");
    }

    private static void AddPart(ZipArchive zip, string path, string xml)
    {
        using (var stream = zip.CreateEntry(path).Open())
        using (var writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(xml);
    }
}
