using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

internal sealed partial class WorkbookReader : IDisposable
{
    private readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private readonly ZipArchive archive;
    private readonly string[] names, paths;
    private readonly List<string> strings = new List<string>();
    private readonly HashSet<int> dates = new HashSet<int>();
    private readonly bool macEpoch;
    private readonly byte[] Package;
    private readonly HashSet<int> textStyles = new HashSet<int>();
    private readonly HashSet<int> unlocked = new HashSet<int>();

    internal WorkbookReader(byte[] package)
    {
        Package = package;
        archive = new ZipArchive(new MemoryStream(package, false), ZipArchiveMode.Read);
        try
        {
            var relations = Load("xl/_rels/workbook.xml.rels").Root.Elements()
                .Where(link => ((string)link.Attribute("Type") ?? "").EndsWith("/worksheet", StringComparison.Ordinal))
                .ToDictionary(link => (string)link.Attribute("Id"), link => (string)link.Attribute("Target"));
            var book = Load("xl/workbook.xml");
            if (book.Root.Name.NamespaceName == "http://purl.oclc.org/ooxml/spreadsheetml/main")
            {
                Main = book.Root.Name.Namespace;
                Rel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
            }
            InspectWorkbook();
            var properties = book.Root.Element(Main + "workbookPr");
            macEpoch = properties != null && ((bool?)properties.Attribute("date1904") ?? false);
            var sheets = book.Descendants(Main + "sheet").Where(sheet =>
                ((string)sheet.Attribute("state") ?? "visible") == "visible" &&
                relations.ContainsKey((string)sheet.Attribute(Rel + "id"))).ToArray();
            if (sheets.Length == 0) throw new NotSupportedException("工作簿没有可显示的工作表。");
            names = sheets.Select(sheet => (string)sheet.Attribute("name")).ToArray();
            var origin = new Uri("https://workbook.invalid/xl/workbook.xml");
            paths = sheets.Select(sheet => Uri.UnescapeDataString(new Uri(origin,
                relations[(string)sheet.Attribute(Rel + "id")]).AbsolutePath.TrimStart('/'))).ToArray();
            if (archive.GetEntry("xl/styles.xml") != null)
            {
                var root = Load("xl/styles.xml").Root;
                foreach (var format in root.Descendants(Main+"numFmt"))
                {
                    string code = (string)format.Attribute("formatCode") ?? "";
                    if (code.Length <= 256) codes[(int)format.Attribute("numFmtId")] = code;
                }
                var customDates = new HashSet<int>(root.Descendants(Main + "numFmt")
                    .Where(format => Regex.IsMatch(Regex.Replace((string)format.Attribute("formatCode") ?? "",
                        "\"[^\"]*\"|\\\\.|\\[[^\\]]*\\]", ""), "[ymdhs]", RegexOptions.IgnoreCase))
                    .Select(format => (int)format.Attribute("numFmtId")));
                var styles = root.Element(Main + "cellXfs");
                int number = 0;
                if (styles != null)
                    foreach (var style in styles.Elements(Main + "xf"))
                    {
                        int format = (int?)style.Attribute("numFmtId") ?? 0;
                        string code;
                        if (codes.TryGetValue(format,out code)) formats[number] = code;
                        if ((format >= 27 && format <= 36) || (format >= 50 && format <= 58) || (format >= 14 && format <= 22) || (format >= 45 && format <= 47) || customDates.Contains(format))
                            dates.Add(number);
                        if (format == 49) textStyles.Add(number);
                        var protection = style.Element(Main + "protection");
                        if (protection != null && !((bool?)protection.Attribute("locked") ?? true)) unlocked.Add(number);
                        number++;
                    }
            }
        }
        catch { archive.Dispose(); throw; }
    }

    private XmlReader Read(string path)
    {
        var entry = archive.GetEntry(path);
        if (entry == null) throw new NotSupportedException();
        return XmlReader.Create(entry.Open(), new XmlReaderSettings {
            CloseInput = true, DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null,
            MaxCharactersInDocument = 256L * 1024 * 1024
        });
    }

    private XDocument Load(string path)
    {
        using (var reader = Read(path)) return XDocument.Load(reader);
    }

    private string PlainText(XElement element)
    {
        return string.Concat(element.Descendants(Main + "t").Where(node => node.Parent.Name != Main + "rPh")
            .Select(node => node.Value));
    }

    private void ReadStrings(int last)
    {
        if (last < strings.Count) return;
        using (var reader = Read("xl/sharedStrings.xml"))
        {
            int number = 0;
            while (reader.Read() && strings.Count <= last)
            {
                if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "si") continue;
                if (number++ < strings.Count) continue;
                using (var item = reader.ReadSubtree()) strings.Add(PlainText(XElement.Load(item)));
            }
        }
        if (strings.Count <= last) throw new NotSupportedException();
    }

    private static int Column(string address)
    {
        int result = 0;
        foreach (char letter in address)
        {
            if (letter < 'A' || letter > 'Z') break;
            result = result * 26 + letter - 'A' + 1;
        }
        if (result == 0) throw new NotSupportedException();
        return result;
    }

    internal Reply View(int index, int row, int col)
    {
        currentSheet=index;
        pageStyles.Clear();
        var cells = new List<object[]>();
        var shared = new List<object[]>();
        string extent = null;
        bool[] hiddenRows = new bool[200], hiddenColumns = new bool[26];
        using (var reader = Read(paths[index]))
        {
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element) continue;
                if (reader.LocalName == "dimension") extent = reader.GetAttribute("ref");
                if (reader.LocalName == "col" && IsHidden(reader))
                {
                    int min, max;
                    if (int.TryParse(reader.GetAttribute("min"),out min) && int.TryParse(reader.GetAttribute("max"),out max))
                        for (int i=Math.Max(min,col+1); i<=Math.Min(max,col+26); i++) hiddenColumns[i-col-1]=true;
                }
                if (reader.LocalName != "row") continue;
                int number;
                if (!int.TryParse(reader.GetAttribute("r"), out number)) throw new NotSupportedException();
                if (number > row + 200) break;
                if (number <= row) continue;
                if (IsHidden(reader)) { hiddenRows[number-row-1]=true; continue; }
                using (var subtree = reader.ReadSubtree())
                foreach (var field in XElement.Load(subtree).Elements(Main + "c"))
                {
                    int column = Column((string)field.Attribute("r") ?? "");
                    if (column <= col || column > col + 26 || hiddenColumns[column-col-1]) continue;
                    pageStyles[(number-1)*16384+column-1]=(int?)field.Attribute("s")??0;
                    var formula = field.Element(Main + "f");
                    string type = (string)field.Attribute("t") ?? "n";
                    string value = (string)field.Element(Main + "v");
                    if (formula != null)
                    {
                        value = formula.Value.Length > 0 ? "=" + formula.Value : value ?? "〔共享公式〕";
                    }
                    else if (type == "inlineStr") value = PlainText(field);
                    else if (value == null) continue;
                    else if (type == "b") value = value == "1" ? "True" : "False";
                    else if (type == "d") value = value.Replace('T', ' ');
                    string raw = type == "n" && formula == null ? value : null;
                    if (raw != null) value = FormatNumber((int?)field.Attribute("s") ?? 0,raw);
                    var cell = new object[] { number - row - 1, column - col - 1, value, SpecialFormula(formula), raw };
                    if (type == "s" && formula == null)
                    {
                        cell[2] = int.Parse(value, CultureInfo.InvariantCulture);
                        shared.Add(cell);
                    }
                    cells.Add(cell);
                }
            }
        }
        if (shared.Count > 0)
        {
            ReadStrings(shared.Max(cell => (int)cell[2]));
            foreach (var cell in shared) cell[2] = strings[(int)cell[2]];
        }
        return new Reply { names = names, columns = Enumerable.Range(col + 1, 26).Select(CsvFile.Column).ToArray(),
            hiddenRows = hiddenRows, hiddenColumns = hiddenColumns,
            cells = Overlay(index, row, col, cells).Where(c=>!hiddenRows[(int)c[0]] && !hiddenColumns[(int)c[1]]).ToArray(), extent = Expanded(index, extent) ?? "当前工作表" };
    }

    public void Dispose() { archive.Dispose(); }
}
