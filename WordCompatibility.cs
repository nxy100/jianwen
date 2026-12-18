using System;
using System.Collections.Generic;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Xml.Linq;

internal sealed partial class WordFile
{
    internal string Header, Footer, Compatibility;
    internal bool NeedsCopy;
    private readonly Dictionary<string,string> annotations = new Dictionary<string,string>();
    private readonly Dictionary<int,XElement> lists = new Dictionary<int,XElement>();
    private readonly Dictionary<int,XElement> definitions = new Dictionary<int,XElement>();
    private readonly Dictionary<int,int?[]> listCounts = new Dictionary<int,int?[]>();

    private void LoadCompatibility(ZipArchive zip)
    {
        var notes = new List<string>();
        var tags = new HashSet<string>(document.Descendants().Select(n => n.Name.LocalName));
        if (tags.Contains("oMath")) notes.Add("数学公式按线性文本预览，复杂符号和上下标可能简化。");
        if (tags.Overlaps(new[]{"ins","del","moveFrom","moveTo"}))
            notes.Add("修订以正文预览，未展示完整修订记录。");
        if (tags.Overlaps(new[]{"fldChar","fldSimple","sdt"}))
            notes.Add("目录、域和内容控件只显示已有文字，不自动更新。");
        foreach (string kind in new[]{"footnote","endnote","comment"})
        {
            if (!tags.Contains(kind+"Reference")) continue;
            var part = Load(zip,"word/"+kind+"s.xml");
            if (part == null) continue;
            foreach (var note in part.Root.Elements(W+kind))
            {
                string author = (string)note.Attribute(W+"author");
                annotations[kind+"Reference"+(string)note.Attribute(W+"id")] =
                    (string.IsNullOrWhiteSpace(author) ? "" : author+"  ·  ") + ParagraphText(note);
            }
        }
        if (tags.Overlaps(new[]{"commentReference","footnoteReference","endnoteReference"}))
            notes.Add("鼠标悬停在脚注、尾注或批注标记上可查看已有文字。");
        if (tags.Overlaps(new[]{"object","pict","txbxContent","chart","relIds","anchor","altChunk","sdt","vMerge"}))
            notes.Add("浮动对象、文本框、嵌入内容或合并表格的布局可能简化。");
        if (document.Descendants(Drawing+"blip").Any(n => !images.ContainsKey((string)n.Attribute(R+"embed") ?? "")))
            notes.Add("存在无法预览的图片。");
        NeedsCopy = notes.Count > 0;
        var rels = Load(zip,"word/_rels/document.xml.rels");
        if (rels != null)
        {
            var headers = new List<string>();
            var footers = new List<string>();
            var refs = new HashSet<string>(document.Descendants().Where(e => e.Name == W+"headerReference" ||
                e.Name == W+"footerReference").Select(e => (string)e.Attribute(R+"id")));
            var origin = new Uri("https://docx.invalid/word/document.xml");
            foreach (var rel in rels.Root.Elements())
            {
                if (!refs.Contains((string)rel.Attribute("Id")) || (string)rel.Attribute("TargetMode") == "External") continue;
                Uri uri;
                if (!Uri.TryCreate(origin,(string)rel.Attribute("Target"),out uri) || uri.Host != origin.Host || uri.Scheme != origin.Scheme) continue;
                var part = Load(zip,Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/')));
                if (part == null) continue;
                string text = string.Join("  ·  ", part.Descendants(W+"p").Select(p =>
                    string.Concat(p.Descendants().Where(VisiblePart).Select(Value)).Trim()).Where(t => t.Length > 0));
                if (part.Descendants(W+"drawing").Any()) text += " 〔图片〕";
                if (text.Length > 0) (part.Root.Name == W+"hdr" ? headers : footers).Add(text);
            }
            Header = string.Join("  /  ",headers.Distinct());
            Footer = string.Join("  /  ",footers.Distinct());
            if (refs.Count > 0) notes.Add("页眉和页脚集中展示，页码和分节不随滚动更新。");
        }
        Compatibility = string.Join("\n",notes);
        var numbering = Load(zip,"word/numbering.xml");
        if (numbering == null) return;
        foreach (var n in numbering.Root.Elements(W+"abstractNum")) definitions[Number(n,"abstractNumId") ?? -1] = n;
        foreach (var n in numbering.Root.Elements(W+"num")) lists[Number(n,"numId") ?? -1] = n;
    }

    private string ParagraphText(XElement item)
    {
        return string.Join("\n",item.Descendants(W+"p").Select(p =>
            string.Concat(p.Descendants().Where(VisiblePart).Select(Value)).Trim()).Where(t => t.Length>0));
    }

    private TextBlock NoteMarker(XElement item)
    {
        string id = (string)item.Attribute(W+"id") ?? "";
        string label = item.Name == W+"footnoteReference" ? "脚注" : item.Name == W+"endnoteReference" ? "尾注" : "批注";
        string note;
        if (!annotations.TryGetValue(item.Name.LocalName+id,out note) || string.IsNullOrWhiteSpace(note))
            note = "此"+label+"暂时无法预览。";
        return new TextBlock { Text="〔"+label+"〕",FontSize=11,Foreground=Brushes.SteelBlue,
            ToolTip=new TextBlock { Text=note,MaxWidth=440,TextWrapping=TextWrapping.Wrap } };
    }

    private string ObjectText(XElement obj)
    {
        var text = string.Join(" ",obj.Descendants(W+"txbxContent").Select(x =>
            string.Concat(x.Descendants().Where(VisiblePart).Select(Value))));
        if (text.Length > 0) return text;
        return obj.Descendants().Any(x=>x.Name.LocalName=="chart") ? "〔图表〕" :
            obj.Name == W+"object" ? "〔嵌入对象〕" : "〔图片或图形〕";
    }

    private string MathText(XElement node, int depth)
    {
        if (node == null || depth > 48) return "";
        string kind = node.Name.LocalName;
        if (kind == "t") return node.Value;
        if (kind.EndsWith("Pr",StringComparison.Ordinal)) return "";
        Func<string,string> sub = name => MathText(node.Element(node.Name.Namespace + name), depth+1);
        switch (kind)
        {
            case "f": return "("+sub("num")+")/("+sub("den")+")";
            case "sSup": return sub("e")+"^("+sub("sup")+")";
            case "sSub": return sub("e")+"_("+sub("sub")+")";
            case "sSubSup": return sub("e")+"_("+sub("sub")+")^("+sub("sup")+")";
            case "rad": return sub("deg")+"√("+sub("e")+")";
            case "d": return "("+sub("e")+")";
            case "nary":
                var symbol = node.Descendants(node.Name.Namespace+"chr").FirstOrDefault();
                return (symbol == null ? "∫" : (string)symbol.Attribute(node.Name.Namespace+"val")) +
                    "_("+sub("sub")+")^("+sub("sup")+") "+sub("e");
            default: return string.Join(kind == "mr" ? ", " : kind == "m" ? " ; " : "",
                node.Elements().Select(e => MathText(e,depth+1)).Where(s => s.Length > 0));
        }
    }

    private static string ListValue(int n, string format)
    {
        if (n > 0 && (format == "upperLetter" || format == "lowerLetter"))
        {
            string letters = "";
            for (; n > 0; n /= 26) { n--; letters = (char)('A'+n%26) + letters; }
            return format == "upperLetter" ? letters : letters.ToLowerInvariant();
        }
        if (n > 0 && n < 4000 && (format == "upperRoman" || format == "lowerRoman"))
        {
            string roman = "";
            int[] values = {1000,900,500,400,100,90,50,40,10,9,5,4,1};
            string[] signs = {"M","CM","D","CD","C","XC","L","XL","X","IX","V","IV","I"};
            for (int i=0; i<values.Length; i++)
                while (n >= values[i]) { roman += signs[i]; n -= values[i]; }
            return format == "upperRoman" ? roman : roman.ToLowerInvariant();
        }
        return n.ToString(format == "decimalZero" ? "00" : "0");
    }

    private void AddNumber(Paragraph p, XElement props, XElement style)
    {
        var direct = props == null ? null : props.Element(W+"numPr");
        var inherited = style == null ? null : style.Element(W+"numPr");
        if (direct == null && inherited == null) return;
        Func<string,int> setting = key => (direct == null ? null : Number(direct.Element(W+key),"val")) ??
            (inherited == null ? null : Number(inherited.Element(W+key),"val")) ?? 0;
        int id = setting("numId"), level = setting("ilvl");
        XElement list, definition;
        if (id <= 0 || level < 0 || level > 8 || !lists.TryGetValue(id,out list) ||
            !definitions.TryGetValue(Number(list.Element(W+"abstractNumId"),"val") ?? -1,out definition)) return;
        int?[] counts;
        if (!listCounts.TryGetValue(id,out counts)) listCounts[id] = counts = new int?[9];
        string[] labels = new string[9];
        string prefix = "";
        for (int i=0; i<=level; i++)
        {
            var over = list.Elements(W+"lvlOverride").FirstOrDefault(e => Number(e,"ilvl")==i);
            var lvl = (over == null ? null : over.Element(W+"lvl")) ??
                definition.Elements(W+"lvl").FirstOrDefault(e => Number(e,"ilvl")==i);
            if (lvl == null) continue;
            int start = (over == null ? null : Number(over.Element(W+"startOverride"),"val")) ??
                Number(lvl.Element(W+"start"),"val") ?? 1;
            if (i == level) counts[i] = counts[i]+1 ?? start;
            string fmt = (string)lvl.Elements(W+"numFmt").Attributes(W+"val").FirstOrDefault();
            labels[i] = ListValue(counts[i] ?? start,fmt);
            if (i == level)
                prefix = fmt == "none" ? "" : fmt == "bullet" ? "•" :
                    (string)lvl.Elements(W+"lvlText").Attributes(W+"val").FirstOrDefault() ?? labels[i]+".";
        }
        Array.Clear(counts,level+1,8-level);
        prefix = Regex.Replace(prefix,@"%([1-9])",m => labels[m.Value[1]-'1'] ?? "");
        if (prefix.Length == 0) return;
        p.Margin = new Thickness(12+level*20,0,0,9);
        p.Inlines.Add(new InlineUIContainer(new TextBlock { Text=prefix, Margin=new Thickness(0,0,8,0) }));
    }
}
