using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

internal sealed partial class WorkbookReader
{
    private sealed class SheetChanges
    {
        internal readonly SortedDictionary<int,SortedDictionary<int,string>> Rows =
            new SortedDictionary<int,SortedDictionary<int,string>>();
        internal readonly List<int[]> Excluded = new List<int[]>();
        internal bool Protected;
    }
    private readonly Dictionary<int,SheetChanges> changes = new Dictionary<int,SheetChanges>();
    private readonly Dictionary<int,int> pageStyles = new Dictionary<int,int>();
    private int currentSheet = -1;
    private static bool SpecialFormula(XElement f)
    {
        return f!=null && ((string)f.Attribute("t") ?? "normal")!="normal";
    }

    private static int[] Bounds(string range)
    {
        var ends=range.Replace("$","").Split(':');
        int[] result = new int[4];
        for (int i=0;i<2;i++)
        {
            string cell=ends[Math.Min(i,ends.Length-1)];
            int p=0;
            while(p<cell.Length && cell[p]>='A' && cell[p]<='Z')p++;
            result[i*2]=int.Parse(cell.Substring(p),CultureInfo.InvariantCulture);
            result[i*2+1]=Column(cell);
        }
        return result;
    }

    // Merged ranges and sheet protection can occur after sheetData.
    // Scan the XML once on first edit without loading the whole sheet into memory.
    private SheetChanges Rules(int index)
    {
        SheetChanges sheet;
        if(changes.TryGetValue(index,out sheet))return sheet;
        sheet=new SheetChanges();
        using(var r=Read(paths[index]))
        while(r.Read())
        {
            if(r.NodeType!=XmlNodeType.Element || r.NamespaceURI!=Main.NamespaceName) continue;
            if(r.LocalName=="sheetProtection")
                sheet.Protected=r.GetAttribute("sheet")=="1" || r.GetAttribute("sheet")=="true";
            else if(r.LocalName=="mergeCell" || (r.LocalName=="f" && r.GetAttribute("t")!=null))
            {
                string range=r.GetAttribute("ref");
                if(range==null)continue;
                int[] b=Bounds(range);
                if(r.LocalName=="mergeCell") b=new[]{b[0],b[1],b[2],b[3],1};
                sheet.Excluded.Add(b);
            }
        }
        changes.Add(index,sheet);
        return sheet;
    }

    internal string Change(int index,int row,int col,string value)
    {
        if(row<1 || row>1048576 || col<1 || col>16384)throw new InvalidDataException("单元格超出 Excel 范围。");
        if(value.Length>32767 || (value.StartsWith("=") && value.Length>8193))
            throw new InvalidDataException("内容或公式过长。");
        XmlConvert.VerifyXmlChars(value);
        var sheet=Rules(index);
        int style=0;
        if(index==currentSheet)pageStyles.TryGetValue((row-1)*16384+col-1,out style);
        if(sheet.Protected && !unlocked.Contains(style))
            throw new InvalidDataException("单元格受工作表保护。");
        foreach(var b in sheet.Excluded)
            if(row>=b[0] && col>=b[1] && row<=b[2] && col<=b[3] &&
                !(b.Length==5 && row==b[0] && col==b[1]))
                throw new InvalidDataException("不能直接修改合并区域的从属单元格、共享公式或数组公式。");
        SortedDictionary<int,string> fields;
        if(!sheet.Rows.TryGetValue(row,out fields))sheet.Rows[row]=fields=new SortedDictionary<int,string>();
        value=Normalize(style,value);
        fields[col]=value;
        return EditedDisplay(style,value);
    }

    private object[][] Overlay(int index,int top,int left,List<object[]> cells)
    {
        SheetChanges edits;
        if(!changes.TryGetValue(index,out edits))return cells.ToArray();
        var map=cells.ToDictionary(c=>(int)c[0]*26+(int)c[1]);
        foreach(var row in edits.Rows)
        {
            int y=row.Key-top-1;
            if(y<0 || y>=200)continue;
            foreach(var col in row.Value)
            {
                int x=col.Key-left-1;
                if(x<0 || x>=26)continue;
                int style;
                pageStyles.TryGetValue((row.Key-1)*16384+col.Key-1,out style);
                map[y*26+x]=new object[]{y,x,EditedDisplay(style,col.Value),false,col.Value};
            }
        }
        return map.Values.ToArray();
    }

    private string Expanded(int index,string dimension)
    {
        SheetChanges edits;
        if(!changes.TryGetValue(index,out edits) || edits.Rows.Count==0 || dimension==null)return dimension;
        var b=Bounds(dimension);
        foreach(var row in edits.Rows)
        {
            b[0]=Math.Min(b[0],row.Key);
            b[2]=Math.Max(b[2],row.Key);
            b[1]=Math.Min(b[1],row.Value.Keys.First());
            b[3]=Math.Max(b[3],row.Value.Keys.Last());
        }
        return CsvFile.Column(b[1])+b[0]+":"+CsvFile.Column(b[3])+b[2];
    }

    private void UpdateRow(XElement row,int number,SortedDictionary<int,string> edits)
    {
        var spans=row.Attribute("spans");
        if(spans!=null)spans.Remove();
        foreach(var pair in edits)
        {
            int column=pair.Key;
            string text=pair.Value;
            var next=row.Elements(Main+"c").FirstOrDefault(c=>Column((string)c.Attribute("r"))>=column);
            XElement field=next;
            if(next==null || Column((string)next.Attribute("r"))!=column)
            {
                field=new XElement(Main+"c",new XAttribute("r",CsvFile.Column(column)+number));
                var before=next ?? row.Element(Main+"extLst");
                if(before==null)row.Add(field);else before.AddBeforeSelf(field);
            }
            if(SpecialFormula(field.Element(Main+"f")))throw new InvalidDataException("不支持改写数组或共享公式。");
            field.Elements().Where(e=>e.Name==Main+"f" || e.Name==Main+"v" || e.Name==Main+"is").Remove();
            field.SetAttributeValue("t",null);
            if(text.Length==0)continue;
            bool forced=text.StartsWith("'");
            if(forced)text=text.Substring(1);
            bool asText=forced || textStyles.Contains((int?)field.Attribute("s")??0);
            if(!forced && text.StartsWith("=") && text.Length>1)
                field.AddFirst(new XElement(Main+"f",text.Substring(1)));
            else if(!asText && IsNumericInput(text))
                field.AddFirst(new XElement(Main+"v",text));
            else if(!asText && (text.Equals("TRUE",StringComparison.OrdinalIgnoreCase) ||
                text.Equals("FALSE",StringComparison.OrdinalIgnoreCase)))
            {
                field.SetAttributeValue("t","b");
                field.AddFirst(new XElement(Main+"v",text.Length==4?"1":"0"));
            }
            else
            {
                field.SetAttributeValue("t","inlineStr");
                field.AddFirst(new XElement(Main+"is",new XElement(Main+"t",
                    new XAttribute(XNamespace.Xml+"space","preserve"),text)));
            }
        }
    }

    private static void StartElement(XmlReader reader,XmlWriter writer)
    {
        writer.WriteStartElement(reader.Prefix,reader.LocalName,reader.NamespaceURI);
        writer.WriteAttributes(reader,true);
        reader.MoveToElement();
    }

    private void RewriteSheet(int index,Stream destination)
    {
        var edits=changes[index].Rows;
        var pending=new Queue<int>(edits.Keys);
        using(var r=Read(paths[index]))
        using(var w=XmlWriter.Create(destination,new XmlWriterSettings{Encoding=new UTF8Encoding(false)}))
        {
            r.MoveToContent();
            StartElement(r,w);
            r.Read();
            bool found=false;
            while(!r.EOF && r.NodeType!=XmlNodeType.EndElement)
            {
                if(r.NodeType==XmlNodeType.Element && r.IsStartElement("dimension",Main.NamespaceName))
                {
                    var dim=(XElement)XNode.ReadFrom(r);
                    dim.SetAttributeValue("ref",Expanded(index,(string)dim.Attribute("ref")));
                    dim.WriteTo(w);
                    continue;
                }
                if(r.NodeType!=XmlNodeType.Element || !r.IsStartElement("sheetData",Main.NamespaceName)) {w.WriteNode(r,true);continue;}
                found=true;
                bool empty=r.IsEmptyElement;
                StartElement(r,w);
                r.Read();
                while(true)
                {
                    bool finished=empty || r.NodeType==XmlNodeType.EndElement;
                    if(!finished && (r.NodeType!=XmlNodeType.Element || !r.IsStartElement("row",Main.NamespaceName)))
                    {
                        if(r.EOF)throw new EndOfStreamException();
                        w.WriteNode(r,true);continue;
                    }
                    int n=finished?int.MaxValue:int.Parse(r.GetAttribute("r"),CultureInfo.InvariantCulture);
                    while(pending.Count>0 && pending.Peek()<n)
                    {
                        int key=pending.Dequeue();
                        var inserted=new XElement(Main+"row",new XAttribute("r",key));
                        UpdateRow(inserted,key,edits[key]);
                        inserted.WriteTo(w);
                    }
                    if(finished)break;
                    if(pending.Count==0 || pending.Peek()!=n) { w.WriteNode(r,true); continue; }
                    pending.Dequeue();
                    var row=(XElement)XNode.ReadFrom(r);
                    UpdateRow(row,n,edits[n]);
                    row.WriteTo(w);
                }
                w.WriteEndElement();
                if(!empty)r.Read();
            }
            if(!found || pending.Count!=0)throw new InvalidDataException("工作表数据不完整。");
            w.WriteEndElement();
        }
    }

    internal void Save(string path)
    {
        if(!changes.Values.Any(sheet=>sheet.Rows.Count>0)){ File.WriteAllBytes(path,Package);return; }
        if(archive.Entries.Any(e=>e.FullName.StartsWith("_xmlsignatures/",StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException("为保留数字签名，已取消修改已签名工作簿。");
        using(var file=File.Open(path,FileMode.CreateNew,FileAccess.Write))
        using(var result=new ZipArchive(file,ZipArchiveMode.Create))
        foreach(var entry in archive.Entries)
        {
            var name=entry.FullName;
            if(name=="xl/calcChain.xml")continue;
            int index=Array.IndexOf(paths,name);
            using(var dest=result.CreateEntry(name,CompressionLevel.Fastest).Open())
            {
                if(index>=0 && changes.ContainsKey(index) && changes[index].Rows.Count>0) RewriteSheet(index,dest);
                else if(name=="xl/workbook.xml")
                {
                    var book=Load(name);
                    var calc=book.Root.Element(Main+"calcPr");
                    if(calc==null)
                    {
                        calc=new XElement(Main+"calcPr");
                        var after=book.Root.Elements().LastOrDefault(e=>new[]{"sheets","functionGroups","externalReferences","definedNames"}.Contains(e.Name.LocalName));
                        if(after==null)throw new InvalidDataException("工作簿布局无效。");
                        after.AddAfterSelf(calc);
                    }
                    calc.SetAttributeValue("fullCalcOnLoad","1");
                    calc.SetAttributeValue("forceFullCalc","1");
                    book.Save(dest,SaveOptions.DisableFormatting);
                }
                else if(archive.GetEntry("xl/calcChain.xml")!=null && (name=="[Content_Types].xml" || name=="xl/_rels/workbook.xml.rels"))
                {
                    var data=Load(name);
                    data.Root.Elements().Where(e=>(string)e.Attribute("PartName")=="/xl/calcChain.xml" ||
                        ((string)e.Attribute("Type")??"").EndsWith("/calcChain",StringComparison.Ordinal)).Remove();
                    data.Save(dest,SaveOptions.DisableFormatting);
                }
                else using(var source=entry.Open())source.CopyTo(dest);
            }
        }
    }
}
