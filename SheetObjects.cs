using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml.Linq;

internal sealed partial class WorkbookReader
{
    internal bool HasObjects(int index)
    {
        if (!NeedsCopy) return false;
        try { return new SlideReader(archive).DrawingPath(paths[index]) != null; }
        catch (InvalidDataException) { return false; }
        catch (System.Xml.XmlException) { return false; }
    }

    internal FrameworkElement ObjectPanel(int index, int row, int col)
    {
        var renderer = new SlideReader(archive);
        var sheet = View(index,row,col);
        var data = new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        foreach (var cell in sheet.cells)
        {
            string key = CsvFile.Column(col+(int)cell[1]+1)+(row+(int)cell[0]+1);
            data[key] = (string)cell[4] ?? (string)cell[2];
        }
        return renderer.BuildGallery(paths[index],names[index],data);
    }

    internal void ShowObjects(Window owner,int index,int row,int col)
    {
        var panel = ObjectPanel(index,row,col);
        var dialog = new Window { Title=names[index]+"  ·  图片与图表",Owner=owner,
            WindowStartupLocation=WindowStartupLocation.CenterOwner, Width=Math.Min(790,SystemParameters.WorkArea.Width*.9),
            Height=Math.Min(570,SystemParameters.WorkArea.Height*.9),Background=Brushes.White,
            FontFamily=owner.FontFamily,Content=panel };
        dialog.ShowDialog();
    }
}

internal sealed partial class SlideReader
{
    // This renderer borrows the workbook archive only for the lifetime of the gallery.
    internal SlideReader(ZipArchive source) { zip=source; scale=1; }
    internal string DrawingPath(string sheet) { return Link(Links(sheet),"/drawing"); }

    private static int AnchorPosition(XElement anchor,string coordinate)
    {
        int n;
        return int.TryParse((string)Child(anchor,"from",coordinate),out n) ? n : int.MaxValue;
    }

    internal FrameworkElement BuildGallery(string sheet,string name,Dictionary<string,string> data)
    {
        string path=DrawingPath(sheet);
        var drawing=Part(path);
        var links=Links(path);
        var items=Children(drawing,"twoCellAnchor").Concat(Children(drawing,"oneCellAnchor"))
            .Concat(Children(drawing,"absoluteAnchor"))
            .OrderBy(x=>AnchorPosition(x,"row")).ThenBy(x=>AnchorPosition(x,"col")).ToArray();
        if (items.Length==0) return new TextBlock { Text="当前工作表没有可预览的对象。", Margin=new Thickness(24) };
        var panel=new DockPanel { Margin=new Thickness(18) };
        var select=new ComboBox { Padding=new Thickness(8), Margin=new Thickness(0,0,0,12) };
        DockPanel.SetDock(select,Dock.Top);
        panel.Children.Add(select);
        var hint=new TextBlock { Foreground=Brushes.SlateGray,Margin=new Thickness(0,10,0,0), TextWrapping=TextWrapping.Wrap };
        DockPanel.SetDock(hint,Dock.Bottom);
        panel.Children.Add(hint);
        var image=new Image { Stretch=Stretch.Uniform };
        panel.Children.Add(image);
        for (int i=0; i<items.Length; i++)
        {
            var from=Child(items[i],"from");
            int c,r;
            string address=int.TryParse((string)Child(from,"col"),out c) && c>=0 && c<16384 &&
                int.TryParse((string)Child(from,"row"),out r) && r>=0 && r<1048576 ? CsvFile.Column(c+1)+(r+1) : "浮动";
            string type=Child(items[i],"pic")!=null ? "图片" : items[i].Descendants().Any(x=>x.Name.LocalName=="chart") ? "图表" : "图形";
            select.Items.Add((i+1)+" / "+items.Length+"     "+type+"   ·   "+address);
        }
        select.SelectionChanged += delegate {
            image.Source=null;
            if (select.SelectedIndex<0) return;
            var item=items[select.SelectedIndex];
            hint.Text="此对象暂不支持预览，原始对象保留在工作簿中。";
            try
            {
                var blip=Child(item,"pic","blipFill","blip");
                if (blip != null)
                {
                    var embed=blip.Attributes().FirstOrDefault(a=>a.Name.LocalName=="embed");
                    var target=embed==null ? null : Link(links,embed.Value);
                    var entry=target==null ? null : zip.GetEntry(target);
                    if (entry==null || entry.Length>32*1024*1024) return;
                    using (var stream=new MemoryStream())
                    {
                        using (var source=entry.Open()) source.CopyTo(stream);
                        stream.Position=0;
                        var frame=BitmapFrame.Create(stream,BitmapCreateOptions.DelayCreation,BitmapCacheOption.None);
                        if ((long)frame.PixelWidth*frame.PixelHeight>50000000) return;
                        stream.Position=0;
                        var bmp=new BitmapImage();
                        bmp.BeginInit();
                        bmp.CacheOption=BitmapCacheOption.OnLoad;
                        if (frame.PixelWidth>1240 || frame.PixelHeight>1600)
                        {
                            if (frame.PixelWidth>frame.PixelHeight) bmp.DecodePixelWidth=1240;
                            else bmp.DecodePixelHeight=1600;
                        }
                        bmp.StreamSource=stream;
                        bmp.EndInit();
                        bmp.Freeze();
                        image.Source=bmp;
                    }
                    hint.Text="图片按原始比例预览。";
                    return;
                }
                var link=item.Descendants().FirstOrDefault(x=>x.Name.LocalName=="chart");
                if (link==null) return;
                var id=link.Attributes().FirstOrDefault(a=>a.Name.LocalName=="id");
                var chart=id==null ? null : Part(Link(links,id.Value));
                if (chart==null) return;
                AddChartData(chart,name,data);
                var preview=new DrawingGroup();
                using (var dc=preview.Open())
                {
                    var area=new Rect(0,0,680,380);
                    dc.DrawRectangle(Brushes.White,null,area);
                    Chart(dc,link,links,area);
                }
                image.Source=new DrawingImage(preview);
                hint.Text="图表使用文件缓存或当前页可见数据，缓存可能未更新。支持普通柱形图和折线图。";
            }
            catch (Exception error)
            {
                if (error is OutOfMemoryException) throw;
                hint.Text="此对象无法预览，其他对象仍可查看。";
            }
        };
        select.SelectedIndex=0;
        return panel;
    }

    private static void AddChartData(XElement chart,string sheet,Dictionary<string,string> data)
    {
        foreach (var reference in chart.Descendants().Where(n=>n.Name.LocalName=="numRef" || n.Name.LocalName=="strRef").ToArray())
        {
            if (reference.Descendants().Any(x=>x.Name.LocalName=="pt")) continue;
            string expr=(string)Child(reference,"f") ?? "";
            int split=expr.LastIndexOf('!');
            if (split<0 || !string.Equals(expr.Substring(0,split).Trim('\'').Replace("''","'"),sheet,StringComparison.OrdinalIgnoreCase)) continue;
            var m=Regex.Match(expr.Substring(split+1).Replace("$",""),@"^([A-Z]{1,3})([0-9]{1,7})(?::([A-Z]{1,3})([0-9]{1,7}))?$");
            if (!m.Success) continue;
            Func<string,int> column=s=>s.Aggregate(0,(a,b)=>a*26+b-'A'+1);
            int c=column(m.Groups[1].Value), r=int.Parse(m.Groups[2].Value);
            int endC=m.Groups[3].Success ? column(m.Groups[3].Value) : c;
            int endR=m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : r;
            if (endR-r>=200 || endC-c>=26 || endR<r || endC<c || (endR>r && endC>c)) continue;
            var ns=reference.Name.Namespace;
            bool numeric=reference.Name.LocalName=="numRef";
            var cache=new XElement(ns+(numeric ? "numCache" : "strCache"));
            int count=endR-r+endC-c+1;
            for (int i=0;i<count;i++)
            {
                string raw;
                double v;
                string key=CsvFile.Column(c+(endC>c ? i : 0))+(r+(endR>r ? i : 0));
                if (!data.TryGetValue(key,out raw) || (numeric && !double.TryParse(raw,NumberStyles.Float,CultureInfo.InvariantCulture,out v))) break;
                cache.Add(new XElement(ns+"pt",new XAttribute("idx",i),new XElement(ns+"v",raw)));
            }
            if (cache.Elements().Count()==count) reference.Add(cache);
        }
    }
}
