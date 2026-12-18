using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml;
using System.Xml.Linq;

internal sealed partial class SlideReader : IDisposable
{
    internal readonly Reply Layout;
    private ZipArchive zip;
    private string[] slides;
    private double width, height, scale;
    private readonly Dictionary<string, Color> palette = new Dictionary<string, Color>();
    private readonly Dictionary<string, XElement> parts = new Dictionary<string, XElement>();
    private XElement layout, master, defaults, theme;
    private long expanded;

    internal SlideReader(string path)
    {
        try
        {
            if (path.EndsWith(".ppt", StringComparison.OrdinalIgnoreCase))
                ReadLegacy(path);
            else
            {
                var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                try { zip = new ZipArchive(stream, ZipArchiveMode.Read); }
                catch { stream.Dispose(); throw; }
                const string main = "ppt/presentation.xml";
                var doc = Part(main);
                var size = Child(doc, "sldSz");
                defaults = Child(doc, "defaultTextStyle");
                width = Num(size, "cx", 9144000) / 12700;
                height = Num(size, "cy", 6858000) / 12700;
                var links = Links(main);
                slides = Children(Child(doc, "sldIdLst"), "sldId").Select(s => {
                    var id = s.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None);
                    string target;
                    return id != null && links.TryGetValue(id.Value, out target) ? target : null;
                }).ToArray();
            }
            if (width < 1 || height < 1 || width > 10000 || height > 10000 || slides.Length < 1 ||
                slides.Length > 20000 || slides.Any(s => s == null))
                throw new InvalidDataException("幻灯片尺寸、顺序或页数无效。");
            Layout = new Reply {sizes = Enumerable.Repeat(new[]{width,height},slides.Length).ToArray()};
        }
        catch { Dispose(); throw; }
    }

    internal ImageSource Draw(int index, double zoom)
    {
        // Keep a vector drawing per visible page, not a deck of full-size bitmaps.
        scale = zoom * 1.6;
        var group = new DrawingGroup { ClipGeometry = new RectangleGeometry(new Rect(0, 0, width, height)) };
        using (var dc = group.Open())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0,0,width,height));
            if (zip == null) DrawLegacy(dc, index);
            else DrawOpenXml(dc, slides[index], index);
        }
        var image = new DrawingImage(group);
        image.Freeze();
        return image;
    }

    public void Dispose() { if (zip != null) zip.Dispose(); }

    private static IEnumerable<XElement> Children(XElement e, string name)
    {
        return e == null ? Enumerable.Empty<XElement>() : e.Elements().Where(x => x.Name.LocalName == name);
    }
    private static XElement Child(XElement e, params string[] names)
    {
        foreach (string name in names) e = Children(e, name).FirstOrDefault();
        return e;
    }
    private static string Attr(XElement e, string key, string fallback = "")
    {
        return e == null ? fallback : (string)e.Attribute(key) ?? fallback;
    }
    private static double Num(XElement e, string key, double fallback = 0)
    {
        double v;
        return double.TryParse(Attr(e,key), NumberStyles.Float, CultureInfo.InvariantCulture, out v)
            && Math.Abs(v) < 1e12 ? v : fallback;
    }
    private static bool On(XElement e, string key, bool fallback = false)
    {
        string val = Attr(e,key);
        return val == "" ? fallback : val == "1" || val == "true" || val == "on";
    }
    private XElement Part(string path)
    {
        if (string.IsNullOrEmpty(path)) return null;
        XElement found;
        if (parts.TryGetValue(path, out found)) return found;
        var entry = zip.GetEntry(path);
        if (entry == null) return null;
        if (entry.Length > 16777216 || (expanded += entry.Length) > 67108864)
            throw new InvalidDataException("幻灯片内容过大。");
        using (var source = entry.Open())
        using (var reader = XmlReader.Create(source, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 16777216 }))
            return parts[path] = XElement.Load(reader);
    }
    private Dictionary<string, string> Links(string path)
    {
        var result = new Dictionary<string, string>();
        if (string.IsNullOrEmpty(path)) return result;
        int p = path.LastIndexOf('/') + 1;
        var rel = Part(path.Substring(0,p) + "_rels/" + path.Substring(p) + ".rels");
        var origin = new Uri("https://slides.invalid/" + path);
        foreach (var link in Children(rel,"Relationship"))
        {
            Uri uri;
            if (Attr(link,"TargetMode") == "External" || !Uri.TryCreate(origin,Attr(link,"Target"),out uri)
                || uri.Scheme != origin.Scheme || uri.Host != origin.Host) continue;
            var part = Uri.UnescapeDataString(uri.AbsolutePath.TrimStart('/'));
            result[Attr(link,"Id")] = part;
            var type = Attr(link,"Type");
            result["/" + type.Substring(type.LastIndexOf('/')+1)] = part;
        }
        return result;
    }
    private static string Link(Dictionary<string,string> links, string id)
    {
        string target;
        return links.TryGetValue(id,out target) ? target : null;
    }
    private void DrawOpenXml(DrawingContext dc, string path, int index)
    {
        expanded = 0;
        parts.Clear();
        var slide = Part(path);
        if (slide == null) throw new InvalidDataException("幻灯片数据缺失。");
        var links = Links(path);
        string layoutPath = Link(links,"/slideLayout");
        var layoutLinks = Links(layoutPath);
        string masterPath = Link(layoutLinks,"/slideMaster");
        var masterLinks = Links(masterPath);
        master = Part(masterPath);
        layout = Part(layoutPath);
        theme = Child(Part(Link(masterLinks,"/theme")),"themeElements");
        palette.Clear();
        var scheme = Child(theme,"clrScheme");
        if (scheme != null)
            foreach (var item in scheme.Elements()) palette[item.Name.LocalName] = ColorOf(item, Colors.Black);
        var map = Child(slide,"clrMapOvr","overrideClrMapping") ??
            Child(layout,"clrMapOvr","overrideClrMapping") ?? Child(master,"clrMap");
        if (map != null) foreach (var a in map.Attributes())
        {
            Color c;
            if (palette.TryGetValue(a.Value, out c)) palette[a.Name.LocalName] = c;
        }
        foreach (var item in new[] {slide,layout,master})
        {
            var bg = Child(item,"cSld","bg");
            if (bg == null) continue;
            var prop = Child(bg,"bgPr");
            var area = new Rect(0,0,width,height);
            var source = item == slide ? links : item == layout ? layoutLinks : masterLinks;
            dc.DrawRectangle(Fill(prop, Child(bg,"bgRef"), Colors.White),null,area);
            PaintPicture(dc,Child(prop,"blipFill"),source,area);
            break;
        }
        if (On(slide,"showMasterSp",true) && On(layout,"showMasterSp",true))
            DrawTree(dc,Child(master,"cSld","spTree"),masterLinks,true,index,0);
        DrawTree(dc,Child(layout,"cSld","spTree"),layoutLinks,true,index,0);
        DrawTree(dc,Child(slide,"cSld","spTree"),links,false,index,0);
    }

    private Color ColorOf(XElement e, Color fallback)
    {
        if (e == null) return fallback;
        var spec = e.Elements().FirstOrDefault(x => x.Name.LocalName.EndsWith("Clr", StringComparison.Ordinal));
        if (spec == null) return fallback;
        var val = Attr(spec,"lastClr",Attr(spec,"val"));
        Color color;
        int rgb;
        if (spec.Name.LocalName == "schemeClr")
        {
            if (!palette.TryGetValue(val,out color)) color = val == "bg1" || val == "lt1" ? Colors.White : fallback;
        }
        else if (val.Length == 6 && int.TryParse(val,NumberStyles.HexNumber,CultureInfo.InvariantCulture,out rgb))
            color = Color.FromRgb((byte)(rgb>>16),(byte)(rgb>>8),(byte)rgb);
        else if (spec.Name.LocalName == "prstClr" && val.Length>0 && val.All(char.IsLetter))
        {
            try { color = (Color)ColorConverter.ConvertFromString(val); }
            catch (FormatException) { return fallback; }
        }
        else return fallback;
        foreach (var mod in spec.Elements())
        {
            double f = Math.Max(0,Math.Min(1,Num(mod,"val")/100000));
            double mul=1,off=0;
            switch (mod.Name.LocalName)
            {
                case "alpha": color.A=(byte)(255*f);continue;
                case "shade": case "lumMod": mul=f;break;
                case "tint": mul=f;off=1-f;break;
                case "lumOff": off=f;break;
                default: continue;
            }
            Func<byte,byte> channel = v => (byte)Math.Min(255,v*mul+255*off);
            color = Color.FromArgb(color.A,channel(color.R),channel(color.G),channel(color.B));
        }
        return color;
    }

    private Brush Fill(XElement prop, XElement reference, Color fallback)
    {
        if (Child(prop,"noFill") != null) return null;
        var gradient = Child(prop,"gradFill");
        if (gradient != null)
        {
            var stops = new GradientStopCollection();
            foreach (var stop in Children(Child(gradient,"gsLst"),"gs"))
                stops.Add(new GradientStop(ColorOf(stop,fallback),Num(stop,"pos")/100000));
            if (stops.Count > 0) return new LinearGradientBrush(stops,Num(Child(gradient,"lin"),"ang")/60000);
        }
        if (Attr(reference,"idx") != "0") fallback = ColorOf(reference,fallback);
        Color color = ColorOf(Child(prop,"solidFill"),fallback);
        return color.A == 0 ? null : new SolidColorBrush(color);
    }

    private void PaintPicture(DrawingContext dc, XElement fill, Dictionary<string,string> links, Rect area)
    {
        var blip = Child(fill,"blip");
        if (blip == null) return;
        var attr = blip.Attributes().FirstOrDefault(a=>a.Name.LocalName=="embed");
        var path = attr == null ? null : Link(links,attr.Value);
        var part = path == null ? null : zip.GetEntry(path);
        if (part == null || part.Length > 33554432 || (expanded += part.Length)>134217728) return;
        using (var data = new MemoryStream())
        {
            using (var source = part.Open()) source.CopyTo(data);
            DrawPicture(dc,data,area,Child(fill,"srcRect"));
        }
    }

    private void DrawPicture(DrawingContext dc, MemoryStream data, Rect area, XElement crop)
    {
        try
        {
            data.Position = 0;
            var decoder = BitmapDecoder.Create(data,BitmapCreateOptions.DelayCreation,BitmapCacheOption.None);
            var frame = decoder.Frames[0];
            double w = frame.PixelWidth, h = frame.PixelHeight;
            if (w < 1 || h < 1 || w*h > 80000000) return;
            double factor = Math.Min(1,Math.Min(3600/Math.Max(w,h),Math.Max(area.Width*scale/w,area.Height*scale/h)));
            data.Position = 0;
            var image = new BitmapImage();
            image.BeginInit();
            image.CacheOption=BitmapCacheOption.OnLoad;
            image.StreamSource=data;
            image.DecodePixelWidth=Math.Max(1,(int)Math.Ceiling(w*factor));
            image.EndInit();
            image.Freeze();
            double left=Num(crop,"l")/100000,top=Num(crop,"t")/100000;
            double cw=1-left-Num(crop,"r")/100000,ch=1-top-Num(crop,"b")/100000;
            if(cw<0.001 || ch<0.001) return;
            dc.PushClip(new RectangleGeometry(area));
            dc.DrawImage(image,new Rect(area.X-left*area.Width/cw,area.Y-top*area.Height/ch,area.Width/cw,area.Height/ch));
            dc.Pop();
        }
        catch (Exception ex)
        {
            if (!(ex is NotSupportedException || ex is IOException || ex is ArgumentException ||
                ex is FormatException || ex is System.Runtime.InteropServices.COMException)) throw;
            dc.DrawRectangle(Brushes.WhiteSmoke,new Pen(Brushes.LightGray,1),area);
            if (area.Width>60 && area.Height>20) Label(dc,"图片格式不支持",area,10,Brushes.DimGray,true,false);
        }
    }
}
