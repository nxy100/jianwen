extern alias PdfEngine;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using PdfSharp = PdfEngine::PdfSharp;
using PdfEngine::PdfSharp.Drawing;
using PdfEngine::PdfSharp.Pdf.IO;

internal sealed partial class PdfReader
{
    private sealed class Note
    {
        internal int Page;
        internal double X,Y;
        internal string Text,Family;
        internal FormattedText Format()
        {
            return new FormattedText(Text,CultureInfo.CurrentCulture,FlowDirection.LeftToRight,
                new Typeface(Family),12,new SolidColorBrush(Color.FromRgb(26,56,117)),1);
        }
    }

    private readonly List<Note> notes=new List<Note>();
    private static string FontFor(string value)
    {
        foreach(string name in new[]{"DengXian","SimHei","KaiTi","FangSong","Arial","Segoe UI"})
        {
            GlyphTypeface face;
            if(!new Typeface(name).TryGetGlyphTypeface(out face) ||
                !face.FontUri.LocalPath.EndsWith(".ttf",StringComparison.OrdinalIgnoreCase))continue;
            if(value.All(c=>face.CharacterToGlyphMap.ContainsKey(c)))return name;
        }
        throw new InvalidOperationException("没有可嵌入且覆盖这些字符的字体，请尝试其他文字。");
    }

    internal void Add(int page,double x,double y,string value)
    {
        if(document.IsPasswordProtected)throw new InvalidOperationException("已加密的 PDF 仅支持阅读。");
        if(string.IsNullOrWhiteSpace(value) || value.Length>4096 || value.Any(char.IsControl))
            throw new InvalidOperationException("请输入有效的单行文字。");
        var note=new Note{Page=page,X=x,Y=y,Text=value,Family=FontFor(value)};
        var text=note.Format();
        if(x<0 || y<0 || x+text.Width>Layout.sizes[page][0] || y+16>Layout.sizes[page][1])
            throw new InvalidOperationException("文字超出页面，请缩短内容或换个位置。");
        notes.Add(note);
    }

    internal int Undo(out bool more)
    {
        if(notes.Count==0)throw new InvalidOperationException("没有可撤销的文字。");
        int index=notes.Count-1, page=notes[index].Page;
        notes.RemoveAt(index);
        more=notes.Count!=0;
        return page;
    }

    internal ImageSource Preview(int index,double scale)
    {
        BitmapFrame frame;
        using(var buffer=new MemoryStream(Render(index,scale)))
        {
            frame=BitmapFrame.Create(buffer,BitmapCreateOptions.None,BitmapCacheOption.OnLoad);
            frame.Freeze();
        }
        if(!notes.Any(n=>n.Page==index))return frame;
        var drawing=new DrawingGroup();
        using(var dc=drawing.Open())
        {
            dc.DrawImage(frame,new Rect(0,0,Layout.sizes[index][0],Layout.sizes[index][1]));
            foreach(var note in notes.Where(n=>n.Page==index))
            {
                var text=note.Format();
                dc.DrawText(text,new Point(note.X,note.Y+12-text.Baseline));
            }
        }
        var result=new DrawingImage(drawing);
        result.Freeze();
        return result;
    }

    internal void Save(string path)
    {
        if(notes.Count==0) { CopyTo(path); return; }
        SaveWithText(path);
    }

    // Apply all edits to the original stream on each save, so repeated saves
    // do not duplicate text and undo never needs to rewrite the open document.
    private void SaveWithText(string path)
    {
        stream.Position=0;
        using(var doc=PdfSharp.Pdf.IO.PdfReader.Open(stream,PdfDocumentOpenMode.Modify))
        {
            if(doc.SecuritySettings.IsEncrypted || !doc.SecuritySettings.PermitModifyDocument)
                throw new InvalidOperationException("该 PDF 限制修改。");
            if(doc.PageCount!=Layout.sizes.Length)throw new InvalidDataException("PDF 页数已变化。");
            if(doc.Internals.GetAllObjects().OfType<PdfSharp.Pdf.PdfDictionary>().Any(d=>d.Elements.ContainsKey("/ByteRange")))
                throw new InvalidOperationException("为避免破坏数字签名，已取消对签名 PDF 的修改。");
            var brush=new XSolidBrush(XColor.FromArgb(26,56,117));
            var fonts=new Dictionary<string,XFont>();
            foreach(var group in notes.GroupBy(n=>n.Page))
            {
                var page=doc.Pages[group.Key];
                int rotation=(page.Rotate%360+360)%360;
                var media=page.MediaBox;
                var crop=page.CropBoxReadOnly;
                if(crop.Width<=0 || crop.Height<=0)crop=media;
                double l=Math.Max(crop.X1,media.X1),b=Math.Max(crop.Y1,media.Y1);
                double r=Math.Min(crop.X2,media.X2),t=Math.Min(crop.Y2,media.Y2);
                double w=Layout.sizes[group.Key][0],h=Layout.sizes[group.Key][1];
                if(rotation%90!=0 || Math.Abs(w-(rotation%180==0?r-l:t-b))>1 ||
                    Math.Abs(h-(rotation%180==0?t-b:r-l))>1)
                    throw new InvalidDataException("此 PDF 的页面尺寸与预览不一致，未写入文字。");
                page.Rotate=0;
                using(var graphics=XGraphics.FromPdfPage(page,XGraphicsPdfPageOptions.Append))
                {
                    double x=rotation==270 || rotation==180?r:l;
                    double y=rotation==180 || rotation==90?b:t;
                    graphics.TranslateTransform(x,media.Height-y);
                    graphics.RotateTransform(-rotation);
                    foreach(var note in group)
                    {
                        XFont font;
                        if(!fonts.TryGetValue(note.Family,out font))
                        {
                            font=new XFont(note.Family,12,XFontStyleEx.Regular,new XPdfFontOptions(PdfSharp.Pdf.PdfFontEncoding.Unicode));
                            fonts.Add(note.Family,font);
                        }
                        graphics.DrawString(note.Text,font,brush,note.X,note.Y+12,XStringFormats.BaseLineLeft);
                    }
                }
                page.Rotate=rotation;
            }
            doc.Save(path);
        }
    }
}
