using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Xml.Linq;

internal sealed partial class SlideReader
{
    private const double Emu = 12700;
    private static XElement Placeholder(XElement shape)
    {
        return shape == null ? null : Child(shape.Elements().FirstOrDefault(),"nvPr","ph");
    }
    private static XElement Template(XElement root, XElement ph, bool byIndex)
    {
        if (ph == null) return null;
        string type = Attr(ph,"type","obj");
        if (type == "ctrTitle") type = "title";
        if (type == "obj" || type == "subTitle") type = "body";
        return Children(Child(root,"cSld","spTree"),"sp").FirstOrDefault(s => {
            var test = Placeholder(s);
            return test != null && (byIndex ? Attr(test,"idx","0")==Attr(ph,"idx","0") : Attr(test,"type")==type);
        });
    }
    private static Rect Box(XElement x)
    {
        var off = Child(x,"off");
        var ext = Child(x,"ext");
        return new Rect(Num(off,"x")/Emu,Num(off,"y")/Emu,
            Math.Max(0,Num(ext,"cx")/Emu),Math.Max(0,Num(ext,"cy")/Emu));
    }

    private void DrawTree(DrawingContext dc, XElement tree, Dictionary<string,string> links,
        bool background, int index, int depth)
    {
        if (tree == null || depth > 24) return;
        foreach (var shape in tree.Elements())
        {
            string name=shape.Name.LocalName;
            if (name=="AlternateContent")
            {
                DrawTree(dc,Child(shape,"Fallback") ?? Child(shape,"Choice"),links,background,index,depth+1);
                continue;
            }
            if (name!="grpSp" && name!="sp" && name!="cxnSp" && name!="pic" && name!="graphicFrame") continue;
            var ph=Placeholder(shape);
            if ((background && ph!=null) || On(Child(shape.Elements().FirstOrDefault(),"cNvPr"),"hidden")) continue;
            var slot=Template(layout,ph,true);
            var parent=Template(master,Placeholder(slot) ?? ph,false);
            var prop=Child(shape,name=="grpSp"?"grpSpPr":"spPr");
            var x=Child(prop,"xfrm") ?? Child(shape,"xfrm") ?? Child(slot,"spPr","xfrm") ?? Child(parent,"spPr","xfrm");
            if (x == null) continue;
            var area=Box(x);
            var center=new Point(area.X+area.Width/2,area.Y+area.Height/2);
            dc.PushTransform(new RotateTransform(Num(x,"rot")/60000,center.X,center.Y));
            dc.PushTransform(new ScaleTransform(On(x,"flipH")?-1:1,On(x,"flipV")?-1:1,center.X,center.Y));
            if (name=="grpSp")
            {
                var child=Box(new XElement("xfrm",
                    new XElement("off",Child(x,"chOff")==null?null:Child(x,"chOff").Attributes()),
                    new XElement("ext",Child(x,"chExt")==null?null:Child(x,"chExt").Attributes())));
                double sx=child.Width>0?area.Width/child.Width:1,sy=child.Height>0?area.Height/child.Height:1;
                dc.PushTransform(new MatrixTransform(sx,0,0,sy,area.X-child.X*sx,area.Y-child.Y*sy));
                DrawTree(dc,shape,links,background,index,depth+1);
                dc.Pop();
            }
            else if (name=="graphicFrame")
            {
                var data=Child(shape,"graphic","graphicData");
                if (Child(data,"tbl")!=null) Table(dc,Child(data,"tbl"),area,index);
                else if (Child(data,"chart")!=null) Chart(dc,Child(data,"chart"),links,area);
                else Label(dc,"此图形暂不支持预览",area,12,Brushes.Gray,true,false);
            }
            else
            {
                var style=Child(shape,"style");
                var fill=Fill(prop,Child(style,"fillRef"),Colors.Transparent);
                var line=Child(prop,"ln");
                var reference=Child(style,"lnRef");
                Brush stroke=Fill(line,reference,(name=="cxnSp" || line!=null)?Colors.Black:Colors.Transparent);
                Pen pen=stroke==null?null:new Pen(stroke,Math.Max(.25,Num(line,"w",12700)/Emu));
                if (pen!=null && Child(line,"prstDash")!=null && Attr(Child(line,"prstDash"),"val")!="solid")
                    pen.DashStyle=DashStyles.Dash;
                var path=Child(prop,"custGeom","pathLst");
                if(path!=null) Custom(dc,path,area,fill,pen);
                else Shape(dc,Attr(Child(prop,"prstGeom"),"prst",name=="cxnSp"?"line":"rect"),area,fill,pen);
                PaintPicture(dc,Child(shape,"blipFill") ?? Child(prop,"blipFill"),links,area);
                var text=Child(shape,"txBody");
                if(text!=null)
                {
                    var type=Attr(ph,"type",ph==null?"":"obj");
                    Color color=ColorOf(Child(style,"fontRef"),Colors.Black);
                    Text(dc,text,area,type,Child(slot,"txBody"),color,index);
                }
            }
            dc.Pop();dc.Pop();
        }
    }

    private static void Shape(DrawingContext dc,string kind,Rect box,Brush fill,Pen pen)
    {
        if (fill==null && pen==null) return;
        var mid=new Point(box.X+box.Width/2,box.Y+box.Height/2);
        if (kind=="ellipse") { dc.DrawEllipse(fill,pen,mid,box.Width/2,box.Height/2); return; }
        if (kind=="line" || kind=="straightConnector1") { dc.DrawLine(pen,box.TopLeft,box.BottomRight);return; }
        if (kind.StartsWith("bentConnector") || kind.StartsWith("curvedConnector"))
        {
            var a=new Point(mid.X,box.Top);var b=new Point(mid.X,box.Bottom);
            dc.DrawLine(pen,box.TopLeft,a);dc.DrawLine(pen,a,b);dc.DrawLine(pen,b,box.BottomRight);return;
        }
        double[] points=null;
        switch (kind)
        {
            case "triangle": points=new[]{.5,0,1,1,0,1};break;
            case "rtTriangle":points=new[]{0d,0,1,1,0,1};break;
            case "diamond":points=new[]{.5,0,1,.5,.5,1,0,.5};break;
            case "chevron":points=new[]{0d,0,.7,0,1,.5,.7,1,0,1,.3,.5};break;
            case "hexagon":points=new[]{.2,0,.8,0,1,.5,.8,1,.2,1,0,.5};break;
            case "parallelogram":points=new[]{.2,0,1,0,.8,1,0,1};break;
            case "rightArrow": case "leftArrow": case "downArrow": case "upArrow":
                points=new[]{0,.25,.6,.25,.6,0,1,.5,.6,1,.6,.75,0,.75};
                for (int i=0;i<points.Length;i+=2)
                {
                    if (kind=="leftArrow" || kind=="upArrow") points[i]=1-points[i];
                    if (kind=="upArrow" || kind=="downArrow")
                    { double t=points[i];points[i]=points[i+1];points[i+1]=t; }
                }
                break;
        }
        if (points==null)
        {
            double r=kind=="roundRect"?Math.Min(box.Width,box.Height)/6:0;
            dc.DrawRoundedRectangle(fill,pen,box,r,r);return;
        }
        var geom=new StreamGeometry();
        using(var c=geom.Open())
        {
            for(int i=0;i<points.Length;i+=2)
            {
                var pt=new Point(box.Left+box.Width*points[i],box.Top+box.Height*points[i+1]);
                if(i==0)c.BeginFigure(pt,true,true);else c.LineTo(pt,true,false);
            }
        }
        dc.DrawGeometry(fill,pen,geom);
    }

    private static void Custom(DrawingContext dc,XElement list,Rect box,Brush fill,Pen pen)
    {
        foreach(var path in Children(list,"path"))
        {
            double sx=box.Width/Math.Max(1,Num(path,"w",box.Width*Emu));
            double sy=box.Height/Math.Max(1,Num(path,"h",box.Height*Emu));
            var geometry=new PathGeometry();
            PathFigure fig=null;
            foreach(var op in path.Elements())
            {
                var p=Children(op,"pt").Select(a=>new Point(box.X+Num(a,"x")*sx,box.Y+Num(a,"y")*sy)).ToArray();
                if(op.Name.LocalName=="moveTo" && p.Length==1)
                {
                    fig=new PathFigure{StartPoint=p[0]};geometry.Figures.Add(fig);
                }
                else if(fig!=null)
                {
                    if(op.Name.LocalName=="close") fig.IsClosed=true;
                    else if(p.Length==1) fig.Segments.Add(new LineSegment(p[0],true));
                    else if(p.Length==2) fig.Segments.Add(new QuadraticBezierSegment(p[0],p[1],true));
                    else if(p.Length==3) fig.Segments.Add(new BezierSegment(p[0],p[1],p[2],true));
                }
            }
            dc.DrawGeometry(Attr(path,"fill")=="none"?null:fill,On(path,"stroke",true)?pen:null,geometry);
        }
    }

    private static FormattedText Format(string value,double size,Brush color,bool bold)
    {
        return new FormattedText(value,CultureInfo.CurrentCulture,FlowDirection.LeftToRight,
            new Typeface(new FontFamily("Calibri, Microsoft YaHei UI, Arial"),FontStyles.Normal,
                bold?FontWeights.Bold:FontWeights.Normal,FontStretches.Normal),size,color,1.0);
    }
    private static void Label(DrawingContext dc,string value,Rect box,double size,Brush color,bool center,bool bold)
    {
        if (string.IsNullOrEmpty(value) || box.Width<=1 || box.Height<=1) return;
        var ft=Format(value,size,color,bold);
        ft.MaxTextWidth=box.Width;
        ft.TextAlignment=center?TextAlignment.Center:TextAlignment.Left;
        if(ft.Height>box.Height) ft.SetFontSize(Math.Max(5,size*Math.Max(.45,box.Height/ft.Height)));
        dc.DrawText(ft,new Point(box.X,box.Y+Math.Max(0,(box.Height-ft.Height)/2)));
    }

    private void Text(DrawingContext dc,XElement body,Rect area,string kind,XElement template,Color color,int index)
    {
        var properties=Child(body,"bodyPr");
        bool title=kind=="title" || kind=="ctrTitle",cell=kind=="cell";
        var style=Child(master,"txStyles",title?"titleStyle":kind=="obj"||kind=="body"?"bodyStyle":"otherStyle");
        double left=Num(properties,"lIns",cell?45720:91440)/Emu,top=Num(properties,"tIns",45720)/Emu;
        double w=Math.Max(2,area.Width-left-Num(properties,"rIns",left*Emu)/Emu);
        double h=Math.Max(2,area.Height-top-Num(properties,"bIns",45720)/Emu);
        var lines=new List<Tuple<FormattedText,double,double>>();
        double total=0;
        foreach(var paragraph in Children(body,"p"))
        {
            var prop=Child(paragraph,"pPr");
            string level="lvl"+(Math.Min(8,Math.Max(0,(int)Num(prop,"lvl")))+1)+"pPr";
            var styles=new[]{prop,Child(body,"lstStyle",level),Child(template,"lstStyle",level),Child(style,level),Child(defaults,level)};
            var baseRun=styles.Select(s=>Child(s,"defRPr")).FirstOrDefault(s=>s!=null);
            var defaultSize=styles.Select(s=>Num(Child(s,"defRPr"),"sz")).FirstOrDefault(n=>n>0);
            double size=defaultSize>0?Math.Min(300,defaultSize/100):title?36:18;
            if(cell) size=18;
            double factor=Math.Max(.1,Math.Min(1,Num(Child(properties,"normAutofit"),"fontScale",100000)/100000));
            size=Math.Max(1,size*factor);
            string align=styles.Select(s=>Attr(s,"algn")).FirstOrDefault(v=>v!="");
            var builder=new StringBuilder();
            var spans=new List<Tuple<int,int,XElement>>();
            var bullet=styles.Select(s=>Child(s,"buNone")??Child(s,"buChar")??Child(s,"buAutoNum")).FirstOrDefault(x=>x!=null);
            if(bullet!=null && bullet.Name.LocalName!="buNone" && !cell)
                builder.Append(bullet.Name.LocalName=="buAutoNum"?(lines.Count+1)+". ":Attr(bullet,"char","•")+" ");
            foreach(var run in paragraph.Elements())
            {
                if (run.Name.LocalName=="br") {builder.Append('\n');continue;}
                var value=Child(run,"t");
                if(value==null) continue;
                int pos=builder.Length;
                builder.Append(Attr(run,"type")=="slidenum"?(index+1).ToString():value.Value);
                if(builder.Length>pos) spans.Add(Tuple.Create(pos,builder.Length-pos,Child(run,"rPr")));
            }
            if(builder.Length==0) {total+=size;continue;}
            if(builder.Length>200000) throw new InvalidOperationException("文本框过大。");
            var ink=cell || kind=="" ? color : ColorOf(Child(baseRun,"solidFill"),color);
            var ft=Format(builder.ToString(),size,new SolidColorBrush(ink),On(baseRun,"b"));
            double indent=Math.Max(0,Num(prop,"marL")/Emu);
            ft.MaxTextWidth=Math.Max(2,w-indent);
            ft.TextAlignment=align=="ctr" || (align==null && kind=="ctrTitle") ? TextAlignment.Center :
                align=="r"?TextAlignment.Right:TextAlignment.Left;
            foreach(var span in spans)
            {
                var r=span.Item3;
                int i=span.Item1,len=span.Item2;
                if (r==null) continue;
                if (Num(r,"sz")>0) ft.SetFontSize(Math.Min(300,Math.Max(1,Num(r,"sz")/100*factor)),i,len);
                if (r.Attribute("b")!=null) ft.SetFontWeight(On(r,"b")?FontWeights.Bold:FontWeights.Normal,i,len);
                if (On(r,"i")) ft.SetFontStyle(FontStyles.Italic,i,len);
                if (Attr(r,"u","none")!="none" || Child(r,"hlinkClick")!=null) ft.SetTextDecorations(TextDecorations.Underline,i,len);
                var fill=Child(r,"solidFill");
                if (fill!=null) ft.SetForegroundBrush(new SolidColorBrush(ColorOf(fill,color)),i,len);
                else if (Child(r,"hlinkClick")!=null) ft.SetForegroundBrush(Brushes.RoyalBlue,i,len);
                string face=Attr(Child(r,"latin"),"typeface");
                if(face.Length>0 && face.Length<100 && !face.StartsWith("+") && face.IndexOfAny(new[]{'/','\\',':','#'})<0)
                    ft.SetFontFamily(new FontFamily(face+", Microsoft YaHei UI"),i,len);
            }
            total+=Num(Child(prop,"spcBef","spcPts"),"val")/100;
            lines.Add(Tuple.Create(ft,indent,total));
            total+=ft.Height+Num(Child(prop,"spcAft","spcPts"),"val")/100;
        }
        string anchor=Attr(properties,"anchor",Attr(Child(template,"bodyPr"),"anchor",title||cell?"ctr":"t"));
        double shrink=total>h*1.12 && (cell || title || lines.Count>1 || Child(properties,"normAutofit")!=null)
            ? Math.Max(.35,h/total):1;
        double offset=Math.Max(0,h-total*shrink)*(anchor=="ctr"?.5:anchor=="b"?1:0);
        dc.PushTransform(new TranslateTransform(area.X+left+(w-w*shrink)*(cell?0:.5),area.Y+top+offset));
        dc.PushTransform(new ScaleTransform(shrink,shrink));
        foreach(var line in lines) dc.DrawText(line.Item1,new Point(line.Item2,line.Item3));
        dc.Pop();dc.Pop();
    }

    private void Table(DrawingContext dc,XElement table,Rect area,int page)
    {
        var widths=Children(Child(table,"tblGrid"),"gridCol").Select(c=>Num(c,"w")/Emu).ToArray();
        var rows=Children(table,"tr").ToArray();
        if (rows.Length==0 || widths.Length==0) return;
        var heights=rows.Select(r=>Math.Max(1,Num(r,"h")/Emu)).ToArray();
        bool header=On(Child(table,"tblPr"),"firstRow");
        Color accent;
        if(!palette.TryGetValue("accent1",out accent))accent=Colors.SteelBlue;
        double y=area.Y;
        for (int i=0;i<rows.Length;i++)
        {
            double x=area.X;
            int j=0;
            foreach(var cell in Children(rows[i],"tc"))
            {
                if(j>=widths.Length) break;
                if(!On(cell,"hMerge") && !On(cell,"vMerge"))
                {
                    var rect=new Rect(x,y,widths.Skip(j).Take((int)Num(cell,"gridSpan",1)).Sum(),
                        heights.Skip(i).Take((int)Num(cell,"rowSpan",1)).Sum());
                    var color=i==0 && header?accent:i%2==1?Color.FromArgb(52,accent.R,accent.G,accent.B):Colors.WhiteSmoke;
                    dc.DrawRectangle(Fill(Child(cell,"tcPr"),null,color),new Pen(Brushes.White,.9),rect);
                    Text(dc,Child(cell,"txBody"),rect,"cell",null,i==0&&header?Colors.White:Colors.Black,page);
                }
                x+=widths[j++];
            }
            y+=heights[i];
        }
    }

    private static string[] Cached(XElement e)
    {
        if(e==null)return new string[0];
        return e.Descendants().Where(x=>x.Name.LocalName=="pt").OrderBy(x=>Num(x,"idx"))
            .Select(x=>(string)Child(x,"v")??"").ToArray();
    }
    private void Chart(DrawingContext dc,XElement link,Dictionary<string,string> links,Rect area)
    {
        var id=link.Attributes().FirstOrDefault(a=>a.Name.LocalName=="id");
        var chart=id==null?null:Child(Part(Link(links,id.Value)),"chart");
        var graph=Child(chart,"plotArea");
        var kind=graph==null?null:graph.Elements().FirstOrDefault(x=>x.Name.LocalName.EndsWith("Chart"));
        var series=Children(kind,"ser").ToArray();
        var values=series.Select(s=>Cached(Child(s,"val")).Select(raw=>{
            double v;
            return double.TryParse(raw,NumberStyles.Float,CultureInfo.InvariantCulture,out v) && Math.Abs(v)<1e100?v:0;
        }).ToArray()).ToArray();
        var flat=values.SelectMany(s=>s).ToArray();
        if(flat.Length==0 || (kind.Name.LocalName!="barChart" && kind.Name.LocalName!="lineChart"))
        {
            Label(dc,"此图表暂不支持预览",area,12,Brushes.Gray,true,false);return;
        }
        var title=Child(chart,"title");
        if(title!=null)Label(dc,string.Concat(title.Descendants().Where(t=>t.Name.LocalName=="t").Select(t=>t.Value)),
            new Rect(area.Left,area.Top,area.Width,24),15,Brushes.Black,true,true);
        double low=Math.Min(0,flat.Min()),high=Math.Max(0,flat.Max()),span=high-low;
        if(span==0){high=1;span=1;}
        int count=values.Max(s=>s.Length);
        double axis=Math.Min(area.Width*.16,44);
        double left=area.Left+axis;
        double dx=(area.Width-axis)/count;
        double legend=Child(chart,"legend")!=null || series.Length>1 ? 20:0;
        double top=title!=null?32:14;
        Func<double,double> ypos=v=>area.Y+top+(high-v)/span*Math.Max(1,area.Height-top-28-legend);
        for(int k=0;k<=4;k++)
        {
            double value=low+span*k/4, y=ypos(value);
            dc.DrawLine(new Pen(Brushes.Gainsboro,.6),new Point(left,y),new Point(area.Right,y));
            Label(dc,value.ToString("G4"),new Rect(area.Left,y-8,axis,16),10,Brushes.DimGray,true,false);
        }
        dc.DrawLine(new Pen(Brushes.Gray,1),new Point(left,ypos(0)),new Point(area.Right,ypos(0)));
        var labels=Cached(Child(series[0],"cat"));
        int stride=Math.Max(1,(int)Math.Ceiling(26/Math.Max(.01,dx)));
        for(int i=0;i<Math.Min(labels.Length,count);i+=stride)
            Label(dc,labels[i],new Rect(left+i*dx,area.Bottom-26-legend,dx*stride,23),10,Brushes.Black,true,false);
        for(int j=0;j<values.Length;j++)
        {
            Color color;
            if(!palette.TryGetValue("accent"+(j%6+1),out color))color=Colors.SteelBlue;
            var brush=Fill(Child(series[j],"spPr"),null,color) ?? new SolidColorBrush(color);
            if(legend>0)
            {
                double slot=area.Width/series.Length;
                string name=Cached(Child(series[j],"tx")).FirstOrDefault() ??
                    (string)Child(series[j],"tx","v") ?? ("系列 "+(j+1));
                Label(dc,"■  "+name,new Rect(area.Left+j*slot,area.Bottom-legend,slot,legend),10,brush,true,true);
            }
            double step=dx*.8/series.Length;
            for(int i=0;i<values[j].Length;i++)
            {
                double x=left+i*dx,y=ypos(values[j][i]);
                if(kind.Name.LocalName=="barChart")
                {
                    dc.DrawRectangle(brush,null,new Rect(x+.1*dx+j*step,Math.Min(y,ypos(0)),step,Math.Abs(ypos(0)-y)));
                    if(step>=28 && values[j][i]>=0)
                        Label(dc,values[j][i].ToString("G5"),new Rect(x+.1*dx+j*step,y-14,step,14),10,Brushes.Black,true,false);
                }
                else
                {
                    if(i>0)dc.DrawLine(new Pen(brush,2),new Point(x-dx*.5,ypos(values[j][i-1])),new Point(x+dx*.5,y));
                    dc.DrawEllipse(brush,null,new Point(x+dx*.5,y),2,2);
                }
            }
        }
    }
}
