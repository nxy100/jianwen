using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Media;

internal sealed partial class SlideReader
{
    private byte[] binary, pictures;
    private readonly List<int> pictureOffsets = new List<int>();
    private readonly List<LegacyPage> pages = new List<LegacyPage>();

    private sealed class LegacyPage
    {
        internal int Offset;
        internal readonly List<string> Text = new List<string>();
        internal readonly List<int> Types = new List<int>();
    }

    private struct Record
    {
        public int Begin, End, Type, Instance;
        public bool Container;
        public int Length { get { return End-Begin; } }
    }

    private static Record At(byte[] data, int start, int end)
    {
        if (start<0 || start>end-8 || end>data.Length) throw new InvalidDataException("PPT 记录位置无效。");
        int n=BitConverter.ToInt32(data,start+4);
        if (n<0 || n>end-start-8) throw new InvalidDataException("PPT 记录长度无效。");
        int version=BitConverter.ToUInt16(data,start);
        return new Record{Begin=start+8,End=start+8+n,Type=BitConverter.ToUInt16(data,start+2),
            Instance=version>>4,Container=(version&15)==15};
    }
    private IEnumerable<Record> Records(Record parent,int depth=0)
    {
        for(int i=parent.Begin;i<=parent.End-8;)
        {
            var r=At(binary,i,parent.End);
            yield return r;
            if(depth>0 && r.Container)
                foreach(var child in Records(r,depth-1)) yield return child;
            i=r.End;
        }
    }
    private int Int(int p) { return BitConverter.ToInt32(binary,p); }
    private string Contents(Record r)
    {
        return (r.Type==4000?Encoding.Unicode:Encoding.GetEncoding(28591))
            .GetString(binary,r.Begin,r.Length).Replace('\r','\n').Replace('\v','\n').TrimEnd('\0');
    }
    private void ReadLegacy(string path)
    {
        byte[] current;
        using(var storage=new OfficeStorage(path))
        {
            current=storage.Read("Current User",1);
            binary=storage.Read("PowerPoint Document",128);
            pictures=storage.Read("Pictures",128,true);
        }
        if(current.Length<20)throw new InvalidDataException("PPT 索引缺失。");
        int edit=BitConverter.ToInt32(current,16);
        int docId=-1;
        // Resolve the latest version of each persist ID before reading any slides.
        var offsets=new Dictionary<int,int>();
        var seen=new HashSet<int>();
        while(edit!=0 && seen.Add(edit))
        {
            var user=At(binary,edit,binary.Length);
            if(user.Type!=4085 || user.Length<24 || (user.Length>=32 && Int(user.Begin+28)>0))
                throw new InvalidDataException("请检查 PPT 是否已加密。");
            if(docId<0)docId=Int(user.Begin+16);
            var directory=At(binary,Int(user.Begin+12),binary.Length);
            if(directory.Type!=6001 && directory.Type!=6002)throw new InvalidDataException("PPT 对象索引无效。");
            for(int p=directory.Begin;p<=directory.End-4;)
            {
                int id=Int(p)&0xfffff, count=(int)((uint)Int(p)>>20);
                p+=4;
                if(count>(directory.End-p)/4)throw new InvalidDataException("PPT 对象索引不完整。");
                for(int i=0;i<count;i++,p+=4)
                    if(!offsets.ContainsKey(id+i))offsets.Add(id+i,Int(p));
            }
            int prior=Int(user.Begin+8);
            if(prior>=edit)throw new InvalidDataException("PPT 版本索引无效。");
            edit=prior;
        }
        int start;
        if(!offsets.TryGetValue(docId,out start))throw new InvalidDataException("未找到 PPT 文档。");
        var doc=At(binary,start,binary.Length);
        var size=Records(doc).FirstOrDefault(r=>r.Type==1001);
        if(size.Length<8)throw new InvalidDataException("PPT 没有页面尺寸。");
        width=Int(size.Begin)/8.0;
        height=Int(size.Begin+4)/8.0;
        foreach(var drawing in Records(doc).Where(r=>r.Type==1035))
            foreach(var item in Records(drawing,3).Where(r=>r.Type==0xf007 && r.Length>=36))
                pictureOffsets.Add(Int(item.Begin+28));
        var list=Records(doc).FirstOrDefault(r=>r.Type==4080 && r.Instance==0);
        LegacyPage page=null;
        foreach(var r in Records(list))
        {
            if(r.Type==1011 && r.Length>=4)
            {
                int location;
                if(!offsets.TryGetValue(Int(r.Begin),out location))throw new InvalidDataException("PPT 缺少页面数据。");
                page=new LegacyPage{Offset=location};
                pages.Add(page);
            }
            else if(page!=null && r.Type==3999 && r.Length>=4)
            {
                page.Types.Add(Int(r.Begin));page.Text.Add("");
            }
            else if(page!=null && page.Text.Count>0 && (r.Type==4000 || r.Type==4008))
                page.Text[page.Text.Count-1]=Contents(r);
        }
        slides=pages.Select(p=>p.Offset.ToString()).ToArray();
    }

    private void Picture(DrawingContext dc,int id,Rect rect)
    {
        if(pictures==null || id<=0 || id>pictureOffsets.Count)return;
        int p=pictureOffsets[id-1];
        if(p<0 || p>pictures.Length-8)return;
        var record=At(pictures,p,pictures.Length);
        if (record.Type!=0xf01d && record.Type!=0xf01e && record.Type!=0xf02a)return;
        int skip=(record.Instance&1)==0?17:33;
        if(record.Length<=skip)return;
        using(var data=new MemoryStream(pictures,record.Begin+skip,record.Length-skip,false))
            DrawPicture(dc,data,rect,null);
    }

    private static Brush LegacyBrush(int val, Brush fallback)
    {
        return (val&0xff000000)!=0?fallback:new SolidColorBrush(Color.FromRgb((byte)val,(byte)(val>>8),(byte)(val>>16)));
    }
    private void DrawLegacy(DrawingContext dc,int index)
    {
        var page=pages[index];
        var slide=At(binary,page.Offset,binary.Length);
        var used=new HashSet<int>();
        foreach(var drawing in Records(slide).Where(r=>r.Type==1036))
        foreach(var shape in Records(drawing,16).Where(r=>r.Type==0xf004))
        {
            var box=Records(shape).FirstOrDefault(r=>r.Type==0xf010);
            if(box.Length!=8 && box.Length!=16)continue;
            Func<int,double> coord=i=>box.Length==8 ? BitConverter.ToInt16(binary,box.Begin+2*i)/8.0 : Int(box.Begin+4*i)/8.0;
            var rect=new Rect(new Point(coord(1),coord(0)),new Point(coord(2),coord(3)));
            var info=Records(shape).FirstOrDefault(r=>r.Type==0xf00a);
            var opt=Records(shape).FirstOrDefault(r=>r.Type==0xf00b);
            var props=new Dictionary<int,int>();
            for(int i=0;i<opt.Instance && 6*(i+1)<=opt.Length;i++)
            {
                int pos=opt.Begin+i*6;
                props[BitConverter.ToUInt16(binary,pos)&0x3fff]=Int(pos+2);
            }
            Brush fill=props.ContainsKey(385)?LegacyBrush(props[385],Brushes.LightSteelBlue):null;
            Pen stroke=props.ContainsKey(448)?new Pen(LegacyBrush(props[448],Brushes.DimGray),1):null;
            if(props.ContainsKey(447) && (props[447]&16)==0)fill=null;
            if(props.ContainsKey(511) && (props[511]&8)==0)stroke=null;
            int kind=info.Instance;
            Shape(dc,kind==3?"ellipse":kind==2?"roundRect":kind==4?"diamond":kind==5?"triangle":
                kind==20?"line":kind==13?"rightArrow":"rect",rect,fill,stroke);
            if(props.ContainsKey(260))Picture(dc,props[260],rect);
            foreach(var textBox in Records(shape).Where(r=>r.Type==0xf00d))
            {
                int type=4;
                string text="";
                foreach(var atom in Records(textBox))
                {
                    if(atom.Type==3998 && atom.Length>=4)
                    {
                        int offset=Int(atom.Begin);
                        if(offset>=0 && offset<page.Text.Count)
                        {
                            used.Add(offset);text=page.Text[offset];type=page.Types[offset];
                        }
                    }
                    if(atom.Type==3999 && atom.Length>=4)type=Int(atom.Begin);
                    if(atom.Type==4000 || atom.Type==4008)text=Contents(atom);
                }
                bool title=type==0 || type==6;
                Label(dc,text,rect,title?40:type==5?28:22,Brushes.Black,title || type==5,false);
            }
        }
        for(int i=0;i<page.Text.Count;i++)
        {
            if(used.Contains(i))continue;
            double row=height*.84/Math.Max(1,page.Text.Count);
            Label(dc,page.Text[i],new Rect(width*.07,height*.08+row*i,width*.86,row),i==0?32:20,Brushes.Black,i==0,false);
        }
    }
}
