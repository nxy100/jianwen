using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;

internal sealed partial class WorkbookReader
{
    internal string Compatibility;
    internal bool NeedsCopy;
    private readonly Dictionary<int,string> formats = new Dictionary<int,string>();
    private readonly Dictionary<int,string> codes = new Dictionary<int,string> {
        {1,"0"},{2,"0.00"},{3,"#,##0"},{4,"#,##0.00"},
        {5,"$#,##0;($#,##0)"},{6,"$#,##0;($#,##0)"},{7,"$#,##0.00;($#,##0.00)"},{8,"$#,##0.00;($#,##0.00)"},
        {9,"0%"},{10,"0.00%"},{11,"0.00E+00"},{14,"yyyy-mm-dd"},{15,"d-mmm-yy"},{16,"d-mmm"},
        {17,"mmm-yy"},{18,"h:mm AM/PM"},{19,"h:mm:ss AM/PM"},{20,"hh:mm"},{21,"hh:mm:ss"},{22,"yyyy-mm-dd hh:mm"},
        {37,"#,##0;(#,##0)"},{38,"#,##0;(#,##0)"},{39,"#,##0.00;(#,##0.00)"},{40,"#,##0.00;(#,##0.00)"},
        {41,"#,##0"},{42,"$#,##0"},{43,"#,##0.00"},{44,"$#,##0.00"},{45,"mm:ss"},{46,"[h]:mm:ss"},
        {47,"mm:ss.0"},{48,"##0.0E+0"}
    };
    private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    private void InspectWorkbook()
    {
        var notes = new List<string>();
        if (archive.Entries.Any(e=>e.FullName.StartsWith("xl/drawings/drawing",StringComparison.Ordinal)))
            notes.Add("图片与常见图表可从工具栏单独查看。复杂图形、跨表引用和图表布局可能简化。");
        if (archive.Entries.Any(e=>e.FullName.StartsWith("xl/pivot",StringComparison.Ordinal) ||
            e.FullName.StartsWith("xl/externalLinks/",StringComparison.Ordinal) || e.FullName.EndsWith("vbaProject.bin")))
            notes.Add("数据透视表、外部链接和宏不会运行或刷新。");
        if (archive.Entries.Any(e=>e.FullName.StartsWith("xl/comments",StringComparison.Ordinal)))
            notes.Add("工作表批注未展开。");
        NeedsCopy = notes.Count > 0;
        notes.Add("公式显示为表达式，简文不重新计算。合并区域和条件格式的外观可能简化。");
        Compatibility = string.Join("\n",notes);
    }

    private static bool IsHidden(XmlReader r)
    {
        string value = r.GetAttribute("hidden");
        return value=="1" || value=="true";
    }

    private string FormatNumber(int style,string raw)
    {
        string code;
        bool date=dates.Contains(style);
        if (!formats.TryGetValue(style,out code))
        {
            if (!date) return raw;
            code="yyyy-mm-dd";
        }
        double value;
        if (!double.TryParse(raw,NumberStyles.Float,Invariant,out value) || double.IsInfinity(value) || double.IsNaN(value)) return raw;
        try
        {
            if (date) return DateDisplay(value,code,raw);
            return NumericDisplay(value,code,raw);
        }
        catch (ArgumentException) { return raw; }
        catch (FormatException) { return raw; }
    }

    internal static string NumericDisplay(double value,string code,string raw)
    {
        if (string.IsNullOrEmpty(code) || code.Length>256) return raw;
        try
        {
            if (code.IndexOfAny(new[]{'#','0'})<0 || code.Contains("?") || code.Contains("/") ||
                Regex.IsMatch(code,@"\[[<>=]")) return raw;
            code=Regex.Replace(code,@"\[\$([^]\-]*)[^]]*\]","$1");
            code=Regex.Replace(code,@"\[[^\]]*\]|_.|\*.","").Trim();
            if (code.Contains("@")) code=string.Join(";",code.Split(';').Take(3));
            return value.ToString(code,Invariant);
        }
        catch (ArgumentException) { return raw; }
        catch (FormatException) { return raw; }
    }

    private string DateDisplay(double serial,string code,string raw)
    {
        if (serial < 0 || serial >= 2957000) return raw;
        var date=DateTime.FromOADate(serial+(macEpoch ? 1462 : serial<60 ? 1 : 0));
        code=code.Split(';')[0].ToLowerInvariant();
        bool am=code.Contains("am/pm");
        bool clock=false;
        string result=Regex.Replace(code, @"""[^""]*""|\\.|am/pm|\[[^\]]+\]|y+|m+|d+|h+|s+|\.0+", match=>{
            string t=match.Value;
            if (t=="am/pm") return "tt";
            if (t=="[h]") { clock=true;return "'"+Math.Floor(serial*24).ToString(Invariant)+"'"; }
            if (t[0]=='[') return "";
            if (t[0]=='h') { clock=true;return am ? t : t.ToUpperInvariant(); }
            if (t[0]=='m' && !clock && !code.Substring(match.Index+t.Length).StartsWith(":s")) return t.ToUpperInvariant();
            if (t[0]=='.') return t.Replace('0','f');
            return t;
        });
        if (result.Length==1) result="%"+result;
        return date.ToString(result,Invariant);
    }

    private static bool IsNumericInput(string text)
    {
        return text.Length<=18 && text.Count(char.IsDigit)<=15 && Regex.IsMatch(text,@"^-?[0-9]+(\.[0-9]+)?$");
    }

    private string EditedDisplay(int style, string value)
    {
        if (value.StartsWith("'")) return value.Substring(1);
        return textStyles.Contains(style) || !IsNumericInput(value) ? value : FormatNumber(style,value);
    }

    private string Normalize(int style,string value)
    {
        if (value.Length==0 || value.StartsWith("'") || value.StartsWith("=") || textStyles.Contains(style)) return value;
        string code;
        formats.TryGetValue(style,out code);
        if (dates.Contains(style) && !IsNumericInput(value))
        {
            DateTime date;
            if (DateTime.TryParse(value,Invariant,DateTimeStyles.NoCurrentDateDefault,out date))
            {
                double serial = date.Year==1 ? date.TimeOfDay.TotalDays :
                    date.ToOADate()-(macEpoch ? 1462 : date < new DateTime(1900,3,1) ? 1 : 0);
                if (serial >= 0) return serial.ToString("0.#########",Invariant);
            }
        }
        if (code==null) return value;
        decimal n;
        string clean=value.Trim();
        if (code.Contains("%") && clean.EndsWith("%") &&
            decimal.TryParse(clean.TrimEnd('%'),NumberStyles.Number,Invariant,out n))
            return (n/100).ToString(Invariant);
        if (code.IndexOfAny(new[]{',','¥','￥','$','€','£'})>=0 &&
            Regex.IsMatch(clean,@"^[¥￥$€£]?\s*-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$") &&
            decimal.TryParse(clean.TrimStart('¥','￥','$','€','£'),NumberStyles.Number,Invariant,out n))
            return n.ToString(Invariant);
        return value;
    }
}
