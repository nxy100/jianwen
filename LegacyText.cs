using System;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

internal static class LegacyText
{
    // Some exporters store HTML (or Word XML) in a file with a .doc suffix.
    internal static string Read(string path)
    {
        byte[] data=File.ReadAllBytes(path);
        string html;
        using(var reader=new StreamReader(new MemoryStream(data),new UTF8Encoding(false,true),true))
        {
            try { html=reader.ReadToEnd(); }
            catch(DecoderFallbackException) { html=Encoding.GetEncoding(54936).GetString(data); }
        }
        if(!html.TrimStart().StartsWith("<"))throw new InvalidDataException("无法识别旧版 Word 格式。");
        var token=new Regex(@"<!--[\s\S]*?-->|<\s*(/?)\s*([\w:-]+)(?:[^>""']|""[^""]*""|'[^']*')*>|<[^>]*>|[^<]+",
            RegexOptions.CultureInvariant,TimeSpan.FromSeconds(2));
        var result=new StringBuilder();
        int hidden=0;
        foreach(Match match in token.Matches(html))
        {
            if(match.Value[0]!='<')
            {
                if(hidden==0 && !string.IsNullOrWhiteSpace(match.Value))result.Append(WebUtility.HtmlDecode(match.Value));
                continue;
            }
            bool close=match.Groups[1].Length!=0;
            string name=match.Groups[2].Value.ToLowerInvariant();
            switch(name)
            {
                case "head":case "script":case "style":
                    hidden=Math.Max(0,hidden+(close?-1:1));break;
                case "td":case "th":case "w:tc":
                    if(close && hidden==0)result.Append('\t');break;
                case "br":case "div":case "w:br":case "w:p":case "li":case "p":
                case "h1":case "h2":case "h3":case "tr":
                    if(!close && hidden==0)result.Append('\n');break;
            }
        }
        string text=result.ToString().Trim();
        if(text.Length==0)throw new InvalidDataException("未找到可导入的文档正文。");
        return text;
    }
}
