using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ExcelDataReader;

internal sealed class LegacyWorkbook : IDisposable
{
    private readonly IExcelDataReader source;
    private readonly string[] names;
    private readonly List<int> visible = new List<int>();

    internal LegacyWorkbook(string path)
    {
        var stream = File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read | FileShare.Delete);
        try
        {
            source = ExcelReaderFactory.CreateBinaryReader(stream);
            var titles = new List<string>();
            int index = 0;
            do
            {
                if (string.Equals(source.VisibleState,"visible",StringComparison.OrdinalIgnoreCase))
                {
                    visible.Add(index);
                    titles.Add(source.Name);
                }
                index++;
            } while (source.NextResult());
            names = titles.ToArray();
            if (names.Length == 0) throw new InvalidDataException("没有可见工作表。");
        }
        catch (Exception ex)
        {
            stream.Dispose();
            throw new InvalidDataException("无法读取旧版 XLS，请确认文件格式且没有加密。",ex);
        }
    }

    internal Reply View(int index,int top,int left)
    {
        source.Reset();
        for (int i=0;i<visible[index];i++)
            if (!source.NextResult()) throw new InvalidDataException("无法读取工作表。");
        int width=source.FieldCount;
        var reply=new Reply {
            names=names,columns=Enumerable.Range(left+1,26).Select(CsvFile.Column).ToArray(),
            hiddenRows=new bool[200],hiddenColumns=new bool[26],
            extent=source.RowCount+" 行 × "+width+" 列"
        };
        var data=new List<object[]>();
        for (int c=left;c<Math.Min(width,left+26);c++) reply.hiddenColumns[c-left]=source.GetColumnWidth(c)==0;
        for (int r=0;r<top+200 && source.Read();r++)
        {
            if (r<top) continue;
            if (source.RowHeight==0) { reply.hiddenRows[r-top]=true;continue; }
            for (int c=left;c<Math.Min(width,left+26);c++)
            {
                if (reply.hiddenColumns[c-left]) continue;
                object value=source.GetValue(c);
                if (value==null)
                {
                    var error=source.GetCellError(c);
                    if (error==null) continue;
                    value="#"+error;
                }
                string text=Convert.ToString(value,CultureInfo.InvariantCulture);
                if (value is DateTime)
                {
                    DateTime date=(DateTime)value;
                    text=date.ToString(date.TimeOfDay==TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss",CultureInfo.InvariantCulture);
                }
                else if (value is double || value is int)
                    text=WorkbookReader.NumericDisplay(Convert.ToDouble(value),source.GetNumberFormatString(c),text);
                data.Add(new object[] {r-top,c-left,text,true});
            }
        }
        reply.cells=data.ToArray();
        return reply;
    }

    public void Dispose() { source.Dispose(); }
}
