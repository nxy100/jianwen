using System;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Collections.Generic;

internal static class ManagedDependencies
{
    private static readonly Dictionary<string,Assembly> loaded =
        new Dictionary<string,Assembly>(StringComparer.OrdinalIgnoreCase);
    internal static void Register()
    {
        AppDomain.CurrentDomain.AssemblyResolve += Resolve;
    }

    private static Assembly Resolve(object sender, ResolveEventArgs e)
    {
        string name = new AssemblyName(e.Name).Name;
        if (name.EndsWith(".resources",StringComparison.OrdinalIgnoreCase)) return null;
        lock(loaded)
        {
            Assembly assembly;
            if(loaded.TryGetValue(name,out assembly)) return assembly;
            assembly=Load(name);
            if(assembly!=null)loaded[name]=assembly;
            return assembly;
        }
    }

    private static Assembly Load(string name)
    {
        using (var resource = typeof(ManagedDependencies).Assembly.GetManifestResourceStream("managed.zip"))
        using (var zip = new ZipArchive(resource, ZipArchiveMode.Read))
        {
            var entry = zip.GetEntry(name+".dll");
            if (entry == null) return null;
            using (var file = entry.Open())
            using (var buffer = new MemoryStream())
            {
                file.CopyTo(buffer);
                return Assembly.Load(buffer.ToArray());
            }
        }
    }
}

internal sealed class Reply
{
    public string[] names;
    public string[] columns;
    public string extent;
    public object[][] cells;
    public bool[] hiddenRows, hiddenColumns;
    public double[][] sizes;
}

internal sealed class Engine : IDisposable
{
    internal readonly CsvFile Csv;
    private readonly PdfReader pdf;
    private readonly WorkbookReader workbook;
    private readonly LegacyWorkbook legacyBook;
    private readonly bool readOnly;
    private readonly SlideReader deck;
    internal readonly Reply First;
    internal readonly DateTime LastWrite;
    private bool disposed;
    private readonly object channel = new object();

    internal static Engine Open(string path, bool preload) { return new Engine(path, preload); }

    private Engine(string path, bool preload)
    {
        LastWrite=File.GetLastWriteTimeUtc(path);
        string extension=Path.GetExtension(path).ToLowerInvariant();
        readOnly=extension==".xls" || extension==".xlsm" || extension==".pptm" || extension==".pptx" || extension==".ppt";
        try
        {
            switch (extension)
            {
                case ".csv": Csv = new CsvFile(path); First=Csv.View(0,0); break;
                case ".pdf": pdf = new PdfReader(path,preload); First=pdf.Layout; break;
                case ".xls":
                    legacyBook=new LegacyWorkbook(path);
                    First=legacyBook.View(0,0,0);
                    break;
                case ".xlsm":
                case ".xlsx":
                    workbook=new WorkbookReader(File.ReadAllBytes(path));
                    First=workbook.View(0,0,0);
                    break;
                case ".ppt":
                case ".pptm":
                case ".pptx": deck=new SlideReader(path); First=deck.Layout; break;
                default: throw new NotSupportedException();
            }
        }
        catch { Dispose(); throw; }
    }

    internal Reply Sheet(int index, int row, int col)
    {
        if (legacyBook!=null) return legacyBook.View(index,row,col);
        return Csv!=null ? Csv.View(row,col) : workbook.View(index,row,col);
    }

    internal string Compatibility { get { return workbook == null ? null : workbook.Compatibility; } }
    internal bool NeedsCopy { get { return workbook != null && workbook.NeedsCopy; } }
    internal WorkbookReader Workbook { get { return workbook; } }

    internal string EditCell(int index,int row,int column,string value)
    {
        if (readOnly) throw new InvalidOperationException("此文件仅供阅读。");
        if (Csv!=null) Csv.Change(row-1,column-1,value);
        else return workbook.Change(index,row,column,value);
        return value;
    }

    internal void AddText(int page,double x,double y,string value)
    {
        lock(channel) pdf.Add(page,x,y,value);
    }
    internal int UndoText(out bool more)
    {
        lock(channel) return pdf.Undo(out more);
    }

    internal System.Windows.Media.ImageSource DrawSlide(int index, double zoom)
    {
        lock (channel) return disposed ? null : deck.Draw(index, zoom);
    }

    internal System.Windows.Media.ImageSource Render(int index, double zoom)
    {
        lock (channel) return disposed ? null : pdf.Preview(index, zoom);
    }

    internal void Save(string path)
    {
        if (readOnly) throw new InvalidOperationException("此文件仅供阅读。");
        string temp = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path)), Guid.NewGuid().ToString("N") + Path.GetExtension(path));
        try
        {
            if (Csv != null) Csv.Save(temp);
            else if (workbook != null) workbook.Save(temp);
            else lock (channel) pdf.Save(temp);
            if (File.Exists(path)) File.Replace(temp, path, null);
            else File.Move(temp, path);
        }
        catch (Exception error)
        {
            throw new IOException("保存失败，原文件未替换。" + error.Message, error);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }

    public void Dispose()
    {
        lock (channel)
        {
            if (disposed) return;
            disposed = true;
            if (deck != null) deck.Dispose();
            if (workbook != null) workbook.Dispose();
            if (legacyBook != null) legacyBook.Dispose();
            if (pdf != null) pdf.Dispose();
        }
    }
}
