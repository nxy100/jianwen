using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Web.Script.Serialization;

internal sealed class Reply
{
    public string error { get; set; }
    public string[] names { get; set; }
    public string[] columns { get; set; }
    public string extent { get; set; }
    public object[][] cells { get; set; }
    public string text { get; set; }
    public double[][] sizes { get; set; }
    public int index { get; set; }
    public bool undo { get; set; }
}

internal sealed class Engine : IDisposable
{
    private static readonly string folder = Path.Combine(Path.GetTempPath(), "Jianwen-" + Guid.NewGuid().ToString("N"));
    private static bool ready;
    private readonly JavaScriptSerializer json;
    internal readonly CsvFile Csv;
    private PdfReader pdf;
    private WorkbookReader workbook;
    private SlideReader deck;
    internal Reply First { get; private set; }
    internal DateTime LastWrite { get; private set; }
    private bool disposed;
    private Process process;
    private readonly object channel = new object();

    private Engine(CsvFile csv) { Csv = csv; First = csv.View(0, 0); }

    internal static Engine Open(string path, bool preload)
    {
        var stamp = File.GetLastWriteTimeUtc(path);
        Engine result;
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".csv": result = new Engine(new CsvFile(path)); break;
            case ".pdf": result = OpenPdf(path, preload); break;
            case ".xlsx": result = OpenWorkbook(path); break;
            case ".ppt":
            case ".pptx": result = new Engine(new SlideReader(path)); break;
            default: throw new NotSupportedException();
        }
        result.LastWrite = stamp;
        return result;
    }

    private Engine(SlideReader reader)
    {
        deck = reader;
        First = deck.Layout;
    }

    private Engine(PdfReader reader)
    {
        json = new JavaScriptSerializer { MaxJsonLength = 64000000 };
        pdf = reader;
        First = pdf.Layout;
    }

    private static Engine OpenPdf(string path, bool preload)
    {
        try
        {
            return new Engine(new PdfReader(path, preload));
        }
        catch (Exception) { return OpenWorker(path); }
    }

    private static Engine OpenWorker(string path)
    {
        var fallback = new Engine();
        try
        {
            fallback.First = fallback.Call(new { op = "open", path, index = 0, row = 0, col = 0 });
            return fallback;
        }
        catch { fallback.Dispose(); throw; }
    }

    private Engine(WorkbookReader reader)
    {
        json = new JavaScriptSerializer { MaxJsonLength = 64000000 };
        workbook = reader;
    }

    private static Engine OpenWorkbook(string path)
    {
        WorkbookReader reader = null;
        try
        {
            reader = new WorkbookReader(File.ReadAllBytes(path));
            return new Engine(reader) { First = reader.View(0, 0, 0) };
        }
        catch (Exception)
        {
            if (reader != null) reader.Dispose();
            return OpenWorker(path);
        }
    }

    internal Reply Sheet(int index, int row, int col)
    {
        if (Csv != null) return Csv.View(row, col);
        if (workbook != null)
        {
            try { return workbook.View(index, row, col); }
            catch (NotSupportedException) { StartWorkbookEditor(); }
        }
        return Call(new { op = "view", index, row, col });
    }

    private void StartWorkbookEditor()
    {
        StartWorker();
        string copy = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            File.WriteAllBytes(copy, workbook.Package);
            var result = Exchange(new { op = "open", path = copy, index = 0, row = 0, col = 0 });
            if (!System.Linq.Enumerable.SequenceEqual(result.names, First.names))
                throw new InvalidDataException("工作表结构不匹配。");
            workbook.Dispose();
            workbook = null;
        }
        catch { StopWorker(); throw; }
        finally { if (File.Exists(copy)) File.Delete(copy); }
    }

    internal Engine()
    {
        json = new JavaScriptSerializer { MaxJsonLength = 64000000 };
        StartWorker();
    }

    private void StartWorker()
    {
        if (!ready) Extract();
        process = Process.Start(new ProcessStartInfo(Path.Combine(folder, "python.exe"), "-I -B engine.py") {
            WorkingDirectory = folder, CreateNoWindow = true, UseShellExecute = false,
            RedirectStandardOutput = true, RedirectStandardInput = true
        });
    }

    internal static string ReadLegacy(string path)
    {
        try
        {
            string body = OfficeStorage.WordText(path);
            if (!string.IsNullOrWhiteSpace(body) && !body.Contains("\uFFFD")) return body;
        }
        catch (InvalidDataException) { } // Some fast-saved files require the bundled converter.
        string legacy = Path.Combine(folder, "legacy");
        Directory.CreateDirectory(legacy);
        if (!File.Exists(Path.Combine(legacy, "UTF-8.txt")))
        {
            using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("engine.zip"))
            using (var archive = new ZipArchive(stream))
                foreach (string name in new[] { "antiword.exe", "UTF-8.txt" })
                {
                    using (var input = archive.GetEntry(name).Open())
                    using (var output = File.Create(Path.Combine(legacy, name))) input.CopyTo(output);
                }
        }
        string copy = Path.Combine(legacy, "input.doc");
        File.Copy(path, copy, true);
        try
        {
            var info = new ProcessStartInfo(Path.Combine(legacy, "antiword.exe"), "-m UTF-8.txt -w 0 input.doc") {
                WorkingDirectory = legacy, UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, StandardOutputEncoding = System.Text.Encoding.UTF8
            };
            info.EnvironmentVariables["ANTIWORDHOME"] = legacy;
            info.EnvironmentVariables["HOME"] = legacy;
            using (var converter = Process.Start(info))
            {
                var result = converter.StandardOutput.ReadToEndAsync();
                if (!converter.WaitForExit(30000)) converter.Kill();
                else if (converter.ExitCode == 0)
                {
                    string text = result.GetAwaiter().GetResult().Trim();
                    if (text.Length > 0 && !text.Contains("\uFFFD")) return text;
                }
            }
            throw new InvalidDataException("无法提取 Word 正文，请检查文件是否损坏或加密。");
        }
        finally { File.Delete(copy); }
    }

    private static void Extract()
    {
        try
        {
            Directory.CreateDirectory(folder);
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("engine.zip"))
            using (var archive = new ZipArchive(stream))
                foreach (var entry in archive.Entries)
                {
                    string target = Path.GetFullPath(Path.Combine(folder, entry.FullName));
                    if (!target.StartsWith(folder + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException();
                    Directory.CreateDirectory(Path.GetDirectoryName(target));
                    using (var source = entry.Open())
                    using (var output = File.Open(target, FileMode.CreateNew, FileAccess.Write)) source.CopyTo(output);
                }
            using (var source = assembly.GetManifestResourceStream("engine.py"))
            using (var output = File.Create(Path.Combine(folder, "engine.py"))) source.CopyTo(output);
            ready = true;
        }
        catch { Cleanup(); throw; }
    }

    internal Reply Call(object request)
    {
        lock (channel)
        {
            if (disposed) throw new ObjectDisposedException("文档");
            if (workbook != null) StartWorkbookEditor();
            if (pdf != null) StartPdfEditor();
            return Exchange(request);
        }
    }

    private void StartPdfEditor()
    {
        StartWorker();
        string copy = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".pdf");
        try
        {
            pdf.CopyTo(copy);
            var result = Exchange(new { op = "open", path = copy });
            if (result.sizes.Length != pdf.Layout.sizes.Length) throw new InvalidDataException("PDF 页数发生变化。");
            pdf.Dispose();
            pdf = null;
        }
        catch { StopWorker(); throw; }
        finally { if (File.Exists(copy)) File.Delete(copy); }
    }

    internal System.Windows.Media.ImageSource DrawSlide(int index, double zoom)
    {
        lock (channel) return disposed ? null : deck.Draw(index, zoom);
    }

    internal byte[] Render(int index, double zoom)
    {
        lock (channel)
        {
            if (disposed) return null;
            if (pdf != null)
            {
                try { return pdf.Render(index, zoom); }
                catch (Exception) { StartPdfEditor(); }
            }
            Exchange(new { op = "view", index, zoom });
            string path = Path.Combine(folder, "page-" + process.Id + ".png");
            try { return File.ReadAllBytes(path); }
            finally { File.Delete(path); }
        }
    }

    private Reply Exchange(object request)
    {
        string message = json.Serialize(request) + "\n";
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(message);
        process.StandardInput.BaseStream.Write(bytes, 0, bytes.Length);
        process.StandardInput.BaseStream.Flush();
        string line = process.StandardOutput.ReadLine();
        if (line == null) throw new IOException("文档引擎已退出，请重新打开文件。");
        var reply = json.Deserialize<Reply>(line);
        if (reply.error != null) throw new InvalidDataException(reply.error);
        return reply;
    }

    internal void Save(string path)
    {
        string temp = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path)), Guid.NewGuid().ToString("N") + Path.GetExtension(path));
        try
        {
            if (Csv != null) Csv.Save(temp);
            else if (workbook != null) File.WriteAllBytes(temp, workbook.Package);
            else lock (channel)
            {
                if (pdf != null) pdf.CopyTo(temp);
                else Call(new { op = "save", path = temp });
            }
            if (File.Exists(path)) File.Replace(temp, path, null);
            else File.Move(temp, path);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }

    public void Dispose()
    {
        lock (channel)
        {
            disposed = true;
            if (deck != null) deck.Dispose();
            if (workbook != null) workbook.Dispose();
            if (pdf != null) pdf.Dispose();
            pdf = null;
            StopWorker();
        }
    }

    private void StopWorker()
    {
        if (process != null)
        {
            if (!process.HasExited) { process.StandardInput.Close(); if (!process.WaitForExit(3000)) process.Kill(); }
            process.Dispose();
            process = null;
        }
    }

    internal static void Cleanup()
    {
        ready = false;
        try { if (Directory.Exists(folder)) Directory.Delete(folder, true); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
