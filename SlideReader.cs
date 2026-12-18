using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using System.Windows.Media.Imaging;

internal sealed class SlideReader : IDisposable
{
    private Process worker;
    private readonly string output;
    private double longest;
    private readonly Task<Reply> loading;
    internal BitmapSource Preview { get; private set; }
    internal readonly Reply Layout;

    private static Process Start(string folder, string path, string image)
    {
        string java = Environment.GetEnvironmentVariable("PATH").Split(';')
            .Select(entry => entry.Trim().Trim('"'))
            .Where(Path.IsPathRooted)
            .Select(entry => Path.Combine(entry, "java.exe")).FirstOrDefault(File.Exists);
        if (java == null) throw new InvalidOperationException("需要 Java 8 或更高版本。");
        var lib = Path.Combine(folder, "slides");
        if (!Directory.Exists(lib))
        {
            string staging = lib + "-" + Guid.NewGuid().ToString("N");
            Directory.CreateDirectory(staging);
            using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("slides.zip"))
            using (var archive = new ZipArchive(stream))
                foreach (var entry in archive.Entries)
                {
                    using (var input = entry.Open())
                    using (var file = File.Open(Path.Combine(staging, entry.Name), FileMode.CreateNew, FileAccess.Write))
                        input.CopyTo(file);
                }
            try { Directory.Move(staging, lib); }
            catch (IOException) { if (!Directory.Exists(lib)) throw; }
        }
        var args = "-XX:TieredStopAtLevel=1 -XX:+UseSerialGC -Xmx512m -Djava.awt.headless=true -cp \".;*\" Slides \"" +
            path + "\"" + (image == null ? "" : " \"" + image + "\"");
        return Process.Start(new ProcessStartInfo(java, args) {
            WorkingDirectory = lib, CreateNoWindow = true, UseShellExecute = false,
            RedirectStandardInput = true, RedirectStandardOutput = true, StandardOutputEncoding = Encoding.UTF8
        });
    }

    internal static string ReadWord(string folder, string path)
    {
        using (var reader = Start(folder, path, null))
        {
            var reading = reader.StandardOutput.ReadToEndAsync();
            if (!reader.WaitForExit(30000))
            {
                reader.Kill();
                return null;
            }
            if (reader.ExitCode != 0) return null;
            return reading.GetAwaiter().GetResult().Replace("\r\n", "\n").Replace('\r', '\n').Replace('\a', '\t');
        }
    }

    internal SlideReader(string folder, string path)
    {
        output = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".bmp");
        if (path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
        {
            try { Layout = ReadPreview(path); }
            catch (Exception) { Preview = null; }
        }
        if (Layout == null) Layout = Load(folder, path);
        else loading = Task.Run(() => Load(folder, path));
    }

    private Reply ReadPreview(string path)
    {
        using (var file = File.OpenRead(path))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
        {
            var thumb = zip.GetEntry("docProps/thumbnail.jpeg") ?? zip.GetEntry("docProps/thumbnail.jpg") ??
                zip.GetEntry("docProps/thumbnail.png");
            var presentation = zip.GetEntry("ppt/presentation.xml");
            if (thumb == null || thumb.Length > 2097152 || presentation == null) return null;
            XElement root;
            using (var source = presentation.Open())
            using (var reader = XmlReader.Create(source, new XmlReaderSettings {
                XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = 4194304 }))
                root = XElement.Load(reader);
            var ns = root.Name.Namespace;
            var size = root.Element(ns + "sldSz");
            var list = root.Element(ns + "sldIdLst");
            if (size == null || list == null) return null;
            int count = list.Elements(ns + "sldId").Count();
            double width = (int)size.Attribute("cx") / 12700.0;
            double height = (int)size.Attribute("cy") / 12700.0;
            if (count == 0 || width < 1 || height < 1) return null;
            using (var data = new MemoryStream())
            {
                using (var input = thumb.Open()) input.CopyTo(data);
                data.Position = 0;
                var cover = new BitmapImage();
                cover.BeginInit();
                cover.CacheOption = BitmapCacheOption.OnLoad;
                cover.DecodePixelWidth = 320;
                cover.StreamSource = data;
                cover.EndInit();
                cover.Freeze();
                Preview = cover;
            }
            return new Reply { sizes = Enumerable.Repeat(new[] { width, height }, count).ToArray() };
        }
    }

    private Reply Load(string folder, string path)
    {
        worker = Start(folder, path, output);
        try
        {
            var fields = (worker.StandardOutput.ReadLine() ?? "").Split(' ');
            int count, width, height;
            if (fields.Length != 4 || fields[0] != "SIZE" || !int.TryParse(fields[1], out count) ||
                !int.TryParse(fields[2], out width) || !int.TryParse(fields[3], out height) ||
                count < 1 || width < 1 || height < 1)
                throw new InvalidDataException("无法打开幻灯片，请检查文件是否加密或损坏。");
            longest = Math.Max(width, height);
            return new Reply { sizes = Enumerable.Repeat(new double[] { width, height }, count).ToArray() };
        }
        catch { Stop(); throw; }
    }

    internal byte[] Render(int index, double zoom)
    {
        if (loading != null && loading.GetAwaiter().GetResult().sizes.Length != Layout.sizes.Length)
            throw new InvalidDataException("幻灯片页数发生变化，请重新打开文件。");
        double scale = Math.Min(zoom * 1.75, 3600 / longest);
        worker.StandardInput.WriteLine(index + " " + scale.ToString(CultureInfo.InvariantCulture));
        worker.StandardInput.Flush();
        if (worker.StandardOutput.ReadLine() != "DONE") throw new InvalidDataException("幻灯片渲染失败。");
        try { return File.ReadAllBytes(output); }
        finally { File.Delete(output); }
    }

    public void Dispose()
    {
        if (loading != null)
        {
            try { loading.GetAwaiter().GetResult(); }
            catch (Exception) { return; }
        }
        Stop();
    }

    private void Stop()
    {
        if (!worker.HasExited)
        {
            worker.StandardInput.Close();
            if (!worker.WaitForExit(1500)) worker.Kill();
        }
        worker.Dispose();
    }
}
