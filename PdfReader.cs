using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using Windows.Data.Pdf;
using Windows.Storage.Streams;

internal sealed partial class PdfReader : IDisposable
{
    private readonly IRandomAccessStream source;
    private readonly FileStream stream;
    private readonly PdfDocument document;
    internal readonly Reply Layout;
    private byte[] firstPage;

    internal PdfReader(string path, bool preload = false)
    {
        stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete,
            65536, FileOptions.RandomAccess | FileOptions.Asynchronous);
        try
        {
            var adapt = typeof(WindowsRuntimeStreamExtensions).GetMethod("AsRandomAccessStream", new[] { typeof(Stream) });
            source = (IRandomAccessStream)adapt.Invoke(null, new object[] { stream });
            var load = PdfDocument.LoadFromStreamAsync(source);
            using (var done = new ManualResetEventSlim())
            {
                load.Completed = delegate { done.Set(); };
                done.Wait();
                document = load.GetResults();
                load.Close();
            }
            if (document.PageCount == 0) throw new InvalidDataException("PDF 没有可显示的页面。");
            var sizes = new double[document.PageCount][];
            for (uint number = 0; number < document.PageCount; number++)
            {
                using (var page = document.GetPage(number))
                {
                    var size = page.Size;
                    if (size.Width <= 0 || size.Height <= 0) throw new InvalidDataException("PDF 页面尺寸无效。");
                    sizes[number] = new[] { size.Width * .75, size.Height * .75 };
                }
            }
            Layout = new Reply { sizes = sizes };
            if (preload) firstPage = Render(0, 1);
        }
        catch
        {
            if (source == null) stream.Dispose(); else Dispose();
            throw;
        }
    }

    internal byte[] Render(int number, double scale)
    {
        if (firstPage != null)
        {
            byte[] image = firstPage;
            firstPage = null;
            if (number == 0 && scale == 1) return image;
        }
        using (var page = document.GetPage((uint)number))
        using (var buffer = new InMemoryRandomAccessStream())
        {
            var size = page.Size;
            double ratio = Math.Min(scale * 1.1, 4200 / Math.Max(size.Width, size.Height));
            var options = new PdfPageRenderOptions {
                DestinationWidth = (uint)Math.Max(1, Math.Round(size.Width * ratio)),
                DestinationHeight = (uint)Math.Max(1, Math.Round(size.Height * ratio)),
                BitmapEncoderId = Windows.Graphics.Imaging.BitmapEncoder.PngEncoderId
            };
            var render = page.RenderToStreamAsync(buffer, options);
            using (var done = new ManualResetEventSlim())
            {
                render.Completed = delegate { done.Set(); };
                done.Wait();
                render.GetResults();
                render.Close();
            }
            var data = new byte[checked((int)buffer.Size)];
            using (var reader = new DataReader(buffer.GetInputStreamAt(0)))
            {
                var read = reader.LoadAsync((uint)data.Length);
                using (var done = new ManualResetEventSlim())
                {
                    read.Completed = delegate { done.Set(); };
                    done.Wait();
                    if (read.GetResults() != data.Length) throw new EndOfStreamException();
                    read.Close();
                }
                reader.ReadBytes(data);
            }
            return data;
        }
    }

    internal void CopyTo(string path)
    {
        stream.Position = 0;
        using (var output = File.Open(path, FileMode.CreateNew, FileAccess.Write))
            stream.CopyTo(output);
    }

    public void Dispose()
    {
        if (document != null && Marshal.IsComObject(document)) Marshal.ReleaseComObject(document);
        source.Dispose();
    }
}
