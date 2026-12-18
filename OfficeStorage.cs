using System;
using System.IO;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

// Access named streams only. Never activate OLE objects or embedded macros.
internal sealed class OfficeStorage : IDisposable
{
    [ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface Storage
    {
        void CreateStream();
        [PreserveSig] int OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr reserved,
            int mode, int reserved2, out IStream stream);
    }
    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int StgOpenStorage(string file, IntPtr priority, int mode, IntPtr exclude,
        int reserved, out Storage storage);
    private Storage storage;
    public OfficeStorage(string path)
    {
        if (StgOpenStorage(Path.GetFullPath(path), IntPtr.Zero, 0x20, IntPtr.Zero, 0, out storage) != 0)
            throw new InvalidDataException("无法读取 Office 文档，请检查文件是否损坏或正被独占使用。");
    }

    public byte[] Read(string name, int limitMB, bool optional = false)
    {
        IStream input;
        if (storage.OpenStream(name, IntPtr.Zero, 0x10, 0, out input) != 0)
        {
            if (optional) return null;
            throw new InvalidDataException("文档缺少 " + name + " 数据，可能已加密。");
        }
        try
        {
            System.Runtime.InteropServices.ComTypes.STATSTG stat;
            input.Stat(out stat, 1);
            if (stat.cbSize < 0 || stat.cbSize > limitMB * 1048576L)
                throw new InvalidDataException("文档数据超出可预览大小。");
            byte[] bytes = new byte[stat.cbSize];
            var count = Marshal.AllocHGlobal(4);
            try
            {
                input.Read(bytes, bytes.Length, count);
                if (Marshal.ReadInt32(count) != bytes.Length) throw new EndOfStreamException();
            }
            finally { Marshal.FreeHGlobal(count); }
            return bytes;
        }
        finally { Marshal.ReleaseComObject(input); }
    }

    public void Dispose()
    {
        if (storage != null) Marshal.ReleaseComObject(storage);
        storage = null;
    }

    // Word 6/95 stores the main story directly. Word 97+ maps character
    // positions to ANSI or UTF-16 pieces in the CLX table.
    public static string WordText(string path)
    {
        using (var file = new OfficeStorage(path))
        {
            byte[] b = file.Read("WordDocument", 96);
            if (b.Length < 56) throw new InvalidDataException("旧版 Word 正文不完整。");
            int flags = BitConverter.ToUInt16(b, 10);
            if ((flags & 0x8100) != 0) throw new InvalidDataException("暂不支持加密的 Word 文档。");
            int lang = BitConverter.ToUInt16(b, 6);
            Encoding ansi;
            try { ansi = Encoding.GetEncoding(CultureInfo.GetCultureInfo(lang).TextInfo.ANSICodePage); }
            catch (ArgumentException) { ansi = Encoding.Default; }
            string text;
            if (BitConverter.ToUInt16(b, 2) < 0xC1)
            {
                int start = BitConverter.ToInt32(b, 24), end = BitConverter.ToInt32(b, 28);
                int chars = BitConverter.ToInt32(b, 52);
                if (start < 0 || start >= end || end > b.Length || (flags & 4) != 0)
                    throw new InvalidDataException("无法直接读取分段存储的旧版 Word 正文。");
                bool wide = chars > 0 && end - start == chars * 2L && (flags & 0x1000) != 0;
                text = (wide ? Encoding.Unicode : ansi).GetString(b, start, end - start);
            }
            else
            {
                if (b.Length < 426) throw new InvalidDataException("Word 文件头不完整。");
                var table = file.Read((flags & 512) != 0 ? "1Table" : "0Table", 96);
                int n = BitConverter.ToInt32(b, 76), p = BitConverter.ToInt32(b, 418);
                int length = BitConverter.ToInt32(b, 422);
                if (p < 0 || length < 9 || p > table.Length - length || n < 0 || n > 32000000)
                    throw new InvalidDataException("Word 正文索引无效。");
                int limit = p + length;
                while (p <= limit - 3 && table[p] == 1) p += 3 + BitConverter.ToUInt16(table, p + 1);
                if (p > limit - 9 || table[p] != 2) throw new InvalidDataException("Word 分段表无效。");
                int bytes = BitConverter.ToInt32(table, p + 1);
                p += 5;
                if (bytes < 4 || bytes > limit - p || (bytes - 4) % 12 != 0)
                    throw new InvalidDataException("Word 分段表损坏。");
                int pieces = (bytes - 4) / 12;
                var result = new StringBuilder();
                for (int i = 0; i < pieces && result.Length < n; i++)
                {
                    int start = BitConverter.ToInt32(table, p + i * 4);
                    int end = Math.Min(n, BitConverter.ToInt32(table, p + i * 4 + 4));
                    if (start < 0 || start > end || end - start > n - result.Length)
                        throw new InvalidDataException("Word 字符位置无效。");
                    int fc = BitConverter.ToInt32(table, p + 4 * (pieces + 1) + 8 * i + 2);
                    bool compressed = (fc & 0x40000000) != 0;
                    int offset = (fc & 0x3fffffff) / (compressed ? 2 : 1);
                    int size = (end - start) * (compressed ? 1 : 2);
                    if (offset > b.Length - size) throw new InvalidDataException("Word 正文缺失。");
                    result.Append((compressed ? Encoding.GetEncoding(1252) : Encoding.Unicode).GetString(b, offset, size));
                }
                text = result.ToString();
            }
            var output = new StringBuilder();
            int skip = 0;
            foreach (char c in text)
            {
                if (c == 19) skip++;
                else if (c == 20 || c == 21) skip = Math.Max(0, skip - 1);
                else if (skip == 0)
                {
                    if (c == '\r' || c == '\v' || c == '\f') output.Append('\n');
                    else if (c == '\a' || c == '\t') output.Append('\t');
                    else if (c >= ' ') output.Append(c);
                }
            }
            return output.ToString().Trim();
        }
    }
}
