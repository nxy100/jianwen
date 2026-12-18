using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

internal sealed class CsvFile
{
    private readonly string text;
    private readonly Encoding encoding;
    private readonly char delimiter;
    private readonly List<int> starts = new List<int>();
    private readonly Dictionary<int, List<string>> edits = new Dictionary<int, List<string>>();
    private readonly string newline;
    private int width, height;

    internal CsvFile(string path)
    {
        byte[] data = File.ReadAllBytes(path);
        encoding = new UTF8Encoding(false, true);
        foreach (var candidate in new Encoding[] { Encoding.UTF8, Encoding.Unicode, Encoding.BigEndianUnicode })
        {
            var marker = candidate.GetPreamble();
            if (!data.Take(marker.Length).SequenceEqual(marker)) continue;
            encoding = candidate;
            text = encoding.GetString(data, marker.Length, data.Length - marker.Length);
            break;
        }
        if (text == null)
        {
            try { text = encoding.GetString(data); }
            catch (DecoderFallbackException)
            {
                encoding = Encoding.GetEncoding(54936, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                text = encoding.GetString(data);
            }
        }
        if (text.IndexOf('\0') >= 0) throw new InvalidDataException("请检查 CSV 文件编码。");
        newline = text.Contains("\r\n") ? "\r\n" : text.Contains("\r") ? "\r" : "\n";
        delimiter = DetectDelimiter();
        int position = 0;
        while (position < text.Length)
        {
            starts.Add(position);
            width = Math.Max(width, ReadRow(ref position, null));
        }
        height = starts.Count;
    }

    private char DetectDelimiter()
    {
        var counts = new Dictionary<char, int> { { ',', 0 }, { ';', 0 }, { '\t', 0 } };
        bool quoted = false;
        foreach (char character in text)
        {
            if (character == '"') quoted = !quoted;
            if (quoted) continue;
            if (character == '\r' || character == '\n') break;
            if (counts.ContainsKey(character)) counts[character]++;
        }
        return counts.OrderByDescending(pair => pair.Value).First().Key;
    }

    private int ReadRow(ref int position, List<string> values)
    {
        int start = position, columns = 0;
        bool quoted = false;
        while (true)
        {
            char current = position < text.Length ? text[position] : '\0';
            if (current == '"' && (quoted || position == start))
            {
                if (quoted && position + 1 < text.Length && text[position + 1] == '"') position++;
                else quoted = !quoted;
            }
            if (current == '\0' && quoted) throw new InvalidDataException("CSV 中存在未闭合的引号。");
            if (!quoted && (current == delimiter || current == '\r' || current == '\n' || current == '\0'))
            {
                if (values != null)
                {
                    string field = text.Substring(start, position - start);
                    if (field.Length >= 2 && field[0] == '"' && field[field.Length - 1] == '"')
                        field = field.Substring(1, field.Length - 2).Replace("\"\"", "\"");
                    values.Add(field);
                }
                columns++;
                if (current == '\0') return columns;
                if (current != delimiter)
                {
                    position++;
                    if (current == '\r' && position < text.Length && text[position] == '\n') position++;
                    return columns;
                }
                start = position + 1;
            }
            position++;
        }
    }

    private List<string> Row(int number)
    {
        List<string> values;
        if (edits.TryGetValue(number, out values)) return values;
        values = new List<string>();
        if (number < starts.Count)
        {
            int position = starts[number];
            ReadRow(ref position, values);
        }
        return values;
    }

    internal void Change(int row, int column, string value)
    {
        var values = Row(row);
        while (values.Count <= column) values.Add("");
        values[column] = value;
        edits[row] = values;
        height = Math.Max(height, row + 1);
        width = Math.Max(width, column + 1);
    }

    internal static string Column(int number)
    {
        string name = "";
        while (number > 0)
        {
            number--;
            name = (char)('A' + number % 26) + name;
            number /= 26;
        }
        return name;
    }

    internal Reply View(int row, int column)
    {
        var cells = new List<object[]>();
        for (int number = row; number < Math.Min(height, row + 200); number++)
        {
            var values = Row(number);
            for (int field = column; field < Math.Min(values.Count, column + 26); field++)
                if (values[field].Length != 0) cells.Add(new object[] { number - row, field - column, values[field], false });
        }
        return new Reply { names = new[] { "CSV" }, cells = cells.ToArray(),
            columns = Enumerable.Range(column + 1, 26).Select(Column).ToArray(),
            extent = height + " 行 × " + width + " 列 · " + encoding.WebName.ToUpperInvariant() };
    }

    private string Quote(string value)
    {
        if (!text.StartsWith("\"") && value.IndexOfAny(new[] { delimiter, '"', '\n', '\r' }) < 0) return value;
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    internal void Save(string path)
    {
        using (var output = new StreamWriter(path, false, encoding))
        {
            int copied = 0;
            foreach (var number in edits.Keys.OrderBy(key => key))
            {
                int start = number < starts.Count ? starts[number] : text.Length;
                output.Write(text.Substring(copied, start - copied));
                if (number >= starts.Count) break;
                copied = number + 1 < starts.Count ? starts[number + 1] : text.Length;
                int end = copied;
                while (end > start && (text[end - 1] == '\r' || text[end - 1] == '\n')) end--;
                output.Write(string.Join(delimiter.ToString(), edits[number].Select(Quote)));
                output.Write(text.Substring(end, copied - end));
            }
            if (height == starts.Count) output.Write(text.Substring(copied));
            else
            {
                bool trailing = text.EndsWith("\n") || text.EndsWith("\r");
                for (int number = starts.Count; number < height; number++)
                {
                    if (number > starts.Count || (number > 0 && !trailing)) output.Write(newline);
                    output.Write(string.Join(delimiter.ToString(), Row(number).Select(Quote)));
                }
                if (trailing) output.Write(newline);
            }
        }
    }
}
