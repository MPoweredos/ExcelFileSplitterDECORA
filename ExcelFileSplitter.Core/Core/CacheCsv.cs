using System.Buffers;
using System.Text;

namespace ExcelFileSplitter.Core;

/// <summary>
/// Czyta CSV w formacie zrzutu cache (separator ';', cudzysłowy podwajane, pola w cudzysłowie mogą
/// zawierać ';' i znaki nowej linii). Zwraca surowe rekordy bez końca linii, żeby dało się je przepisać
/// do wycinka znak w znak - Power Query przeczyta wtedy wycinek dokładnie tak jak pełny plik.
/// </summary>
internal sealed class CsvRecordReader
{
    private static readonly SearchValues<char> Specials = SearchValues.Create("\"\r\n");

    private readonly TextReader _reader;
    private readonly char[] _buffer = new char[1 << 16];
    private readonly StringBuilder _record = new();
    private int _length;
    private int _position;
    private bool _skipLineFeed;

    public CsvRecordReader(TextReader reader) => _reader = reader;

    public string? Next()
    {
        _record.Clear();
        bool inQuotes = false;
        bool started = false;

        while (true)
        {
            if (_position >= _length)
            {
                _length = _reader.Read(_buffer, 0, _buffer.Length);
                _position = 0;
                if (_length == 0) return started ? _record.ToString() : null;
            }

            if (_skipLineFeed)
            {
                _skipLineFeed = false;
                if (_buffer[_position] == '\n')
                {
                    _position++;
                    continue;
                }
            }

            started = true;
            ReadOnlySpan<char> rest = _buffer.AsSpan(_position, _length - _position);
            int at = inQuotes ? rest.IndexOf('"') : rest.IndexOfAny(Specials);
            if (at < 0)
            {
                _record.Append(rest);
                _position = _length;
                continue;
            }

            if (rest[at] == '"')
            {
                _record.Append(rest[..(at + 1)]);
                _position += at + 1;
                inQuotes = !inQuotes;
                continue;
            }

            _record.Append(rest[..at]);
            _skipLineFeed = rest[at] == '\r';
            _position += at + 1;
            return _record.ToString();
        }
    }
}

internal static class CsvFields
{
    public const char Delimiter = ';';

    public static List<string> Split(string record, char delimiter = Delimiter)
    {
        var fields = new List<string>();
        int position = 0;
        while (position <= record.Length) fields.Add(Read(record, ref position, delimiter));
        return fields;
    }

    public static string Get(string record, int index)
    {
        int position = 0;
        for (int field = 0; field < index; field++)
        {
            Skip(record, ref position);
            if (position > record.Length) return "";
        }

        return position > record.Length ? "" : Read(record, ref position);
    }

    private static string Read(string record, ref int position, char separator = Delimiter)
    {
        if (position < record.Length && record[position] == '"')
        {
            var value = new StringBuilder();
            int from = position + 1;
            while (true)
            {
                int quote = record.IndexOf('"', from);
                if (quote < 0)
                {
                    value.Append(record, from, record.Length - from);
                    position = record.Length + 1;
                    return value.ToString();
                }

                value.Append(record, from, quote - from);
                if (quote + 1 < record.Length && record[quote + 1] == '"')
                {
                    value.Append('"');
                    from = quote + 2;
                    continue;
                }

                int delimiter = record.IndexOf(separator, quote + 1);
                int end = delimiter < 0 ? record.Length : delimiter;
                value.Append(record, quote + 1, end - quote - 1);
                position = end + 1;
                return value.ToString();
            }
        }

        int next = record.IndexOf(separator, position);
        int stop = next < 0 ? record.Length : next;
        string text = record.Substring(position, stop - position);
        position = stop + 1;
        return text;
    }

    private static void Skip(string record, ref int position)
    {
        if (position < record.Length && record[position] == '"')
        {
            int from = position + 1;
            while (true)
            {
                int quote = record.IndexOf('"', from);
                if (quote < 0)
                {
                    position = record.Length + 1;
                    return;
                }

                if (quote + 1 < record.Length && record[quote + 1] == '"')
                {
                    from = quote + 2;
                    continue;
                }

                int delimiter = record.IndexOf(Delimiter, quote + 1);
                position = delimiter < 0 ? record.Length + 1 : delimiter + 1;
                return;
            }
        }

        int next = record.IndexOf(Delimiter, position);
        position = next < 0 ? record.Length + 1 : next + 1;
    }
}
