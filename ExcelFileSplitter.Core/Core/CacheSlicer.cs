using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;

namespace ExcelFileSplitter.Core;

public sealed record SlicedTable(string Name, long? KeptRows, long? AllRows, string? WholeBecause)
{
    public bool IsWhole => KeptRows is null;

    public string Describe() => IsWhole
        ? $"{Name} w całości ({WholeBecause})"
        : $"{Name} {KeptRows:N0} z {AllRows:N0} wierszy";
}

public sealed record CacheSlice(string Folder, IReadOnlyList<SlicedTable> Tables)
{
    public string Describe() => string.Join("; ", Tables.Select(table => table.Describe()));
}

public sealed class CacheSliceException(string message) : Exception(message);

/// <summary>
/// Tnie cache CSV na odbiorcę: w osobnym folderze zostawia z każdej tabeli tylko wiersze, które mogą
/// przejść filtr wstrzyknięty do zapytania przez <see cref="WorkbookPreparer"/>. Porównanie jest celowo
/// luźniejsze niż w M (bez wielkości liter, bez spacji na brzegach, liczby po wartości), więc wycinek jest
/// zawsze nadzbiorem tego, co zostawi filtr. Filtr w M nadal działa na wycinku i to on decyduje o zawartości
/// pliku - wycinek tylko zmniejsza to, co Power Query musi przeczytać. Gdy czegoś nie da się rozstrzygnąć
/// na pewno, tabela idzie w całości.
/// </summary>
public sealed class CacheSlicer : IDisposable
{
    public const string RootFolderName = "_wycinki_odbiorcow";

    private const int MaxKeyChainDepth = 8;

    private readonly PowerPivotOptions _options;
    private readonly string _cacheFolder;
    private readonly string _root;
    private readonly object _gate = new();
    private readonly HashSet<string> _inUse = new(StringComparer.Ordinal);
    private readonly HashSet<string> _released = new(StringComparer.Ordinal);

    /// <summary>Do testów: jak kasować folder wycinka.</summary>
    internal Action<string> DeleteDirectory { get; set; } = path => Directory.Delete(path, recursive: true);

    public CacheSlicer(PowerPivotOptions options, string cacheFolder)
    {
        _options = options;
        _cacheFolder = Path.GetFullPath(cacheFolder);
        _root = Path.Combine(_cacheFolder, RootFolderName);
    }

    /// <summary>Pliki cache, z których czyta podział.</summary>
    internal static List<string> FilesOf(PowerPivotOptions options) => options.Queries
        .Where(query => query.Cache)
        .Select(query => query.Name)
        .Distinct(StringComparer.OrdinalIgnoreCase)
        .SelectMany(name => new[] { name + ".csv", name + ".types.csv" })
        .ToList();

    public static string SplitValueFor(IEnumerable<string> values) => string.Join("\n", values);

    public CacheSlice Create(string splitValue)
    {
        List<QuerySpec> cached = _options.Queries
            .Where(query => query.Cache)
            .DistinctBy(query => query.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (cached.Count == 0) throw new CacheSliceException("żadne zapytanie nie czyta z cache");

        foreach (QuerySpec query in cached)
        {
            if (query.Name.Length == 0 || query.Name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new CacheSliceException($"nazwa zapytania '{query.Name}' nie nadaje się na nazwę pliku");
            if (!File.Exists(CsvPath(_cacheFolder, query.Name)) || !File.Exists(TypesPath(_cacheFolder, query.Name)))
                throw new CacheSliceException($"w cache nie ma plików tabeli '{query.Name}'");
        }

        string folder = Path.Combine(_root, Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        lock (_gate) _inUse.Add(folder);

        try
        {
            var run = new Run(this, splitValue);
            var tables = new List<SlicedTable>();
            foreach (QuerySpec query in cached)
            {
                File.Copy(TypesPath(_cacheFolder, query.Name), TypesPath(folder, query.Name), overwrite: true);
                tables.Add(run.Write(query, CsvPath(_cacheFolder, query.Name), CsvPath(folder, query.Name)));
            }

            return new CacheSlice(folder + Path.DirectorySeparatorChar, tables);
        }
        catch
        {
            Delete(folder);
            throw;
        }
    }

    /// <summary>
    /// Oddaje wycinek: plik, który z niego czytał, jest gotowy. Kasuje go od razu, a jeśli się nie da (np. Power
    /// Query trzyma jeszcze plik), zostawia go dla <see cref="DeleteLeftovers"/>. Wycinków w użyciu nie rusza nic
    /// poza tą metodą i <see cref="Dispose"/> - przy kilku plikach naraz inne pliki właśnie z nich czytają.
    /// </summary>
    public bool Delete(string folder)
    {
        string path = Path.TrimEndingDirectorySeparator(folder);
        lock (_gate)
        {
            _inUse.Remove(path);
            _released.Add(path);
        }

        return TryDelete(path);
    }

    /// <summary>
    /// Kasuje oddane wycinki, których nie dało się skasować wcześniej. Zwraca, ile ich zostało.
    /// </summary>
    public int DeleteLeftovers()
    {
        List<string> leftovers;
        lock (_gate) leftovers = [.. _released];

        foreach (string folder in leftovers) TryDelete(folder);

        lock (_gate) return _released.Count;
    }

    public void Dispose()
    {
        List<string> all;
        lock (_gate) all = [.. _inUse, .. _released];

        foreach (string folder in all) TryDelete(folder);

        try
        {
            if (Directory.Exists(_root) && !Directory.EnumerateFileSystemEntries(_root).Any()) Directory.Delete(_root);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
        }
    }

    private bool TryDelete(string path)
    {
        try
        {
            if (Directory.Exists(path)) DeleteDirectory(path);
            lock (_gate)
            {
                _inUse.Remove(path);
                _released.Remove(path);
            }

            return true;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    private static string CsvPath(string folder, string table) => Path.Combine(folder, table + ".csv");

    private static string TypesPath(string folder, string table) => Path.Combine(folder, table + ".types.csv");

    private QuerySpec? Spec(string name) =>
        _options.Queries.FirstOrDefault(query => string.Equals(query.Name, name, StringComparison.OrdinalIgnoreCase));

    private abstract record RowFilter;

    private sealed record WholeTable(string Because) : RowFilter;

    private sealed record ValueFilter(string Column, HashSet<string> Values) : RowFilter;

    private sealed record KeyFilter(string Column, HashSet<string> Keys) : RowFilter;

    private sealed class GiveUp(string because) : Exception(because);

    private sealed class Run(CacheSlicer slicer, string splitValue)
    {
        private readonly Dictionary<string, HashSet<string>?> _keys = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, TableFile> _files = new(StringComparer.OrdinalIgnoreCase);

        private readonly HashSet<string> _values = new(
            splitValue.Replace("\r", "").Split('\n').Select(value => value.Trim()), StringComparer.OrdinalIgnoreCase);

        public SlicedTable Write(QuerySpec query, string source, string target)
        {
            RowFilter filter = FilterFor(query, depth: 0);
            if (filter is WholeTable whole) return LinkWhole(query.Name, source, target, whole.Because);

            try
            {
                TableFile file = File(query.Name);
                (string column, Func<string, bool> keeps) = Matcher(file, filter);
                int index = file.IndexOf(column) ?? throw new GiveUp($"w cache nie ma kolumny '{column}'");

                long kept = 0, all = 0;
                using (var reader = Open(source))
                using (var writer = new StreamWriter(target, false, new UTF8Encoding(true), 1 << 16))
                {
                    var records = new CsvRecordReader(reader);
                    string header = records.Next() ?? throw new GiveUp("pusty plik cache");
                    writer.Write(header);
                    writer.Write("\r\n");

                    while (records.Next() is { } record)
                    {
                        all++;
                        if (!keeps(CsvFields.Get(record, index))) continue;
                        kept++;
                        writer.Write(record);
                        writer.Write("\r\n");
                    }
                }

                return new SlicedTable(query.Name, kept, all, null);
            }
            catch (GiveUp giveUp)
            {
                return LinkWhole(query.Name, source, target, giveUp.Message);
            }
        }

        private static SlicedTable LinkWhole(string name, string source, string target, string because)
        {
            if (System.IO.File.Exists(target)) System.IO.File.Delete(target);
            if (!(OperatingSystem.IsWindows() && CreateHardLink(target, source, IntPtr.Zero)))
                System.IO.File.Copy(source, target, overwrite: true);
            return new SlicedTable(name, null, null, because);
        }

        private RowFilter FilterFor(QuerySpec query, int depth)
        {
            if (string.IsNullOrWhiteSpace(query.FilterColumn)) return new WholeTable("bez filtra");
            if (splitValue == slicer._options.AllValuesToken) return new WholeTable("wszystkie wartości");
            if (query.KeyFrom is null) return new ValueFilter(query.FilterColumn, _values);

            QuerySpec? dimension = slicer.Spec(query.KeyFrom.Query);
            if (dimension is null)
                return new WholeTable($"klucze bierze z '{query.KeyFrom.Query}', którego nie ma w Queries");
            if (!dimension.Cache)
                return new WholeTable($"klucze bierze z '{dimension.Name}', które czyta ze źródła, nie z cache");
            if (depth >= MaxKeyChainDepth) return new WholeTable("zbyt długi łańcuch KeyFrom");

            HashSet<string>? keys = KeysOf(dimension, query.KeyFrom.Column, depth + 1, out string? because);
            return keys is null ? new WholeTable(because!) : new KeyFilter(query.FilterColumn, keys);
        }

        private HashSet<string>? KeysOf(QuerySpec dimension, string column, int depth, out string? because)
        {
            string memo = dimension.Name + "\u0001" + column;
            because = $"nie da się ustalić kluczy '{dimension.Name}'[{column}]";
            if (_keys.TryGetValue(memo, out HashSet<string>? known)) return known;

            HashSet<string>? keys;
            try
            {
                keys = ReadKeys(dimension, column, depth);
            }
            catch (GiveUp giveUp)
            {
                because = giveUp.Message;
                keys = null;
            }

            _keys[memo] = keys;
            return keys;
        }

        private HashSet<string> ReadKeys(QuerySpec dimension, string column, int depth)
        {
            if (!System.IO.File.Exists(CsvPath(slicer._cacheFolder, dimension.Name)))
                throw new GiveUp($"w cache nie ma tabeli '{dimension.Name}'");

            TableFile file = File(dimension.Name);
            int keyIndex = file.IndexOf(column) ?? throw new GiveUp($"'{dimension.Name}' nie ma kolumny '{column}'");
            KeyKind kind = file.KindOf(column) ?? throw new GiveUp($"typ kolumny '{dimension.Name}'[{column}] nie nadaje się na klucz");

            RowFilter filter = FilterFor(dimension, depth);
            Func<string, bool>? keeps = null;
            int filterIndex = -1;
            if (filter is not WholeTable)
            {
                (string filterColumn, keeps) = Matcher(file, filter);
                filterIndex = file.IndexOf(filterColumn) ?? throw new GiveUp($"'{dimension.Name}' nie ma kolumny '{filterColumn}'");
            }

            var keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using var reader = Open(CsvPath(slicer._cacheFolder, dimension.Name));
            var records = new CsvRecordReader(reader);
            if (records.Next() is null) return keys;

            while (records.Next() is { } record)
            {
                if (keeps is not null && !keeps(CsvFields.Get(record, filterIndex))) continue;
                keys.Add(CanonicalKey(kind, CsvFields.Get(record, keyIndex))
                         ?? throw new GiveUp($"'{dimension.Name}'[{column}] ma wartości, których nie da się porównać na pewno"));
            }

            return keys;
        }

        private static (string Column, Func<string, bool> Keeps) Matcher(TableFile file, RowFilter filter) => filter switch
        {
            ValueFilter value => (value.Column, raw => value.Values.Contains(raw.Trim())),
            KeyFilter key => (key.Column, KeyMatcher(file, key)),
            _ => throw new GiveUp("nieznany rodzaj filtra"),
        };

        private static Func<string, bool> KeyMatcher(TableFile file, KeyFilter filter)
        {
            KeyKind kind = file.KindOf(filter.Column)
                           ?? throw new GiveUp($"typ kolumny '{file.Name}'[{filter.Column}] nie nadaje się na klucz");
            return raw => filter.Keys.Contains(
                CanonicalKey(kind, raw) ?? throw new GiveUp($"'{file.Name}'[{filter.Column}] ma wartości, których nie da się porównać na pewno"));
        }

        private TableFile File(string table)
        {
            if (_files.TryGetValue(table, out TableFile? known)) return known;
            TableFile file = TableFile.Read(table, CsvPath(slicer._cacheFolder, table), TypesPath(slicer._cacheFolder, table));
            _files[table] = file;
            return file;
        }
    }

    private static StreamReader Open(string path) =>
        new(path, new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true, bufferSize: 1 << 16);

    private enum KeyKind { Text, Number, Integer, Date, Logical }

    private sealed record TableFile(string Name, List<string> Columns, Dictionary<string, string> Types)
    {
        public static TableFile Read(string name, string csvPath, string typesPath)
        {
            List<string> columns;
            using (var reader = Open(csvPath))
                columns = new CsvRecordReader(reader).Next() is { } header ? CsvFields.Split(header) : [];

            var types = new Dictionary<string, string>(StringComparer.Ordinal);
            using (var reader = Open(typesPath))
            {
                var records = new CsvRecordReader(reader);
                records.Next();
                while (records.Next() is { } record)
                {
                    List<string> fields = CsvFields.Split(record);
                    if (fields.Count >= 2) types.TryAdd(fields[0], fields[1].Trim());
                }
            }

            return new TableFile(name, columns, types);
        }

        public int? IndexOf(string column)
        {
            int index = Columns.IndexOf(column);
            return index < 0 ? null : index;
        }

        public KeyKind? KindOf(string column) =>
            Types.TryGetValue(column, out string? type)
                ? type.ToLowerInvariant() switch
                {
                    "text" => KeyKind.Text,
                    "int" => KeyKind.Integer,
                    "number" => KeyKind.Number,
                    "date" or "datetime" => KeyKind.Date,
                    "logical" => KeyKind.Logical,
                    _ => null,
                }
                : null;
    }

    /// <summary>
    /// Postać klucza do porównań: dwie wartości, które M uzna za równe po nadaniu typów z pliku .types.csv,
    /// zawsze dają tę samą postać (bywa też odwrotnie - to tylko poszerza wycinek). null = nie da się tego
    /// zagwarantować, więc tabela pójdzie w całości.
    /// </summary>
    private static string? CanonicalKey(KeyKind kind, string raw)
    {
        string value = raw.Trim();
        if (value.Length == 0) return "";

        switch (kind)
        {
            case KeyKind.Number or KeyKind.Integer:
                if (!double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture,
                        out double number) || double.IsNaN(number) || double.IsInfinity(number))
                    return "t:" + value;
                if (kind == KeyKind.Integer && number != Math.Floor(number)) return null;
                if (number == 0) number = 0;
                return "n:" + number.ToString("R", CultureInfo.InvariantCulture);

            case KeyKind.Date:
                return DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)
                    ? "d:" + date.Date.ToString("yyyyMMdd", CultureInfo.InvariantCulture)
                    : "t:" + value;

            case KeyKind.Logical:
                return bool.TryParse(value, out bool flag) ? (flag ? "b:1" : "b:0") : "t:" + value;

            default:
                return "t:" + value;
        }
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CreateHardLink(string fileName, string existingFileName, IntPtr securityAttributes);
}
