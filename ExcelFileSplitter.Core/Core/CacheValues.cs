using System.Text;

namespace ExcelFileSplitter.Core;

/// <summary>Kto jest w danych, z których powstaną pliki.</summary>
/// <param name="Keys">Wartości kolumny podziału i liczba ich wierszy.</param>
/// <param name="RowsWithoutValue">Wiersze z pustą kolumną podziału - nie należą do nikogo.</param>
/// <param name="OtherSpellings">
/// Ta sama wartość zapisana inaczej (spacja na brzegu, inna wielkość liter). Filtr w Power Query porównuje znak
/// w znak, więc takich wierszy nie znajdzie.
/// </param>
public sealed record CachedSplitColumn(
    string Table, string Column, List<SplitKeyCount> Keys, long RowsWithoutValue,
    List<(string Value, long Rows)> OtherSpellings, DateTime BuiltAt)
{
    /// <summary>Kto należy do którego pliku zbiorczego według kolumny z reguły.</summary>
    public KeyGrouping? Grouping { get; init; }

    /// <summary>Wiersze tabeli podziału, które nie trafią do nikogo, choć nikt tak nie zdecydował.</summary>
    public List<string> LeftOut()
    {
        var left = new List<string>();

        if (RowsWithoutValue > 0)
            left.Add($"w tabeli '{Table}' kolumna '{Column}' bywa pusta ({RowsWithoutValue.Rows()}) - te dane nie mają " +
                     "odbiorcy, więc nie będzie ich w żadnym pliku");

        if (OtherSpellings.Count > 0)
            left.Add("ta sama wartość jest w danych zapisana na kilka sposobów (spacja na brzegu albo inna wielkość liter), " +
                     "a filtr znajdzie tylko jeden. Do żadnego pliku nie trafią: " +
                     string.Join(", ", OtherSpellings.Select(other => $"'{other.Value}' ({other.Rows.Rows()})")) +
                     ". Ujednolij zapis w Power Query i zbuduj cache od nowa");
        return left;
    }
}

/// <summary>
/// Czyta odbiorców z cache, czyli dokładnie z tych danych, z których powstaną pliki. Model zapisany w raporcie
/// jest z ostatniego odświeżenia raportu, więc nie ma w nim osób, które doszły w źródłach później.
/// </summary>
public static class CacheValues
{
    /// <summary>Plik cache z tabelą podziału; null = podział nie przeczyta jej z cache.</summary>
    public static string? PathOf(SplitConfig config)
    {
        PowerPivotOptions options = config.PowerPivot;
        if (config.Mode != SplitMode.PowerPivot || !options.UseCache || string.IsNullOrWhiteSpace(options.CacheFolder)
            || string.IsNullOrWhiteSpace(options.SplitTable) || string.IsNullOrWhiteSpace(config.SplitColumn))
            return null;

        QuerySpec? query = options.Queries.FirstOrDefault(spec =>
            string.Equals(spec.Name.Trim(), options.SplitTable.Trim(), StringComparison.OrdinalIgnoreCase));
        if (query is not { Cache: true }) return null;

        string path = Path.Combine(Path.GetFullPath(options.CacheFolder), query.Name.Trim() + ".csv");
        return File.Exists(path) ? path : null;
    }

    /// <summary>Czy lista odczytana wcześniej nadal zgadza się z ustawieniami i z plikiem cache.</summary>
    public static bool IsCurrent(SplitConfig config, CachedSplitColumn read) =>
        PathOf(config) is { } path && File.GetLastWriteTime(path) == read.BuiltAt
        && string.Equals(read.Table.Trim(), config.PowerPivot.SplitTable.Trim(), StringComparison.OrdinalIgnoreCase)
        && string.Equals(read.Column.Trim(), config.SplitColumn.Trim(), StringComparison.OrdinalIgnoreCase);

    /// <summary>Null = listy nie da się wziąć z cache (podział go nie używa albo nie ma w nim tej kolumny).</summary>
    public static CachedSplitColumn? Read(SplitConfig config)
    {
        if (PathOf(config) is not { } path) return null;

        DateTime builtAt = File.GetLastWriteTime(path);
        var counts = new Dictionary<string, long>(StringComparer.Ordinal);
        long empty = 0;
        KeyGrouping? grouping = null;

        using (var reader = new StreamReader(path, new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true, 1 << 16))
        {
            var records = new CsvRecordReader(reader);
            List<string> header = records.Next() is { } first ? CsvFields.Split(first) : [];
            int column = IndexOf(header, config.SplitColumn);
            if (column < 0) return null;

            int groupColumn = config.Rule is { HasCollective: true } rule ? IndexOf(header, rule.CollectiveColumn) : -1;
            GroupingScan? scan = groupColumn < 0 ? null : new GroupingScan([header[groupColumn].Trim()], giveUpOnLongLists: false);

            while (records.Next() is { } record)
            {
                string value = CsvFields.Get(record, column);
                if (string.IsNullOrWhiteSpace(value))
                {
                    empty++;
                    continue;
                }

                counts[value] = counts.GetValueOrDefault(value) + 1;
                scan?.Add(scan.KeyId(SplitKey.Of(value)), 0, CsvFields.Get(record, groupColumn));
            }
            grouping = scan?.Result().Single();
        }

        var keys = new List<SplitKeyCount>();
        var others = new List<(string Value, long Rows)>();
        foreach (var same in counts.GroupBy(entry => SplitKey.Of(entry.Key)))
        {
            // Odbiorca dostaje zapis bez spacji na brzegach, który w danych jest najczęstszy - i tylko ten znajdzie filtr.
            string used = same
                .OrderByDescending(entry => entry.Key.Trim() == entry.Key)
                .ThenByDescending(entry => entry.Value)
                .ThenBy(entry => entry.Key, StringComparer.Ordinal)
                .First().Key.Trim();

            keys.Add(new SplitKeyCount(SplitKey.Of(used), counts.GetValueOrDefault(used)));
            others.AddRange(same.Where(entry => entry.Key != used).Select(entry => (entry.Key, entry.Value)));
        }

        return new CachedSplitColumn(
            config.PowerPivot.SplitTable, config.SplitColumn,
            keys.OrderBy(entry => entry.Display, StringComparer.CurrentCultureIgnoreCase).ToList(),
            empty, others, builtAt) { Grouping = grouping };
    }

    /// <summary>Wszystkie kolumny tabeli podziału, według których można by łączyć odbiorców. Pusto = nie ma cache.</summary>
    public static List<KeyGrouping> ReadGroupings(SplitConfig config)
    {
        if (PathOf(config) is not { } path) return [];

        using var reader = new StreamReader(path, new UTF8Encoding(false), detectEncodingFromByteOrderMarks: true, 1 << 16);
        var records = new CsvRecordReader(reader);
        List<string> header = records.Next() is { } first ? CsvFields.Split(first) : [];
        int split = IndexOf(header, config.SplitColumn);
        if (split < 0) return [];

        var scan = new GroupingScan(header.Select(name => name.Trim()).ToList(), giveUpOnLongLists: true);
        var ids = new Dictionary<string, int>(StringComparer.Ordinal);

        while (records.Next() is { } record)
        {
            List<string> fields = CsvFields.Split(record);
            string value = split < fields.Count ? fields[split] : "";
            if (string.IsNullOrWhiteSpace(value)) continue;

            if (!ids.TryGetValue(value, out int id)) ids.Add(value, id = scan.KeyId(SplitKey.Of(value)));
            for (int column = 0; column < Math.Min(fields.Count, header.Count); column++)
                if (column != split) scan.Add(id, column, fields[column]);
        }
        return scan.Result();
    }

    /// <summary>To samo, ale kłopot z plikiem kończy się wpisem w logu, a nie błędem.</summary>
    public static CachedSplitColumn? Read(SplitConfig config, IProgressReporter reporter)
    {
        try
        {
            return Read(config);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException
                                              or NotSupportedException)
        {
            reporter.Warning($"nie udało się odczytać odbiorców z cache: {exception.Message.Trim()}");
            return null;
        }
    }

    /// <summary>Co powiedzieć, gdy lista odbiorców pochodzi z modelu zapisanego w raporcie, a nie z cache.</summary>
    public static string NotFresh(SplitConfig config) =>
        "lista odbiorców pochodzi z modelu zapisanego w raporcie, bo " +
        (config.PowerPivot.UseCache ? $"nie da się jej odczytać z cache tabeli '{config.PowerPivot.SplitTable}'" : "podział nie czyta z cache") +
        ". Kto doszedł w źródłach po ostatnim odświeżeniu raportu, nie dostanie pliku i program tego nie zauważy - " +
        "odśwież i zapisz raport przed podziałem albo dziel z cache";

    private static int IndexOf(List<string> columns, string wanted) =>
        columns.FindIndex(column => string.Equals(column.Trim(), wanted.Trim(), StringComparison.OrdinalIgnoreCase));
}

/// <summary>Różnica między odbiorcami w modelu raportu a odbiorcami w świeżych danych.</summary>
public sealed record SplitValueChanges(List<SplitKey> Added, List<SplitKey> Gone)
{
    public static SplitValueChanges Between(IEnumerable<SplitKey> before, IEnumerable<SplitKey> now)
    {
        List<SplitKey> old = before.Distinct().ToList(), fresh = now.Distinct().ToList();

        // Pusta lista z raportu znaczy, że nie dało się jej odczytać, a nie że wszyscy są nowi.
        return old.Count == 0
            ? new SplitValueChanges([], [])
            : new SplitValueChanges(fresh.Except(old).ToList(), old.Except(fresh).ToList());
    }

    public string? Describe()
    {
        var parts = new List<string>();
        if (Added.Count > 0) parts.Add($"doszło {Added.Count}: {Names(Added)}");
        if (Gone.Count > 0) parts.Add($"ubyło {Gone.Count}: {Names(Gone)}");
        return parts.Count == 0 ? null : "w porównaniu z modelem zapisanym w raporcie " + string.Join("; ", parts);
    }

    /// <summary>Krótka lista nazw: przy długiej pierwsze i liczba pozostałych.</summary>
    public static string Names(IReadOnlyCollection<SplitKey> keys, int shown = 8) =>
        string.Join(", ", keys.Take(shown).Select(key => key.Display)) +
        (keys.Count > shown ? $" i {keys.Count - shown} inn." : "");
}
