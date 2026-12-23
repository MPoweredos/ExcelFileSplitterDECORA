namespace ExcelFileSplitter.Core;

/// <summary>Kiedy ruszyło i kiedy skończyło się „Odśwież wszystko”.</summary>
public readonly record struct RefreshTimes(DateTime Started, DateTime Finished);

/// <summary>Na co poszedł czas odświeżenia: kiedy skończyły się poszczególne tabele, a ile trwało to, co po nich.</summary>
public static class RefreshTimeline
{
    /// <param name="tables">Czas lokalny odświeżenia każdej tabeli, z zapisu Power Query w pliku.</param>
    /// <returns>Null = żadna tabela nie ma daty z tego odświeżenia.</returns>
    public static string? Describe(DateTime started, DateTime finished, IReadOnlyDictionary<string, DateTime?> tables)
    {
        DateTime threshold = RefreshClock.Threshold(started);
        List<(string Name, TimeSpan After)> done = tables
            .Where(table => table.Value is DateTime date && date >= threshold && date <= finished.AddSeconds(1))
            .Select(table => (table.Key, After: Within(table.Value!.Value - started, finished - started)))
            .OrderBy(table => table.After).ThenBy(table => table.Key, StringComparer.CurrentCultureIgnoreCase)
            .ToList();
        if (done.Count == 0) return null;

        TimeSpan first = done[0].After, last = done[^1].After;
        string ready = done.Count > 1 && last - first < TimeSpan.FromSeconds(1.5)
            ? $"wszystkie tabele ({done.Count}) po {Seconds(last)}"
            : string.Join(", ", done.Select(table => $"{table.Name} po {Seconds(table.After)}"));

        return $"dane w modelu gotowe: {ready}; reszta odświeżenia (obliczenia i tabele przestawne): " +
               Seconds(finished - started - last);
    }

    /// <summary>To samo z zapisu odświeżenia, który Power Query zostawia w pliku.</summary>
    public static string? Describe(
        RefreshTimes times, IReadOnlyDictionary<string, QueryFill> fills, IEnumerable<string> tables) =>
        Describe(times.Started, times.Finished, tables
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Where(fills.ContainsKey)
            .ToDictionary(table => table, table => fills[table].LastFilledUtc?.ToLocalTime()));

    private static TimeSpan Within(TimeSpan elapsed, TimeSpan whole) =>
        elapsed < TimeSpan.Zero ? TimeSpan.Zero : elapsed > whole ? whole : elapsed;

    private static string Seconds(TimeSpan elapsed) => $"{Math.Round(elapsed.TotalSeconds):0} s";
}
