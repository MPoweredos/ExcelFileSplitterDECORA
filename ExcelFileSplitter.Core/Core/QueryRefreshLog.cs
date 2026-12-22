using System.Globalization;

namespace ExcelFileSplitter.Core;

public sealed record QueryFill(string Query, DateTime? LastFilledUtc, long? Rows);

public static class QueryRefreshLog
{
    public static Dictionary<string, QueryFill>? Read(string packagePath) =>
        MashupPackage.Find(packagePath) is { } mashup ? ReadMetadata(mashup) : null;

    public static List<QueryFill> NotRefreshed(
        IReadOnlyDictionary<string, QueryFill> fills, IEnumerable<string> queries, DateTime refreshStartedUtc)
    {
        DateTime threshold = RefreshClock.Threshold(refreshStartedUtc);
        var stale = new List<QueryFill>();
        foreach (string query in queries)
        {
            QueryFill fill = fills.TryGetValue(query, out QueryFill? found) ? found : new QueryFill(query, null, null);
            if (fill.LastFilledUtc is null || fill.LastFilledUtc.Value < threshold) stale.Add(fill);
        }
        return stale;
    }

    public static Dictionary<string, QueryFill> ReadMetadata(byte[] mashup)
    {
        var fills = new Dictionary<string, QueryFill>(StringComparer.OrdinalIgnoreCase);
        foreach ((string query, Dictionary<string, string> entries) in MashupPackage.ReadQueries(mashup))
            fills[query] = new QueryFill(query, DateOf(entries, "FillLastUpdated"), NumberOf(entries, "FillCount"));
        return fills;
    }

    private static DateTime? DateOf(Dictionary<string, string> entries, string type) =>
        entries.TryGetValue(type, out string? value) && value.StartsWith('d')
        && DateTime.TryParse(value[1..], CultureInfo.InvariantCulture,
            DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out DateTime date)
            ? DateTime.SpecifyKind(date, DateTimeKind.Utc)
            : null;

    private static long? NumberOf(Dictionary<string, string> entries, string type) =>
        entries.TryGetValue(type, out string? value) && value.StartsWith('l')
        && long.TryParse(value[1..], NumberStyles.Integer, CultureInfo.InvariantCulture, out long number)
            ? number
            : null;
}
