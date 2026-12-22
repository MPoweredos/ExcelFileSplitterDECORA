using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelFileSplitter.Interop;

public sealed record ConnectionFacts(
    bool IsMashupQuery, bool InModel, int? OutputRanges, bool FeedsPivotCache, bool RefreshesWithRefreshAll);

/// <summary>
/// Zapytania Power Query „tylko połączenie” (bez tabeli w arkuszu i bez modelu) „Odśwież wszystko” i tak
/// przelicza, choć ich wynik nigdzie nie trafia - a często sięgają przy tym do oryginalnych plików źródłowych.
/// Zapytania, które z nich korzystają, przeliczają je same, więc wyłączenie ich z „Odśwież wszystko” niczego
/// nie zmienia w danych.
/// </summary>
public static class ConnectionOnlyQueries
{
    public static bool ShouldSkip(ConnectionFacts facts) =>
        facts.IsMashupQuery
        && !facts.InModel
        && facts.OutputRanges == 0
        && !facts.FeedsPivotCache
        && facts.RefreshesWithRefreshAll;

    public static List<string> ExcludeFromRefreshAll(Excel.Workbook workbook)
    {
        // Pytania idą od tych, na które każde połączenie odpowiada bez błędu. Na pytanie, które go nie dotyczy,
        // Excel odpowiada błędem; .NET zgłasza wtedy i łapie wyjątek, a pod debugerem każdy taki wyjątek kosztuje.
        HashSet<string>? pivotSources = null;
        HashSet<string>? sheetOutputs = null;
        bool sheetOutputsRead = false;

        var skipped = new List<string>();
        foreach (Excel.WorkbookConnection connection in workbook.Connections)
        {
            if (!IsMashupQuery(connection)) continue;
            if (Com.Or(() => connection.InModel, true)) continue;
            if (!Com.Or(() => connection.RefreshWithRefreshAll, false)) continue;

            string name = Com.Or(() => connection.Name, "");
            if (name.Length == 0) continue;

            pivotSources ??= PivotCacheConnections(workbook);

            int? ranges = Com.Or<int?>(() => connection.Ranges.Count, null);
            if (ranges is null)
            {
                if (!sheetOutputsRead)
                {
                    sheetOutputs = SheetOutputConnections(workbook);
                    sheetOutputsRead = true;
                }

                if (sheetOutputs is not null) ranges = sheetOutputs.Contains(name) ? 1 : 0;
            }

            var facts = new ConnectionFacts(
                IsMashupQuery: true,
                InModel: false,
                OutputRanges: ranges,
                FeedsPivotCache: pivotSources.Contains(name),
                RefreshesWithRefreshAll: true);

            if (ShouldSkip(facts) && Com.Try(() => connection.RefreshWithRefreshAll = false))
                skipped.Add(QueryName(name));
        }

        return skipped;
    }

    public static string Describe(IReadOnlyCollection<string> skipped) =>
        $"„Odśwież wszystko” pomija zapytania tylko z połączeniem ({string.Join(", ", skipped)}) - ich wynik " +
        "nie trafia ani do arkusza, ani do modelu, a zapytania, które z nich korzystają, i tak przeliczają je same";

    private static string QueryName(string connectionName) =>
        connectionName.StartsWith("Query - ", StringComparison.Ordinal) ? connectionName["Query - ".Length..] : connectionName;

    private static bool IsMashupQuery(Excel.WorkbookConnection connection) =>
        Com.Or(() => connection.Type, Excel.XlConnectionType.xlConnectionTypeNOSOURCE)
            == Excel.XlConnectionType.xlConnectionTypeOLEDB
        && (Com.Or(() => Convert.ToString(connection.OLEDBConnection.Connection), null) ?? "")
            .Contains("Microsoft.Mashup.OleDb", StringComparison.OrdinalIgnoreCase);

    private static HashSet<string> PivotCacheConnections(Excel.Workbook workbook)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        Com.Try(() =>
        {
            foreach (Excel.PivotCache cache in workbook.PivotCaches())
            {
                string? name = Com.Or<string?>(() => cache.WorkbookConnection.Name, null);
                if (name is not null) names.Add(name);
            }
        });
        return names;
    }

    private static HashSet<string>? SheetOutputConnections(Excel.Workbook workbook)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        bool listed = Com.Try(() =>
        {
            foreach (Excel.Worksheet sheet in workbook.Worksheets)
            {
                foreach (Excel.ListObject table in sheet.ListObjects)
                {
                    // Zwykła tabela (np. Params) nie ma zapytania - pytanie o nie skończyłoby się błędem.
                    if (Com.Or(() => table.SourceType, Excel.XlListObjectSourceType.xlSrcExternal)
                        == Excel.XlListObjectSourceType.xlSrcRange)
                        continue;

                    string? name = Com.Or<string?>(() => table.QueryTable.WorkbookConnection.Name, null);
                    if (name is not null) names.Add(name);
                }

                foreach (Excel.QueryTable queryTable in sheet.QueryTables)
                {
                    string? name = Com.Or<string?>(() => queryTable.WorkbookConnection.Name, null);
                    if (name is not null) names.Add(name);
                }
            }
        });
        return listed ? names : null;
    }
}
