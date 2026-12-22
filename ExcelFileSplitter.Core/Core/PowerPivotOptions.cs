namespace ExcelFileSplitter.Core;

public sealed class PowerPivotOptions
{
    public string PreparedWorkbook { get; set; } = "";

    public string CacheFolder { get; set; } = "";

    public string ConfigSheetName { get; set; } = "_Config";

    public List<QuerySpec> Queries { get; set; } = [];

    /// <summary>Tabele, o których użytkownik potwierdził, że każdy odbiorca może je dostać w całości.</summary>
    public List<string> WholeTables { get; set; } = [];

    public bool UseCache { get; set; }

    public bool SliceCache { get; set; } = true;

    public bool RefreshPivotCaches { get; set; }

    /// <summary>Ile plików odbiorców tworzyć naraz, każdy w osobnym Excelu. 1 = jeden po drugim.</summary>
    public int ParallelFiles { get; set; } = 1;

    public const int MaxParallelFiles = 6;

    /// <summary>
    /// Ile plików po kolei robi jeden Excel, zanim ustąpi nowemu. 1 = każdy plik ma własnego. Działa tylko
    /// z weryfikacją.
    /// </summary>
    public int FilesPerExcel { get; set; } = 1;

    public const int MaxFilesPerExcel = 10;

    public bool CacheSelfCheck { get; set; } = true;

    public string ParamsTable { get; set; } = "Params";

    public string SplitParamName { get; set; } = "SplitValue";
    public string UseCacheParamName { get; set; } = "UseCache";
    public string CachePathParamName { get; set; } = "CachePath";

    public string AllValuesToken { get; set; } = "__ALL__";

    public string SplitTable { get; set; } = "";

    public List<string> CacheTables { get; set; } = [];

    public HashSet<string> NarrowedTables()
    {
        var tables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!string.IsNullOrWhiteSpace(SplitTable)) tables.Add(SplitTable.Trim());

        foreach (QuerySpec query in Queries)
            if (query.KeyFrom is not null || !string.IsNullOrWhiteSpace(query.FilterColumn))
                tables.Add(query.Name.Trim());

        return tables;
    }

    /// <summary>Tabele modelu, które trafią w całości do każdego pliku, choć nikt tego nie potwierdził.</summary>
    public List<string> UnconfirmedWholeTables(IEnumerable<string> modelTables)
    {
        var known = new HashSet<string>(
            WholeTables.Concat(Queries.Select(query => query.Name)).Append(SplitTable).Select(name => name.Trim()),
            StringComparer.OrdinalIgnoreCase);
        return modelTables.Where(table => !known.Contains(table.Trim())).ToList();
    }
}
