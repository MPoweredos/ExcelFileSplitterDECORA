namespace ExcelFileSplitter.Core;

/// <summary>Powiązanie w modelu: wiele wierszy <c>ForeignTable</c> wskazuje jeden wiersz <c>PrimaryTable</c>.</summary>
public sealed record ModelRelation(
    string ForeignTable, string ForeignColumn, string PrimaryTable, string PrimaryColumn, bool IsActive = true);

public sealed record ReportQuery(
    string Name, string Code, IReadOnlyList<string>? Columns = null, IReadOnlySet<string>? NotText = null,
    IReadOnlySet<string>? Dates = null);

/// <summary>Tabela, która trafia do pliku odbiorcy: z modelu danych albo wczytana zapytaniem do arkusza.</summary>
/// <param name="Query">Zapytanie, które ją wypełnia; null = nie pochodzi z Power Query.</param>
public sealed record ReportTable(string Name, string? Query, IReadOnlyList<ModelColumn> Columns, long Rows)
{
    public bool InModel { get; init; } = true;

    /// <summary>Arkusz, w którym stoi tabela wczytana zapytaniem.</summary>
    public string? Sheet { get; init; }

    /// <summary>Czy „Odśwież wszystko” ją odświeża. Filtr działa dopiero przy odświeżeniu.</summary>
    public bool Refreshes { get; init; } = true;
}

/// <summary>Wszystko, co trzeba wiedzieć o raporcie, żeby ułożyć filtry.</summary>
/// <param name="Relations">Null = nie udało się ich odczytać; pusta lista = model nie ma powiązań.</param>
public sealed record ModelFacts(
    IReadOnlyList<ReportTable> Tables,
    IReadOnlyList<ModelRelation>? Relations,
    IReadOnlyDictionary<string, ReportQuery> Queries)
{
    public ReportTable? Table(string? name) =>
        Tables.FirstOrDefault(table => table.InModel && Same(table.Name, name))
        ?? Tables.FirstOrDefault(table => Same(table.Name, name));

    public ReportTable? TableOfQuery(string? query) =>
        Tables.FirstOrDefault(table => table.Query is not null && Same(table.Query, query));

    /// <summary>Kolumny, po których da się filtrować w Power Query: bez liczonych w modelu i przemianowanych w nim.</summary>
    public List<string> FilterableColumns(ReportTable table) =>
        table.Columns.Where(column => WhyNotFilterable(table, column) is null).Select(column => column.Name).ToList();

    public bool CanFilterBy(ReportTable table, string column) =>
        table.Columns.Any(known => Same(known.Name, column) && WhyNotFilterable(table, known) is null);

    public string? WhyNotFilterable(ReportTable table, ModelColumn column)
    {
        if (column.IsCalculated) return $"kolumnę [{column.Name}] liczy model, a filtr działa wcześniej, w Power Query";

        IReadOnlyList<string>? output = QueryOf(table)?.Columns;
        return output is null || output.Contains(column.Name, StringComparer.OrdinalIgnoreCase)
            ? null
            : $"kolumny [{column.Name}] nie ma w zapytaniu '{table.Query}' - w modelu nazywa się inaczej niż w Power Query";
    }

    /// <summary>Filtr porównuje tekst z tekstem, więc w kolumnie z liczbami albo datami nie znalazłby nic.</summary>
    public bool IsKnownNotText(ReportTable table, string column) => QueryOf(table)?.NotText?.Contains(column) == true;

    public bool IsKnownDate(ReportTable table, string column) => QueryOf(table)?.Dates?.Contains(column) == true;

    public ReportQuery? QueryOf(ReportTable table) =>
        table.Query is not null && Queries.TryGetValue(table.Query, out ReportQuery? query) ? query : null;

    internal static bool Same(string? one, string? other) =>
        string.Equals(one?.Trim(), other?.Trim(), StringComparison.OrdinalIgnoreCase);
}
