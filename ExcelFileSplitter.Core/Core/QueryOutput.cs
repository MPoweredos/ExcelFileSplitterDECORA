using System.Text.Json;

namespace ExcelFileSplitter.Core;

/// <summary>Co zapytanie oddało przy ostatnim odświeżeniu, według zapisu w skoroszycie.</summary>
/// <param name="LoadedToModel">Czy ładuje się do modelu danych; null = plik tego nie mówi.</param>
/// <param name="Columns">Kolumny wyniku; null = plik ich nie podaje.</param>
/// <param name="NotText">Kolumny, które na pewno nie są tekstem.</param>
public sealed record QueryOutput(
    string Query, bool? LoadedToModel, IReadOnlyList<string>? Columns, IReadOnlySet<string> NotText)
{
    // Oznaczenia typów w zapisie Power Query, które znamy na pewno: liczba całkowita, liczba, data.
    private static readonly byte[] KnownNotText = [3, 5, 9];

    public static Dictionary<string, QueryOutput>? Read(string workbookPath) =>
        MashupPackage.Find(workbookPath) is { } mashup ? ReadMetadata(mashup) : null;

    internal static Dictionary<string, QueryOutput> ReadMetadata(byte[] mashup)
    {
        var outputs = new Dictionary<string, QueryOutput>(StringComparer.OrdinalIgnoreCase);
        foreach ((string query, Dictionary<string, string> entries) in MashupPackage.ReadQueries(mashup))
        {
            List<string>? columns = ColumnsOf(entries);
            outputs[query] = new QueryOutput(
                query,
                entries.TryGetValue("FillToDataModelEnabled", out string? inModel) ? inModel == "l1" : null,
                columns,
                NotTextOf(entries, columns));
        }
        return outputs;
    }

    private static List<string>? ColumnsOf(Dictionary<string, string> entries)
    {
        if (!entries.TryGetValue("FillColumnNames", out string? value) || !value.StartsWith('s')) return null;

        try
        {
            List<string>? columns = JsonSerializer.Deserialize<List<string>>(value[1..]);
            return columns is { Count: > 0 } ? columns : null;
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static HashSet<string> NotTextOf(Dictionary<string, string> entries, List<string>? columns)
    {
        var notText = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (columns is null || !entries.TryGetValue("FillColumnTypes", out string? value) || !value.StartsWith('s')) return notText;

        byte[] types;
        try
        {
            types = Convert.FromBase64String(value[1..]);
        }
        catch (FormatException)
        {
            return notText;
        }

        if (types.Length != columns.Count) return notText;

        for (int i = 0; i < types.Length; i++)
            if (KnownNotText.Contains(types[i])) notText.Add(columns[i]);
        return notText;
    }
}
