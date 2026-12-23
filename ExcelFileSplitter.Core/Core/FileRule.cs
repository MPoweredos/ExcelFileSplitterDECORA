using System.Text.Json.Serialization;

namespace ExcelFileSplitter.Core;

/// <summary>Kilka wartości kolumny łączącej, które mają iść do jednego pliku zbiorczego, np. dwa rejony.</summary>
public sealed class JoinedValues
{
    /// <summary>Trafia do nazwy pliku w miejsce {value}.</summary>
    public string Name { get; set; } = "";

    public List<string> Values { get; set; } = [];

    public bool Includes(string value) => Values.Any(own => Same(own, value));

    internal static bool Same(string one, string other) => string.Equals(one.Trim(), other.Trim(), StringComparison.OrdinalIgnoreCase);
}

/// <summary>
/// Reguła, według której powstają pliki. Zastępuje listę nazwisk: kto dojdzie w danych, sam dostanie plik i trafi do
/// właściwego pliku zbiorczego.
/// </summary>
public sealed class FileRule
{
    public const string DefaultCollectiveName = "{value}_TOTAL";
    public const string DefaultEverythingName = "TOTAL";

    /// <summary>Osobny plik dla każdej wartości kolumny podziału.</summary>
    public bool PerValue { get; set; } = true;

    /// <summary>Plik zbiorczy dla każdej wartości tej kolumny, np. Rejon. Kolumna z tabeli podziału; pusta = bez.</summary>
    public string CollectiveColumn { get; set; } = "";

    /// <summary>Nazwa pliku zbiorczego; {value} to wartość kolumny CollectiveColumn.</summary>
    public string CollectiveName { get; set; } = DefaultCollectiveName;

    /// <summary>Wartości kolumny CollectiveColumn, które idą razem do jednego pliku. Każda inna ma własny plik.</summary>
    public List<JoinedValues> Join { get; set; } = [];

    /// <summary>Nazwa pliku z danymi wszystkich odbiorców; pusta = bez.</summary>
    public string EverythingName { get; set; } = "";

    /// <summary>Wartości celowo pominięte w każdym pliku.</summary>
    public List<string> Skip { get; set; } = [];

    /// <summary>To samo co Skip przy podziale po kilku kolumnach.</summary>
    public List<List<string>> SkipKeys { get; set; } = [];

    [JsonIgnore]
    public bool HasCollective => !string.IsNullOrWhiteSpace(CollectiveColumn);

    [JsonIgnore]
    public bool HasEverything => !string.IsNullOrWhiteSpace(EverythingName);

    /// <summary>Znaczy to samo co brak reguły: plik dla każdej wartości z danych.</summary>
    [JsonIgnore]
    public bool IsPlain => PerValue && !HasCollective && !HasEverything && SkippedKeys().Count == 0;

    public List<SplitKey> SkippedKeys() => SplitKey.From(SkipKeys, Skip);

    /// <summary>Co jest nie tak z łączeniem wartości, niezależnie od danych; null = w porządku.</summary>
    public string? JoinProblem()
    {
        if (Join.Count == 0) return null;
        if (!HasCollective) return "łączy wartości (Join), ale nie podaje, z której kolumny (CollectiveColumn)";

        foreach (JoinedValues joined in Join)
        {
            if (string.IsNullOrWhiteSpace(joined.Name))
                return $"nie podaje nazwy pliku, w którym mają być razem: {string.Join(", ", joined.Values)}";
            if (!joined.Values.Any(value => value.Trim().Length > 0)) return $"nie mówi, jakie wartości mają iść do pliku '{joined.Name}'";
        }

        foreach (JoinedValues joined in Join)
        {
            JoinedValues? other = Join.FirstOrDefault(one => one != joined && (JoinedValues.Same(one.Name, joined.Name) || one.Values.Any(joined.Includes)));
            if (other is not null) return $"łączy te same wartości dwa razy albo pod tą samą nazwą: '{joined.Name}' i '{other.Name}'";
        }
        return null;
    }

    public string CollectiveNameFor(string value) => CollectiveName.Trim().Replace("{value}", value);
}
