using System.Text.Json.Serialization;

namespace ExcelFileSplitter.Core;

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

    public string CollectiveNameFor(string value) => CollectiveName.Trim().Replace("{value}", value);
}
