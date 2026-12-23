namespace ExcelFileSplitter.Core;

public sealed record GroupShare(string Value, long Rows);

/// <summary>W których wartościach innej kolumny (np. Rejon) leżą wiersze każdego odbiorcy.</summary>
/// <param name="Shares">Dla każdego odbiorcy: od wartości, w której ma najwięcej wierszy. Pustych tu nie ma.</param>
public sealed record KeyGrouping(string Column, IReadOnlyDictionary<SplitKey, List<GroupShare>> Shares)
{
    public IReadOnlyList<GroupShare> SharesOf(SplitKey key) => Shares.TryGetValue(key, out List<GroupShare>? shares) ? shares : [];

    /// <summary>
    /// Plik zbiorczy bierze odbiorcę w całości, bo filtr działa po kolumnie podziału. Dlatego odbiorca należy tylko do
    /// wartości, w której ma najwięcej wierszy - jeden błędny wiersz nie może wrzucić wszystkich jego danych do
    /// cudzego pliku.
    /// </summary>
    public string? MainValueOf(SplitKey key) => SharesOf(key).FirstOrDefault()?.Value;

    /// <summary>
    /// To samo po połączeniu wartości: wiersze odbiorcy z połączonych wartości liczą się razem, więc ktoś, kto ma dane w
    /// dwóch połączonych rejonach, należy do ich wspólnego pliku.
    /// </summary>
    public KeyGrouping With(IReadOnlyList<JoinedValues> join) => join.Count == 0 ? this : new KeyGrouping(
        Column,
        Shares.ToDictionary(
            entry => entry.Key,
            entry => entry.Value
                .GroupBy(share => join.FirstOrDefault(joined => joined.Includes(share.Value))?.Name.Trim() ?? share.Value, StringComparer.OrdinalIgnoreCase)
                .Select(same => new GroupShare(same.Key, same.Sum(share => share.Rows)))
                .OrderByDescending(share => share.Rows)
                .ThenBy(share => share.Value, StringComparer.OrdinalIgnoreCase)
                .ToList()));

    /// <summary>Wszystkie wartości kolumny i to, ilu odbiorców należy do każdej z nich.</summary>
    public List<(string Value, int Keys)> AllValues() => Shares.Values
        .SelectMany(shares => shares.Select((share, index) => (share.Value, Main: index == 0)))
        .GroupBy(entry => entry.Value, StringComparer.OrdinalIgnoreCase)
        .Select(same => (same.Key, same.Count(entry => entry.Main)))
        .OrderBy(entry => entry.Key, StringComparer.CurrentCultureIgnoreCase)
        .ToList();

    public int ValueCount { get; } =
        Shares.Values.Where(shares => shares.Count > 0).Select(shares => shares[0].Value).Distinct(StringComparer.OrdinalIgnoreCase).Count();

    public int KeysInOneValue { get; } = Shares.Values.Count(shares => shares.Count == 1);

    /// <summary>
    /// Kolumny, według których da się sensownie łączyć odbiorców: przynajmniej połowa ma w nich jedną wartość, a
    /// wartości jest mniej niż odbiorców. Najlepsze na początku.
    /// </summary>
    public static List<KeyGrouping> Suggest(IEnumerable<KeyGrouping> all) => all
        .Where(grouping => grouping.ValueCount >= 2 && grouping.ValueCount < grouping.Shares.Count
                           && grouping.KeysInOneValue * 2 >= grouping.Shares.Count)
        .OrderByDescending(grouping => grouping.KeysInOneValue)
        .ThenBy(grouping => grouping.ValueCount)
        .ThenBy(grouping => grouping.Column, StringComparer.CurrentCultureIgnoreCase)
        .ToList();
}

/// <summary>Liczy, ile wierszy każdego odbiorcy ma którą wartość kolumny. Jedno przejście po danych.</summary>
/// <param name="giveUpOnLongLists">
/// Przy przeglądaniu wszystkich kolumn: daty, numery i kwoty mają tysiące wartości i do łączenia się nie nadają, więc nie
/// ma po co ich liczyć.
/// </param>
internal sealed class GroupingScan(IReadOnlyList<string> columns, bool giveUpOnLongLists)
{
    private const int MaxValues = 200;
    private const int MaxPairs = 100_000;

    private sealed class Column
    {
        public Dictionary<string, int> Values { get; } = new(StringComparer.OrdinalIgnoreCase);
        public Dictionary<(int Key, int Value), long> Rows { get; } = [];
        public bool GivenUp { get; set; }
    }

    private readonly Column[] _columns = columns.Select(_ => new Column()).ToArray();
    private readonly Dictionary<SplitKey, int> _keys = [];

    public int KeyId(SplitKey key)
    {
        if (!_keys.TryGetValue(key, out int id)) _keys.Add(key, id = _keys.Count);
        return id;
    }

    public void Add(int keyId, int column, string value)
    {
        Column scan = _columns[column];
        if (scan.GivenUp) return;

        string trimmed = value.Trim();
        if (trimmed.Length == 0) return;

        if (!scan.Values.TryGetValue(trimmed, out int valueId)) scan.Values.Add(trimmed, valueId = scan.Values.Count);
        scan.Rows[(keyId, valueId)] = scan.Rows.GetValueOrDefault((keyId, valueId)) + 1;

        if (giveUpOnLongLists && (scan.Values.Count > MaxValues || scan.Rows.Count > MaxPairs))
        {
            scan.GivenUp = true;
            scan.Values.Clear();
            scan.Rows.Clear();
        }
    }

    public List<KeyGrouping> Result() => columns
        .Select((name, index) => (Name: name, Scan: _columns[index]))
        .Where(column => !column.Scan.GivenUp)
        .Select(column => Group(column.Name, column.Scan))
        .ToList();

    private KeyGrouping Group(string name, Column scan)
    {
        string[] values = scan.Values.OrderBy(entry => entry.Value).Select(entry => entry.Key).ToArray();
        ILookup<int, GroupShare> shares = scan.Rows.ToLookup(
            entry => entry.Key.Key, entry => new GroupShare(values[entry.Key.Value], entry.Value));

        return new KeyGrouping(name, _keys.ToDictionary(
            key => key.Key,
            key => shares[key.Value]
                .OrderByDescending(share => share.Rows)
                .ThenBy(share => share.Value, StringComparer.OrdinalIgnoreCase)
                .ToList()));
    }
}
