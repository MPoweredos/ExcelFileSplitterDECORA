namespace ExcelFileSplitter.Core;

/// <summary>Czy w pliku są wszystkie wiersze odbiorcy. Weryfikacja pilnuje cudzych danych, a ta kontrola - brakujących.</summary>
public sealed record Completeness
{
    /// <summary>Liczba wierszy na pewno się nie zgadza, więc plik jest odrzucany.</summary>
    public List<string> Wrong { get; init; } = [];

    /// <summary>Tu może czegoś brakować, ale rozstrzygnąć musi człowiek. Plik zostaje.</summary>
    public List<string> Doubts { get; init; } = [];

    public List<string> Checked { get; init; } = [];

    public List<string> NotChecked { get; init; } = [];

    public string Describe()
    {
        var parts = new List<string>();
        if (Wrong.Count > 0) parts.Add($"NIE ZGADZA SIĘ: {string.Join("; ", Wrong)}");
        if (Doubts.Count > 0) parts.Add($"możliwe braki: {string.Join("; ", Doubts)}");
        if (Checked.Count > 0) parts.Add($"zgadza się: {string.Join(", ", Checked)}");
        if (NotChecked.Count > 0) parts.Add($"bez kontroli: {string.Join(", ", NotChecked)}");
        return parts.Count == 0 ? "nie było czego porównać" : string.Join("; ", parts);
    }

    /// <summary>
    /// Raport z modelem danych. Dla tabeli podziału znamy dokładną liczbę wierszy odbiorcy. Pozostałe tabele porównujemy z
    /// wycinkiem cache, a on bywa nadzbiorem (np. nie rozróżnia wielkości liter), więc mniej wierszy to tylko podejrzenie.
    /// </summary>
    /// <param name="expected">Ile wierszy odbiorcy ma tabela podziału w cache; null = nie wiadomo.</param>
    /// <param name="inFile">Ile wierszy tabeli podziału jest w modelu gotowego pliku; 0 = Excel tego nie podał.</param>
    public static Completeness OfModel(
        string splitTable, long? expected, long inFile, IReadOnlyList<SlicedTable>? slice,
        IReadOnlyDictionary<string, QueryFill>? fills)
    {
        var result = new Completeness();

        if (expected is not long all || inFile == 0) result.NotChecked.Add(splitTable);
        else if (all == inFile) result.Checked.Add($"{splitTable} {inFile:N0}");
        else result.Wrong.Add($"{splitTable} ma {inFile.Rows()}, a w cache odbiorca ma ich {all:N0}");

        foreach (SlicedTable table in slice ?? [])
        {
            if (string.Equals(table.Name, splitTable, StringComparison.OrdinalIgnoreCase)) continue;

            long? loaded = fills is not null && fills.TryGetValue(table.Name, out QueryFill? fill) ? fill.Rows : null;
            if (table.KeptRows is not long kept || loaded is not long rows) result.NotChecked.Add(table.Name);
            else if (rows == kept) result.Checked.Add($"{table.Name} {rows:N0}");
            else result.Doubts.Add($"{table.Name} ma {rows.Rows()}, a w cache pasuje {kept:N0} - ten sam klucz może być zapisany na dwa sposoby");
        }
        return result;
    }

    /// <summary>Zwykły plik: wiersze odbiorcy policzone przed skasowaniem reszty i jeszcze raz w tym, co zostało.</summary>
    public static Completeness OfSheet(IEnumerable<SplitKey> expected, IEnumerable<SplitKey> inFile)
    {
        Dictionary<SplitKey, int> wanted = Count(expected), found = Count(inFile);

        var result = new Completeness();
        foreach ((SplitKey key, int rows) in wanted)
        {
            int left = found.GetValueOrDefault(key);
            if (left != rows) result.Wrong.Add($"'{key.Display}' ma {((long)left).Rows()}, a przed podziałem było {rows:N0}");
        }

        List<SplitKey> foreign = found.Keys.Where(key => !wanted.ContainsKey(key)).ToList();
        if (foreign.Count > 0) result.Wrong.Add($"zostały wiersze innych: {SplitValueChanges.Names(foreign)}");

        if (result.Wrong.Count == 0) result.Checked.Add(((long)wanted.Values.Sum()).Rows());
        return result;

        static Dictionary<SplitKey, int> Count(IEnumerable<SplitKey> keys) =>
            keys.Where(key => !key.IsIncomplete).GroupBy(key => key).ToDictionary(same => same.Key, same => same.Count());
    }
}
