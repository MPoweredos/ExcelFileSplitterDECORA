using System.ComponentModel;

namespace ExcelFileSplitter.Core;

/// <summary>Które wiersze tabeli dostaje odbiorca. Bez kolumny = wszystkie.</summary>
public sealed record FilterChoice(string? Column = null, string? KeyQuery = null, string? KeyColumn = null)
{
    public static FilterChoice Whole { get; } = new();

    public bool IsWhole => string.IsNullOrWhiteSpace(Column);

    public static FilterChoice From(QuerySpec query) =>
        string.IsNullOrWhiteSpace(query.FilterColumn) ? Whole
        : query.KeyFrom is null ? new FilterChoice(query.FilterColumn)
        : new FilterChoice(query.FilterColumn, query.KeyFrom.Query, query.KeyFrom.Column);

    public string Label =>
        IsWhole ? "cała tabela, bez filtra"
        : KeyQuery is null ? $"tylko wiersze odbiorcy, po [{Column}]"
        : $"tylko powiązane z {KeyQuery}: [{Column}] = [{KeyColumn}]";

    public override string ToString() => Label;
}

/// <summary>Jedna tabela raportu i decyzja, co z niej trafia do odbiorcy.</summary>
public sealed class TableFilter : INotifyPropertyChanged
{
    private readonly string _reason;
    private readonly FilterChoice _initial;
    private FilterChoice _choice;

    internal TableFilter(ReportTable table, IReadOnlyList<FilterChoice> options, FilterChoice choice, string reason)
    {
        Table = table;
        Options = options;
        _initial = choice;
        _choice = choice;
        _reason = reason;
    }

    public event PropertyChangedEventHandler? PropertyChanged;

    public ReportTable Table { get; }

    public string Name => Table.Name;

    public string Where =>
        IsHelper ? "zapytanie pomocnicze"
        : Table.InModel ? $"{Table.Rows:N0} wierszy"
        : $"arkusz {Table.Sheet}, {Table.Rows:N0} wierszy";

    /// <summary>Zapytanie z ustawień, które nie ładuje się ani do modelu, ani do arkusza, tylko zasila inne.</summary>
    public bool IsHelper { get; init; }

    public bool IsSplitTable { get; init; }

    public IReadOnlyList<FilterChoice> Options { get; }

    public FilterChoice Choice
    {
        get => _choice;
        set
        {
            // Lista w oknie potrafi na chwilę oddać null, gdy podmienia pozycje.
            if (value is null || value == _choice) return;
            _choice = value;
            foreach (string changed in new[] { nameof(Choice), nameof(Why), nameof(GoesWhole) })
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(changed));
        }
    }

    public bool GoesWhole => _choice.IsWhole && !IsHelper;

    public string Why => _choice == _initial ? _reason : $"Twój wybór (było: {_initial.Label}).";
}
