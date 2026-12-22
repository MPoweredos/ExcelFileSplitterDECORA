using System.ComponentModel;
using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Engine;

namespace ExcelFileSplitter.Ui.Wizard;

public partial class PivotStep2Filters : UserControl, IWizardStep
{
    private readonly IWizardHost _host;

    private ModelFacts? _facts;

    private (string Path, DateTime WrittenUtc) _readFrom = ("", default);

    private FilterPlan? _plan;

    /// <summary>Tabela i kolumna, dla których ułożono filtry.</summary>
    private (string Table, string Column) _plannedFor = ("", "");

    private HashSet<string> _onlyNameInCommon = [];

    private HashSet<string> _confirmed = new(StringComparer.OrdinalIgnoreCase);

    private bool _filling;

    public PivotStep2Filters(IWizardHost host)
    {
        _host = host;
        InitializeComponent();
    }

    public string Title => "Kolumna i filtry";

    public async Task EnterAsync()
    {
        SplitConfig config = _host.State.Config;
        (string Path, DateTime WrittenUtc) source = SourceOf(config);

        if (_facts is null || source != _readFrom)
        {
            ShowPlan(null);
            _facts = null;

            try
            {
                var read = await _host.RunAsync(
                    "Czytam tabele i powiązania z modelu danych",
                    (workspace, reporter) => workspace.ReadModel(config.SourceWorkbook, reporter));

                _host.State.Outline = read.Outline;
                _facts = read.Facts;
                _readFrom = source;
            }
            catch (Exception ex)
            {
                _host.State.Keys = [];
                Fill(() =>
                {
                    ListaTabel.ItemsSource = null;
                    ListaKolumn.ItemsSource = null;
                });
                _host.Log(new ProgressLine(ProgressKind.Warning, $"Nie udało się odczytać modelu: {ex.Message}"));
                return;
            }
        }

        Fill(() =>
        {
            List<string> tables = _facts.Tables.Where(table => table.InModel).Select(table => table.Name).ToList();
            ListaTabel.ItemsSource = tables;
            ListaTabel.SelectedItem = tables.FirstOrDefault(name => Same(name, config.PowerPivot.SplitTable))
                                      ?? (tables.Count == 1 ? tables[0] : null);
            FillColumns(config.SplitColumn);
        });

        string? problem = await EnsurePlanAsync();
        if (problem is not null) _host.Log(new ProgressLine(ProgressKind.Warning, problem));
    }

    public void Flush()
    {
        // Bez ułożonych filtrów nie ma czego zapisać - ustawienia zostają takie, jakie były.
        if (_plan is null || _plannedFor != Selected()) return;

        _host.State.UseSplitColumn(_plannedFor.Table, _plannedFor.Column);

        PowerPivotOptions options = _host.State.Config.PowerPivot;
        options.Queries = _plan.ToQueries(options);
        options.WholeTables = PoleSprawdzone.IsChecked == true ? _plan.Whole.Select(table => table.Name).ToList() : [];
    }

    public async Task<string?> LeaveAsync()
    {
        if (_facts is null) return "Nie udało się odczytać modelu danych. Kliknij „Wstecz” i „Dalej”, żeby spróbować jeszcze raz.";

        (string table, string column) = Selected();
        if (table.Length == 0) return "Wskaż tabelę modelu, w której jest kolumna podziału.";
        if (column.Length == 0) return "Wskaż kolumnę, po której dzielimy dane.";

        if (await EnsurePlanAsync() is { } unread) return unread;
        if (_host.State.Keys.Count == 0) return $"W kolumnie '{column}' nie ma żadnych wartości - nie da się po niej dzielić.";
        if (_plan!.Problem() is { } problem) return problem;

        if (_plan.Whole.Count > 0 && PoleSprawdzone.IsChecked != true)
            return "Niektóre tabele trafią w całości do każdego odbiorcy. Wybierz dla nich filtr albo potwierdź na dole " +
                   "ekranu, że każdy może je zobaczyć.";

        Flush();
        return null;
    }

    private (string Table, string Column) Selected() =>
        (ListaTabel.SelectedItem as string ?? "", ListaKolumn.SelectedItem as string ?? "");

    private async Task<string?> EnsurePlanAsync()
    {
        (string Table, string Column) selected = Selected();
        if (_facts is not { } facts || selected.Table.Length == 0 || selected.Column.Length == 0) return null;
        if (_plan is not null && _plannedFor == selected) return null;

        ShowPlan(null);
        try
        {
            var read = await _host.RunAsync(
                $"Czytam wartości {selected.Table}[{selected.Column}]",
                (workspace, reporter) => workspace.ReadSplitColumn(facts, selected.Table, selected.Column, reporter));

            _host.State.Keys = SplitKeyCount.Unknown(read.Values);
            _onlyNameInCommon = read.OnlyNameInCommon;
        }
        catch (Exception ex)
        {
            _host.State.Keys = [];
            return $"Nie udało się odczytać {selected.Table}[{selected.Column}]: {ex.Message}";
        }

        _plannedFor = selected;

        SplitConfig config = _host.State.Config;
        bool fromSettings = config.PowerPivot.Queries.Count > 0
                            && Same(config.PowerPivot.SplitTable, selected.Table) && Same(config.SplitColumn, selected.Column);

        _confirmed = new HashSet<string>(fromSettings ? config.PowerPivot.WholeTables : [], StringComparer.OrdinalIgnoreCase);
        ShowPlan(fromSettings
            ? FilterPlan.FromSettings(facts, config, _onlyNameInCommon)
            : FilterPlan.Propose(facts, selected.Table, selected.Column, _onlyNameInCommon));

        if (_plan!.UnknownQueries.Count > 0)
            _host.Log(new ProgressLine(ProgressKind.Warning,
                $"W ustawieniach są zapytania, których nie ma w raporcie: {string.Join(", ", _plan.UnknownQueries)} - pomijam je."));
        return null;
    }

    private void ShowPlan(FilterPlan? plan)
    {
        foreach (TableFilter table in _plan?.Tables ?? []) table.PropertyChanged -= Filter_Changed;
        _plan = plan;
        foreach (TableFilter table in _plan?.Tables ?? []) table.PropertyChanged += Filter_Changed;

        ListaFiltrow.ItemsSource = plan?.Tables;
        PrzyciskOdNowa.Visibility = plan is null ? Visibility.Collapsed : Visibility.Visible;
        ShowValues(plan is null ? [] : _host.State.Keys);
        ShowSummary();
    }

    private void ShowValues(List<SplitKeyCount> keys)
    {
        const int shown = 4;
        OpisWartosci.Text = keys.Count == 0
            ? ""
            : $"Różnych wartości: {keys.Count} - {string.Join(", ", keys.Take(shown).Select(key => key.Display))}" +
              (keys.Count > shown ? ", …" : "");
        OpisWartosci.ToolTip = keys.Count > shown ? string.Join("\n", keys.Select(key => key.Display)) : null;
    }

    private void ShowSummary()
    {
        List<TableFilter> whole = _plan?.Whole ?? [];
        int tables = _plan?.Tables.Count(table => !table.IsHelper) ?? 0;

        NaglowekFiltrow.Text = tables == 0
            ? "Co trafi do odbiorcy"
            : $"Co trafi do odbiorcy (tabele zawężone do jego danych: {tables - whole.Count} z {tables})";

        RamkaCalych.Visibility = whole.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        OpisCalych.Text = "Każdy odbiorca dostanie w całości: " +
                          string.Join(", ", whole.Select(table => $"{table.Name} ({table.Where})")) + ".";

        // Potwierdzenie dotyczy konkretnych tabel. Gdy dojdzie nowa, trzeba potwierdzić od nowa.
        PoleSprawdzone.IsChecked = whole.Count > 0 && whole.All(table => _confirmed.Contains(table.Name));

        List<string> notText = _facts is not { } facts ? [] : (_plan?.Tables ?? [])
            .Where(table => table.Choice is { IsWhole: false, KeyQuery: null } && facts.IsKnownNotText(table.Table, table.Choice.Column!))
            .Select(table => $"{table.Name}[{table.Choice.Column}]").ToList();
        List<string> calendars = _plan?.NarrowedCalendars.Select(table => table.Name).ToList() ?? [];

        var remarks = new List<string>();
        if (notText.Count > 0)
            remarks.Add($"To nie jest tekst: {string.Join(", ", notText)}. Filtr porównuje tekst, więc nie znalazłby tu żadnych " +
                        "wierszy. Zmień w Power Query typ tej kolumny na tekst albo wybierz inną.");
        if (calendars.Count > 0)
            remarks.Add($"To wygląda na kalendarz: {string.Join(", ", calendars)}. Po zawężeniu zostaną w nim tylko dni, w których " +
                        "odbiorca ma dane, a porównania rok do roku i sumy narastające potrzebują wszystkich dni i mogą " +
                        "pokazać złe liczby. Kalendarz zwykle zostawia się w całości.");
        Uwaga.Visibility = remarks.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        Uwaga.Text = string.Join("\n", remarks);
    }

    private void Filter_Changed(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(TableFilter.Choice)) ShowSummary();
    }

    private void Sprawdzone_Click(object sender, RoutedEventArgs e) =>
        _confirmed = new HashSet<string>(
            PoleSprawdzone.IsChecked == true ? _plan?.Whole.Select(table => table.Name) ?? [] : [],
            StringComparer.OrdinalIgnoreCase);

    private void OdNowa_Click(object sender, RoutedEventArgs e)
    {
        if (_facts is null || _plan is null) return;
        ShowPlan(FilterPlan.Propose(_facts, _plannedFor.Table, _plannedFor.Column, _onlyNameInCommon));
    }

    /// <summary>Kółko myszy nad zwiniętą listą zmieniałoby filtr przy zwykłym przewijaniu.</summary>
    private void Filtr_Wheel(object sender, MouseWheelEventArgs e)
    {
        if (sender is not ComboBox { IsDropDownOpen: false } list) return;

        e.Handled = true;
        if (VisualTreeHelper.GetParent(list) is UIElement cell)
            cell.RaiseEvent(new MouseWheelEventArgs(e.MouseDevice, e.Timestamp, e.Delta) { RoutedEvent = MouseWheelEvent });
    }

    private void FillColumns(string? preferred)
    {
        ReportTable? table = _facts?.Tables.FirstOrDefault(known => known.InModel && Same(known.Name, ListaTabel.SelectedItem as string));
        List<string> columns = table is null ? [] : _facts!.FilterableColumns(table);

        ListaKolumn.ItemsSource = columns;
        ListaKolumn.SelectedItem = columns.FirstOrDefault(name => Same(name, preferred));

        List<string> skipped = table?.Columns.Select(column => column.Name).Except(columns).ToList() ?? [];
        OpisKolumn.Text = skipped.Count == 0
            ? ""
            : $"Na liście nie ma kolumn, których Power Query nie zna: {skipped.Count}.";
        OpisKolumn.ToolTip = skipped.Count == 0 ? null : string.Join("\n", skipped);
    }

    private void Tabela_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_filling) return;

        Fill(() => FillColumns(null));
        ShowPlan(null);
    }

    private async void Kolumna_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_filling) return;

        string? problem = await EnsurePlanAsync();
        if (problem is not null) _host.Log(new ProgressLine(ProgressKind.Warning, problem));
    }

    private void Fill(Action fill)
    {
        _filling = true;
        try
        {
            fill();
        }
        finally
        {
            _filling = false;
        }
    }

    private static bool Same(string? one, string? other) => string.Equals(one, other, StringComparison.OrdinalIgnoreCase);

    private static (string Path, DateTime WrittenUtc) SourceOf(SplitConfig config)
    {
        try
        {
            string path = Path.GetFullPath(config.SourceWorkbook);
            return (path, File.GetLastWriteTimeUtc(path));
        }
        catch (Exception exception) when (exception is ArgumentException or IOException or NotSupportedException
                                              or UnauthorizedAccessException)
        {
            return ("", default);
        }
    }
}
