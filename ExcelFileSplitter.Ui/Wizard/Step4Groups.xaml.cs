using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Engine;

namespace ExcelFileSplitter.Ui.Wizard;

public partial class Step4Groups : UserControl, IWizardStep
{
    private readonly IWizardHost _host;
    private readonly List<RecipientGroup> _groups = [];

    private RecipientGroup? _editing;

    private bool _filling;

    private readonly HashSet<RecipientGroup> _namedByUser = [];

    private sealed record ColumnChoice(string Column, string Label);

    /// <summary>Wartości kolumny łączącej, które idą razem do jednego pliku.</summary>
    private readonly List<JoinRow> _joined = [];

    public sealed class JoinRow(string name, List<string> values, Action changed)
    {
        private string _name = name;

        public List<string> Values { get; } = values;

        public string Text => string.Join(" + ", Values);

        public string Name
        {
            get => _name;
            set
            {
                if (_name == value) return;
                _name = value;
                changed();
            }
        }
    }

    public Step4Groups(IWizardHost host)
    {
        _host = host;
        InitializeComponent();

        PasekPodzialow.Attach(host);
        PasekPodzialow.Saving += Flush;
        PasekPodzialow.Changed += () => _ = EnterAsync();

        PasekPodzialow.Added += () => _host.GoToStep<Step3Column>();
    }

    public string Title => "Kto co dostaje";

    public async Task EnterAsync()
    {
        await ReadSheetsAsync();
        await ReadKeysFromCacheAsync();
        if (_host.State.CurrentPass.Rule is { HasCollective: true }) await FindGroupingsAsync();

        _filling = true;
        try
        {
            SplitPass pass = _host.State.CurrentPass;

            _groups.Clear();
            _namedByUser.Clear();
            foreach (RecipientGroup group in pass.Groups)
            {
                RecipientGroup copy = Copy(group);
                _groups.Add(copy);
                if (copy.Name.Length > 0) _namedByUser.Add(copy);
            }
            ListaGrup.ItemsSource = null;
            ListaGrup.ItemsSource = _groups;

            ListaWartosci.ItemsSource = KeyItems(pass.RequestedKeys());
            NaglowekWartosci.Text = pass.SplitColumnNames.Count > 1
                ? "Dla których kombinacji utworzyć pliki:"
                : "Dla których wartości utworzyć pliki:";
            ShowRule(pass.Rule ?? new FileRule());
            ListaArkuszyWspolnych.ItemsSource = SheetItems(pass.SheetsToKeep);

            bool groupMode = _groups.Count > 0;
            bool listMode = !groupMode && pass.RequestedKeys().Count > 0;
            TrybGrup.IsChecked = groupMode;
            TrybNaWartosc.IsChecked = listMode;
            TrybReguly.IsChecked = !groupMode && !listMode;
        }
        finally
        {
            _filling = false;
        }

        ShowMode();
        PasekPodzialow.Refresh();
        SelectGroup(_groups.FirstOrDefault());
        ShowSource();
        ShowUnassigned();
    }

    /// <summary>Po wczytaniu ustawień kreator idzie prosto do podsumowania, więc nikt jeszcze nie odczytał arkuszy raportu.</summary>
    private async Task ReadSheetsAsync()
    {
        SplitConfig config = _host.State.Config;
        if (_host.State.Outline is not null) return;

        try
        {
            _host.State.Outline = await _host.RunAsync(
                "Czytam arkusze raportu",
                (workspace, reporter) => workspace.OpenWorkbook(config, reporter, findDataCandidates: config.Mode == SplitMode.Worksheet));
        }
        catch (Exception exception)
        {
            _host.Log(new ProgressLine(ProgressKind.Warning, $"nie udało się odczytać arkuszy raportu: {exception.Message.Trim()}"));
        }
    }

    private bool CanFindGroupings =>
        _host.State.Config.Mode == SplitMode.Worksheet || _host.State.CurrentDraft.Cached is not null;

    /// <summary>Szuka kolumn, według których da się łączyć odbiorców. Raz dla tych samych danych.</summary>
    private async Task FindGroupingsAsync()
    {
        PassDraft draft = _host.State.CurrentDraft;
        if (draft.Groupings is not null || !CanFindGroupings) return;

        SplitConfig config = _host.State.Config;
        IReadOnlyList<string> columns = draft.Pass.SplitColumnNames;
        try
        {
            draft.Groupings = await _host.RunAsync(
                "Szukam kolumn, według których można łączyć odbiorców",
                (workspace, _) => config.Mode == SplitMode.Worksheet
                    ? workspace.ReadGroupings(config.Worksheet, columns)
                    : CacheValues.ReadGroupings(config));
        }
        catch (Exception exception)
        {
            _host.Log(new ProgressLine(ProgressKind.Warning,
                $"nie udało się sprawdzić kolumn do plików zbiorczych: {exception.Message.Trim()}"));
        }
    }

    /// <summary>Wypełnia pola reguły. Wołane tylko przy _filling = true.</summary>
    private void ShowRule(FileRule rule)
    {
        RegulaOsobne.IsChecked = rule.PerValue;
        RegulaZbiorcze.IsChecked = rule.HasCollective;
        NazwaZbiorczych.Text = rule.CollectiveName;
        RegulaWszystko.IsChecked = rule.HasEverything;
        NazwaWszystkiego.Text = rule.HasEverything ? rule.EverythingName : FileRule.DefaultEverythingName;
        _joined.Clear();
        _joined.AddRange(rule.Join.Select(joined => new JoinRow(joined.Name, [.. joined.Values], RuleChanged)));
        ShowColumns(rule.CollectiveColumn.Trim());

        List<PickItem> items = KeyItems(rule.SkippedKeys());
        foreach (PickItem item in items) item.IsSelected = !item.IsSelected;
        ListaWartosciReguly.ItemsSource = items;
    }

    private void ShowColumns(string chosen)
    {
        PassDraft draft = _host.State.CurrentDraft;
        List<ColumnChoice> columns = KeyGrouping.Suggest(draft.Groupings ?? [])
            .Select(grouping => new ColumnChoice(grouping.Column, $"{grouping.Column} (wartości: {grouping.ValueCount})"))
            .ToList();

        // Kolumna z ustawień zostaje na liście, nawet gdy program sam by jej nie zaproponował.
        if (chosen.Length > 0 && !columns.Any(column => string.Equals(column.Column, chosen, StringComparison.OrdinalIgnoreCase)))
            columns.Insert(0, new ColumnChoice(chosen, draft.GroupingBy(chosen) is { } known
                ? $"{known.Column} (wartości: {known.ValueCount})"
                : chosen));

        KolumnaZbiorcza.ItemsSource = columns;
        KolumnaZbiorcza.SelectedItem = columns.FirstOrDefault(
            column => string.Equals(column.Column, chosen, StringComparison.OrdinalIgnoreCase)) ?? columns.FirstOrDefault();
        ShowJoined();
    }

    private string CollectiveColumn => (KolumnaZbiorcza.SelectedItem as ColumnChoice)?.Column ?? "";

    private void ShowJoined()
    {
        ListaPolaczen.ItemsSource = _joined.ToList();
        ListaDoPolaczenia.ItemsSource = (_host.State.CurrentDraft.GroupingBy(CollectiveColumn)?.AllValues() ?? [])
            .Where(entry => !_joined.Any(row => row.Values.Any(value => string.Equals(value.Trim(), entry.Value, StringComparison.OrdinalIgnoreCase))))
            .Select(entry => new PickItem { Text = entry.Value, Note = $"({entry.Keys})" })
            .ToList();
        PanelLaczenia.Visibility = ListaDoPolaczenia.Items.Count + _joined.Count > 1 || _joined.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        PrzyciskPolacz.IsEnabled = false;
    }

    private void DoPolaczenia_Click(object sender, RoutedEventArgs e) => PrzyciskPolacz.IsEnabled = Chosen(ListaDoPolaczenia).Count >= 2;

    private void Polacz_Click(object sender, RoutedEventArgs e)
    {
        List<string> values = Chosen(ListaDoPolaczenia);
        if (values.Count < 2) return;

        _joined.Add(new JoinRow(string.Join(" + ", values), values, RuleChanged));
        ShowJoined();
        RuleChanged();
    }

    private void Rozlacz_Click(object sender, RoutedEventArgs e)
    {
        if ((sender as FrameworkElement)?.Tag is not JoinRow row) return;

        _joined.Remove(row);
        ShowJoined();
        RuleChanged();
    }

    private FileRule ReadRule()
    {
        var rule = new FileRule
        {
            PerValue = RegulaOsobne.IsChecked == true,
            CollectiveColumn = RegulaZbiorcze.IsChecked == true ? CollectiveColumn : "",
            CollectiveName = NazwaZbiorczych.Text.Trim(),
            EverythingName = RegulaWszystko.IsChecked == true ? NazwaWszystkiego.Text.Trim() : "",
        };
        if (rule.HasCollective)
            rule.Join = _joined.Select(row => new JoinedValues { Name = row.Name.Trim(), Values = [.. row.Values] }).ToList();
        WriteKeys(SkippedKeys(), values => rule.Skip = values, keys => rule.SkipKeys = keys);
        return rule;
    }

    private List<SplitKey> SkippedKeys() =>
        (ListaWartosciReguly.ItemsSource as IEnumerable<PickItem> ?? [])
        .Where(item => !item.IsSelected)
        .Select(item => item.Tag)
        .OfType<SplitKey>()
        .ToList();

    private void ShowRulePreview()
    {
        bool collective = RegulaZbiorcze.IsChecked == true;
        PanelZbiorczych.Visibility = collective ? Visibility.Visible : Visibility.Collapsed;
        PanelWszystkiego.Visibility = RegulaWszystko.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;

        RegulaZbiorcze.IsEnabled = collective || CanFindGroupings;
        string note =
            !CanFindGroupings ? "Pliki zbiorcze według kolumny wymagają cache - program sprawdza w nim, kto do którego pliku należy."
            : collective && KolumnaZbiorcza.Items.Count == 0 ? "W tabeli podziału nie ma kolumny, która łączy odbiorców w większe grupy."
            : "";
        UwagaZbiorcze.Text = note;
        UwagaZbiorcze.Visibility = note.Length > 0 ? Visibility.Visible : Visibility.Collapsed;

        PassDraft draft = _host.State.CurrentDraft;
        PodgladReguly.Text = draft.Keys.Count == 0
            ? "Ile plików powstanie, zobaczysz w ostatnim kroku."
            : draft.Preview(_host.State.Config, ReadRule()).DescribeRuleFiles() is { } files ? Sentence(files) : "Nie powstanie żaden plik.";
    }

    private void Regula_Click(object sender, RoutedEventArgs e) => RuleChanged();

    private void KolumnaZbiorcza_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_filling) return;

        // Inna kolumna ma inne wartości, więc wcześniejsze połączenia nic by już nie znaczyły.
        _joined.Clear();
        ShowJoined();
        RuleChanged();
    }

    private void NazwaReguly_Changed(object sender, TextChangedEventArgs e) => RuleChanged();

    private void RuleChanged()
    {
        if (_filling) return;
        ShowRulePreview();
        ShowUnassigned();
    }

    private async void RegulaZbiorcze_Click(object sender, RoutedEventArgs e)
    {
        if (RegulaZbiorcze.IsChecked == true && _host.State.CurrentDraft.Groupings is null)
        {
            string chosen = CollectiveColumn;
            await FindGroupingsAsync();

            _filling = true;
            try
            {
                ShowColumns(chosen);
            }
            finally
            {
                _filling = false;
            }
        }
        RuleChanged();
    }

    /// <summary>Przy każdym wejściu od nowa, bo cache mógł zostać w międzyczasie przebudowany.</summary>
    private async Task ReadKeysFromCacheAsync()
    {
        SplitConfig config = _host.State.Config;
        if (config.Mode != SplitMode.PowerPivot) return;

        PassDraft draft = _host.State.CurrentDraft;
        draft.Cached = CacheValues.PathOf(config) is null
            ? null
            : await _host.RunAsync("Czytam odbiorców z cache", (_, reporter) => CacheValues.Read(config, reporter));
    }

    private void ShowSource()
    {
        SplitConfig config = _host.State.Config;
        PassDraft draft = _host.State.CurrentDraft;

        List<string> lines = draft.Cached is not { } cached
            ? config.Mode == SplitMode.PowerPivot ? [CacheValues.NotFresh(config)] : []
            :
            [
                $"lista z cache z {cached.BuiltAt:dd.MM.yyyy HH:mm}, wartości: {cached.Keys.Count}" +
                (draft.Changes.Describe() is { } changed ? $"; {changed}" : ""),
                .. cached.LeftOut(),
            ];

        ZrodloListy.Text = string.Join("\n", lines.Select(Sentence));
        ZrodloListy.Visibility = lines.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
    }

    private void ShowUnassigned()
    {
        PassDraft draft = _host.State.CurrentDraft;
        List<string> notes = [];

        if (TrybReguly.IsChecked == true)
        {
            if (draft.Keys.Count > 0)
            {
                RecipientPlan plan = draft.Preview(_host.State.Config, ReadRule());
                notes.AddRange(plan.Problems);
                notes.AddRange(plan.Warnings);
                if (draft.DescribeUnassigned(plan.Files.SelectMany(file => file.Keys)) is { } left) notes.Add(left);
                notes.AddRange(plan.CollectiveNotes);
            }
        }
        else
        {
            List<SplitKey> chosen = TrybGrup.IsChecked == true ? KeysInGroups() : ChosenKeys(ListaWartosci);
            bool anyFile = TrybGrup.IsChecked == true ? _groups.Count > 0 : chosen.Count > 0;
            if (anyFile && draft.DescribeUnassigned(chosen) is { } left) notes.Add(left);
        }

        PozaPlikami.Text = string.Join("\n", notes.Select(Sentence));
        PozaPlikami.Visibility = notes.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
    }

    private List<SplitKey> KeysInGroups() => _groups
        .SelectMany(group => ReferenceEquals(group, _editing) ? ChosenKeys(ListaWartosciGrupy) : group.RequestedKeys())
        .ToList();

    private static string Sentence(string text) => char.ToUpper(text[0]) + text[1..] + ".";

    public void Flush()
    {
        SaveEditor();

        SplitPass pass = _host.State.CurrentPass;
        pass.SheetsToKeep = Chosen(ListaArkuszyWspolnych);

        pass.Rule = null;
        pass.Groups = [];
        pass.Values = [];
        pass.Keys = [];

        if (TrybReguly.IsChecked == true)
        {
            FileRule rule = ReadRule();
            pass.Rule = rule.IsPlain ? null : rule;
        }
        else if (TrybGrup.IsChecked == true)
        {
            pass.Groups = _groups.Select(Copy).ToList();
        }
        else
        {
            WriteKeys(ChosenKeys(ListaWartosci), values => pass.Values = values, keys => pass.Keys = keys);
        }

        _host.State.ApplyToConfig();
    }

    public Task<string?> LeaveAsync()
    {
        Flush();
        SplitPass pass = _host.State.CurrentPass;

        if (TrybReguly.IsChecked == true)
        {
            FileRule rule = ReadRule();
            if (RegulaZbiorcze.IsChecked == true && !rule.HasCollective)
                return Refuse("Wybierz kolumnę, według której mają powstać pliki zbiorcze, albo odznacz pliki zbiorcze.");
            if (rule.HasCollective && !rule.CollectiveName.Contains("{value}"))
                return Refuse("Nazwa plików zbiorczych musi zawierać {value} - inaczej wszystkie nazywałyby się tak samo.");
            if (rule.JoinProblem() is { } join) return Refuse($"Reguła {join}.");
            if (RegulaWszystko.IsChecked == true && !rule.HasEverything)
                return Refuse("Wpisz nazwę pliku ze wszystkim albo go odznacz.");
            if (!rule.PerValue && !rule.HasCollective && !rule.HasEverything)
                return Refuse("Zaznacz, jakie pliki mają powstać.");
        }

        if (TrybNaWartosc.IsChecked == true && pass.RequestedKeys().Count == 0)
            return Refuse("Zaznacz wartości, dla których mają powstać pliki. Jeśli dla wszystkich, wybierz podział według reguły.");

        if (TrybGrup.IsChecked == true)
        {
            if (_groups.Count == 0)
                return Refuse("Dodaj przynajmniej jeden plik zbiorczy albo wybierz podział według reguły.");

            RecipientGroup? noName = _groups.FirstOrDefault(group => group.Name.Trim().Length == 0);
            if (noName is not null) return Refuse("Każdy plik zbiorczy musi mieć nazwę - trafia ona do nazwy pliku.");

            RecipientGroup? empty = _groups.FirstOrDefault(group => group.RequestedKeys().Count == 0);
            if (empty is not null)
                return Refuse($"Plik '{empty.Name}' nie ma przypisanej żadnej wartości - powstałby pusty.");
        }

        if (pass.SheetsToKeep.Count == 0 && !pass.Groups.Any(group => group.SheetsToKeep.Count > 0))
            return Refuse("Zaznacz arkusze, które mają zostać w plikach - inaczej odbiorcy dostaną puste skoroszyty.");

        return Task.FromResult<string?>(null);
    }

    private static Task<string?> Refuse(string reason) => Task.FromResult<string?>(reason);

    private static RecipientGroup Copy(RecipientGroup group) => new()
    {
        Name = group.Name,
        Values = [.. group.Values],
        Keys = group.Keys.Select(key => key.ToList()).ToList(),
        SheetsToKeep = [.. group.SheetsToKeep],
    };

    private List<PickItem> KeyItems(IEnumerable<SplitKey> selected) => _host.State.CurrentDraft
        .Choices(selected)
        .Select(choice => new PickItem
        {
            Text = choice.Key.Display,
            Note = choice.Note,
            IsSelected = choice.IsSelected,
            Tag = choice.Key,
        })
        .ToList();

    private static List<SplitKey> ChosenKeys(ItemsControl list) =>
        (list.ItemsSource as IEnumerable<PickItem> ?? [])
        .Where(item => item.IsSelected)
        .Select(item => item.Tag)
        .OfType<SplitKey>()
        .ToList();

    private static void WriteKeys(List<SplitKey> keys, Action<List<string>> setValues, Action<List<List<string>>> setKeys)
    {
        bool single = keys.All(key => key.Count == 1);
        setValues(single ? keys.Select(key => key.Values[0]).ToList() : []);
        setKeys(single ? [] : keys.Select(key => key.Values.ToList()).ToList());
    }

    private List<PickItem> SheetItems(IEnumerable<string> selected)
    {
        var chosen = selected.ToHashSet(StringComparer.OrdinalIgnoreCase);
        var hidden = (_host.State.Outline?.Sheets ?? [])
            .Where(sheet => !sheet.IsVisible)
            .Select(sheet => sheet.Name)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        string? dataSheet = _host.State.Data?.SheetName;

        // Bez odczytanego raportu zostają arkusze z ustawień - inaczej wyjście z tego kroku by je skasowało.
        List<string> names = _host.State.Outline is null ? chosen.ToList() : _host.State.SheetNames;
        return names
            .Select(name => new PickItem
            {
                Text = name,
                Note = Note(name),
                IsSelected = chosen.Contains(name),
            })
            .ToList();

        string Note(string name)
        {
            var notes = new List<string>();
            if (hidden.Contains(name)) notes.Add("ukryty");
            if (string.Equals(name, dataSheet, StringComparison.OrdinalIgnoreCase))
                notes.Add("arkusz z danymi - można go usunąć, tabele przestawne mają własny cache");
            return notes.Count == 0 ? "" : "(" + string.Join(", ", notes) + ")";
        }
    }

    /// <summary>Arkusze jednego pliku. Wspólne są oznaczone, bo zaznaczanie ich tutaj niczego nie zmienia.</summary>
    private List<PickItem> GroupSheetItems(IEnumerable<string> selected)
    {
        HashSet<string> common = Chosen(ListaArkuszyWspolnych).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return SheetItems(selected)
            .Select(item => !common.Contains(item.Text) ? item : new PickItem
            {
                Text = item.Text,
                Note = "(jest już we wspólnych)",
                IsSelected = item.IsSelected,
            })
            .ToList();
    }

    private static List<string> Chosen(ItemsControl list) =>
        (list.ItemsSource as IEnumerable<PickItem> ?? [])
        .Where(item => item.IsSelected)
        .Select(item => item.Text)
        .ToList();

    private void ShowMode()
    {
        PanelReguly.Visibility = TrybReguly.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        PanelGrup.Visibility = TrybGrup.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        PanelWartosci.Visibility = TrybNaWartosc.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        ShowRulePreview();
    }

    /// <summary>
    /// Kto przechodzi z ręcznych plików na regułę, dostaje na start te same pominięte wartości - inaczej trafiłyby do
    /// pliku ze wszystkim, choć dotąd nie było ich nigdzie.
    /// </summary>
    private void SkipWhatGroupsLeftOut()
    {
        if (_groups.Count == 0 || _host.State.CurrentPass.Rule is not null || SkippedKeys().Count > 0) return;

        List<SplitKey> left = Recipients.Unassigned(_host.State.CurrentDraft.Keys.Select(entry => entry.Key), KeysInGroups());
        if (left.Count == 0) return;

        _filling = true;
        try
        {
            FileRule rule = ReadRule();
            WriteKeys(left, values => rule.Skip = values, keys => rule.SkipKeys = keys);
            ShowRule(rule);
        }
        finally
        {
            _filling = false;
        }
    }

    private void Tryb_Changed(object sender, RoutedEventArgs e)
    {
        if (_filling) return;
        if (ReferenceEquals(sender, TrybReguly)) SkipWhatGroupsLeftOut();
        ShowMode();
        ShowUnassigned();
    }

    private void Grupa_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_filling) return;
        SaveEditor();
        SelectGroup(ListaGrup.SelectedItem as RecipientGroup);
    }

    private void SaveEditor()
    {
        if (_editing is null) return;

        RecipientGroup group = _editing;
        group.Name = PoleNazwaGrupy.Text.Trim();
        group.SheetsToKeep = Chosen(ListaArkuszyGrupy);
        WriteKeys(ChosenKeys(ListaWartosciGrupy), values => group.Values = values, keys => group.Keys = keys);
    }

    private static string AutoName(IReadOnlyList<SplitKey> keys) => keys.Count switch
    {
        0 => "",
        1 => keys[0].Display,
        2 => $"{keys[0].Display} + {keys[1].Display}",
        _ => $"{keys[0].Display} + {keys[1].Display} i {keys.Count - 2} inn.",
    };

    private void RefreshAutoName()
    {
        if (_editing is null || _namedByUser.Contains(_editing)) return;

        string name = AutoName(ChosenKeys(ListaWartosciGrupy));
        if (name.Length == 0) return;

        _editing.Name = name;

        _filling = true;
        try
        {
            PoleNazwaGrupy.Text = name;
            RefreshGroupList();
        }
        finally
        {
            _filling = false;
        }
    }

    private void RefreshFileNamePreview()
    {
        string name = PoleNazwaGrupy.Text.Trim();

        PodgladNazwyPliku.Text = name.Length == 0
            ? "Wpisz nazwę - to ona trafia do nazwy pliku."
            : $"Powstanie plik: {_host.State.Config.ForPass(_host.State.CurrentPass).OutputFileNameFor(name)}";
    }

    private void RefreshGroupList()
    {
        object? selected = ListaGrup.SelectedItem;
        ListaGrup.ItemsSource = null;
        ListaGrup.ItemsSource = _groups;
        ListaGrup.SelectedItem = selected;
    }

    private void SelectGroup(RecipientGroup? group)
    {
        _editing = group;
        _filling = true;
        try
        {
            ListaGrup.SelectedItem = group;
            EdytorGrupy.Visibility = group is null ? Visibility.Hidden : Visibility.Visible;
            PrzyciskUsun.IsEnabled = group is not null;

            PoleNazwaGrupy.Text = group?.Name ?? "";
            ListaWartosciGrupy.ItemsSource = KeyItems(group?.RequestedKeys() ?? []);
            ListaArkuszyGrupy.ItemsSource = GroupSheetItems(group?.SheetsToKeep ?? []);
            RefreshFileNamePreview();
        }
        finally
        {
            _filling = false;
        }
    }

    private void NazwaGrupy_Changed(object sender, TextChangedEventArgs e)
    {
        if (_filling || _editing is null) return;

        _namedByUser.Add(_editing);
        _editing.Name = PoleNazwaGrupy.Text.Trim();

        _filling = true;
        try
        {
            RefreshGroupList();
        }
        finally
        {
            _filling = false;
        }

        RefreshFileNamePreview();
    }

    private void Ptaszek_Click(object sender, RoutedEventArgs e)
    {
        if (_filling) return;
        ShowUnassigned();
        if (TrybReguly.IsChecked == true) ShowRulePreview();
        if (_editing is null || TrybGrup.IsChecked != true) return;

        if (sender is FrameworkElement { DataContext: PickItem clicked } && ListaArkuszyWspolnych.Items.Contains(clicked))
            ListaArkuszyGrupy.ItemsSource = GroupSheetItems(Chosen(ListaArkuszyGrupy));

        RefreshAutoName();
        RefreshFileNamePreview();
    }

    private void NazwaZWartosci_Click(object sender, RoutedEventArgs e)
    {
        if (_editing is null) return;

        List<SplitKey> keys = ChosenKeys(ListaWartosciGrupy);
        if (keys.Count == 0)
        {
            PodgladNazwyPliku.Text = "Najpierw zaznacz po lewej, czyje dane trafią do tego pliku.";
            return;
        }

        _namedByUser.Remove(_editing);
        RefreshAutoName();
        RefreshFileNamePreview();
    }

    private void Dodaj_Click(object sender, RoutedEventArgs e)
    {
        SaveEditor();

        var group = new RecipientGroup { Name = $"Plik {_groups.Count + 1}" };
        _groups.Add(group);

        _filling = true;
        try
        {
            ListaGrup.ItemsSource = null;
            ListaGrup.ItemsSource = _groups;
        }
        finally
        {
            _filling = false;
        }

        SelectGroup(group);
        ShowUnassigned();
    }

    private void Usun_Click(object sender, RoutedEventArgs e)
    {
        if (ListaGrup.SelectedItem is not RecipientGroup group) return;

        _groups.Remove(group);
        _namedByUser.Remove(group);
        _editing = null;

        _filling = true;
        try
        {
            ListaGrup.ItemsSource = null;
            ListaGrup.ItemsSource = _groups;
        }
        finally
        {
            _filling = false;
        }

        SelectGroup(_groups.FirstOrDefault());
        ShowUnassigned();
    }
}
