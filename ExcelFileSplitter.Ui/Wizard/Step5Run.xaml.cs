using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Engine;

namespace ExcelFileSplitter.Ui.Wizard;

public partial class Step5Run : UserControl, IWizardStep
{
    private const string Blocking = "#B00020";
    private const string Advisory = "#8A5300";

    private static readonly Brush AdvisoryBrush = new SolidColorBrush(Color.FromRgb(0x8A, 0x53, 0x00));

    private readonly IWizardHost _host;

    private List<PassRun> _runs = [];

    /// <summary>Czy plan pochodzi ze sprawdzonego skoroszytu, a nie tylko z podglądu cache.</summary>
    private bool _inspected;

    private StartNeeds _needs = StartNeeds.Nothing;

    /// <summary>Co użytkownik wybrał w sprawie świeżych danych; null = jeszcze nic, więc podpowiada program.</summary>
    private bool? _freshDataChosen;

    private string? _reportPath;

    /// <summary>Pliki z ostatniego podziału, które wolno wysłać.</summary>
    private List<MailFile> _mailFiles = [];

    private HashSet<string> _alreadyDrafted = [];

    private int _planned;

    private List<PlanRow> _plan = [];

    private bool _readyToStart;

    private bool _showingExcelOptions;

    public Step5Run(IWizardHost host)
    {
        _host = host;
        InitializeComponent();
        ListaLogu.ItemsSource = _host.LogLines;
        PolePlikowNaraz.ItemsSource = Enumerable.Range(1, PowerPivotOptions.MaxParallelFiles).ToList();
        PolePlikowNaExcel.ItemsSource = Enumerable.Range(1, PowerPivotOptions.MaxFilesPerExcel).ToList();
    }

    public string Title => "Podsumowanie i podział";

    public async Task EnterAsync()
    {
        Wynik.Text = "";
        PrzyciskStart.IsEnabled = false;
        ClearPlan();

        SplitConfig config = _host.State.Config;
        ShowExcelOptions(config);
        PoleKompletnosc.IsChecked = config.CheckCompleteness;
        PoleRaport.IsChecked = config.SaveReport;

        var blockers = new List<string>();

        try { config.Validate(); }
        catch (Exception ex) { blockers.Add(ex.Message); }

        if (blockers.Count > 0)
        {
            ShowVerdict(blockers, []);
            return;
        }

        await CheckNeedsAsync(blockers);
        if (blockers.Count > 0) ShowVerdict(blockers, []);
        else if (_needs.Any) await PreviewAsync(config);
        else await InspectAsync(config);
    }

    private void ClearPlan()
    {
        StanGotowosci.Text = "Sprawdzam gotowość...";
        StanGotowosci.Foreground = Brushes.Black;
        RamkaProblemow.Visibility = Visibility.Collapsed;
        PanelEtapow.Visibility = Visibility.Collapsed;
        StarePliki.Visibility = Visibility.Collapsed;
        ListaPlanu.ItemsSource = null;
        _plan = [];
        _runs = [];
        _inspected = false;
        _freshDataChosen = null;
        _planned = 0;
    }

    /// <summary>Sprawdza po plikach na dysku, czy przed podziałem trzeba coś przygotować.</summary>
    private async Task CheckNeedsAsync(List<string> blockers)
    {
        SplitConfig config = _host.State.Config;
        try
        {
            _needs = await Task.Run(() => StartNeeds.Check(config, DateTime.Now));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
        {
            _needs = StartNeeds.Nothing;
            blockers.Add($"nie udało się sprawdzić skoroszytu roboczego ani cache: {ex.Message.Trim()}");
        }
        ShowNeeds();
    }

    private void ShowNeeds()
    {
        SplitConfig config = _host.State.Config;
        bool usesCache = config.Mode == SplitMode.PowerPivot && config.PowerPivot is { UseCache: true, CacheFolder.Length: > 0 };

        PanelEtapow.Visibility = usesCache || _needs.PrepareBecause is not null ? Visibility.Visible : Visibility.Collapsed;

        OpisPrzygotowania.Text = _needs.PrepareBecause is { } why ? $"Start najpierw przygotuje skoroszyt roboczy: {why}." : "";
        OpisPrzygotowania.Visibility = _needs.PrepareBecause is null ? Visibility.Collapsed : Visibility.Visible;

        PoleSwiezeDane.Visibility = OpisSwiezychDanych.Visibility = usesCache ? Visibility.Visible : Visibility.Collapsed;
        PoleSwiezeDane.IsChecked = usesCache && (_needs.CacheRequired || (_freshDataChosen ?? _needs.SuggestCache));
        PoleSwiezeDane.IsEnabled = !_needs.CacheRequired;
        PoleSwiezeDane.Content = _needs.CacheBuiltAt is { } builtAt
            ? $"Najpierw pobierz świeże dane ze źródeł (obecne są z {builtAt:dd.MM.yyyy HH:mm})"
            : "Najpierw pobierz świeże dane ze źródeł";
        ShowFreshDataNote();
    }

    private void ShowFreshDataNote() =>
        OpisSwiezychDanych.Text =
            _needs.CacheMissing.Count > 0 ? $"Bez tego nie da się zacząć: w cache nie ma jeszcze tabel {string.Join(", ", _needs.CacheMissing)}."
            : _needs.CacheUnfinished ? "Bez tego nie da się zacząć: ostatni cache nie został dokończony albo nie przeszedł kontroli."
            : PoleSwiezeDane.IsChecked == true ? "To najdłuższy etap. Odznacz, jeśli pliki mają powstać z danych, które program już ma."
            : _needs.CacheBuiltAt is { } builtAt ? $"Pliki powstaną z danych z {builtAt:dd.MM.yyyy HH:mm}."
            : "";

    private void SwiezeDane_Click(object sender, RoutedEventArgs e)
    {
        _freshDataChosen = PoleSwiezeDane.IsChecked;
        ShowFreshDataNote();
    }

    /// <summary>Przed przygotowaniem albo odświeżeniem danych Excel nie ma jeszcze czego sprawdzać, więc lista plików jest z cache.</summary>
    private async Task PreviewAsync(SplitConfig config)
    {
        try
        {
            _runs = await _host.RunAsync(
                "Czytam odbiorców z cache", (_, reporter) => SplitRun.Preview(config, reporter));
        }
        catch (Exception ex)
        {
            _runs = [];
            _host.Log(new ProgressLine(ProgressKind.Warning, $"nie udało się odczytać odbiorców z cache: {ex.Message.Trim()}"));
        }

        _inspected = false;
        _planned = SplitRun.FileCount(_runs);
        ShowPlan();
        ShowStaleFiles();
        ShowVerdict([], []);
    }

    private async Task InspectAsync(SplitConfig config)
    {
        try
        {
            _runs = await _host.RunAsync(
                "Sprawdzam skoroszyt przed podziałem",
                (workspace, reporter) => workspace.InspectAll(config, reporter));
        }
        catch (Exception ex)
        {
            _runs = [];
            ShowVerdict([$"nie udało się sprawdzić skoroszytu: {ex.Message}"], []);
            return;
        }

        foreach (string warning in SplitRun.Warnings(_runs)) _host.Log(new ProgressLine(ProgressKind.Warning, warning));
        ShowInspected();
    }

    private void ShowInspected()
    {
        _inspected = true;
        _planned = SplitRun.FileCount(_runs);
        ShowPlan();
        ShowStaleFiles();
        ShowVerdict([], [.. SplitRun.Readiness(_runs), .. SplitRun.Problems(_runs)]);
    }

    public void Flush() { }

    public Task<string?> LeaveAsync() => Task.FromResult<string?>(null);

    private void ShowPlan()
    {
        NaglowekPlanu.Text =
            _runs.Count == 0 ? "Listę plików program ułoży, gdy pobierze dane"
            : _runs.Count > 1 ? $"Pliki do utworzenia ({_planned}, z {_runs.Count} podziałów)"
            : _inspected ? $"Pliki do utworzenia ({_planned})"
            : $"Pliki do utworzenia ({_planned}, według danych z ostatniego cache)";

        KolumnaPodzialu.Width = _runs.Count > 1 ? 130 : 0;

        // Kto wybrał część plików, nie dostanie nagle wszystkich tylko dlatego, że plan ułożył się od nowa.
        bool allChosen = _plan.All(row => row.Selected);
        HashSet<string> chosenBefore = _plan.Where(row => row.Selected).Select(row => row.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);

        _plan = _runs
            .SelectMany(run => run.Plan.Files.Select(file =>
            {
                string path = run.Config.OutputPathFor(file.Name);
                return new PlanRow(
                    path,
                    Path.GetFileName(path),
                    DescribeOnDisk(path),
                    run.Label,
                    file.IsGroup ? string.Join(", ", file.KeyLabels) : file.Name,
                    file.SheetsToKeep.Count == 0 ? "(brak)" : string.Join(", ", file.SheetsToKeep))
                {
                    Selected = allChosen || chosenBefore.Contains(path),
                };
            }))
            .ToList();

        ListaPlanu.ItemsSource = _plan;
        ShowSelectionCount();
    }

    private static string DescribeOnDisk(string path)
    {
        try
        {
            return System.IO.File.Exists(path)
                ? $"z {System.IO.File.GetLastWriteTime(path):dd.MM HH:mm}"
                : "";
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return "";
        }
    }

    private void ZaznaczWszystkie_Click(object sender, RoutedEventArgs e)
    {
        foreach (PlanRow row in _plan) row.Selected = true;
        ShowSelectionCount();
    }

    private void OdznaczIstniejace_Click(object sender, RoutedEventArgs e)
    {
        foreach (PlanRow row in _plan) row.Selected = !row.Exists;
        ShowSelectionCount();
    }

    private void Wybor_Changed(object sender, RoutedEventArgs e) => ShowSelectionCount();

    private void ShowSelectionCount()
    {
        int chosen = _plan.Count(row => row.Selected);
        int existing = _plan.Count(row => row.Exists && !row.Selected);

        PrzyciskStart.Content = chosen == _plan.Count ? "Start" : $"Start ({chosen} z {_plan.Count})";
        PrzyciskStart.IsEnabled = _readyToStart && (chosen > 0 || _plan.Count == 0);

        LicznikWyboru.Text = chosen == _plan.Count
            ? ""
            : $"Powstanie {chosen} z {_plan.Count} plików. Pozostałe {_plan.Count - chosen} " +
              (existing > 0
                  ? $"zostaną w folderze nietknięte (w tym {existing} już istniejących) - sprawdź ich datę, zanim je wyślesz."
                  : "nie powstaną.");
        LicznikWyboru.Foreground = chosen == _plan.Count ? Brushes.Black : Brushes.SaddleBrown;
    }

    private void ShowStaleFiles()
    {
        List<StaleOutput> stale = SplitRun.StaleOutputFiles(_runs);
        StarePliki.Visibility = Visibility.Collapsed;
        if (stale.Count == 0) return;

        StarePliki.Text = "Uwaga: " + string.Join("  ", stale.Select(folder => folder.Describe()));
        StarePliki.Visibility = Visibility.Visible;
    }

    private void ShowVerdict(List<string> blockers, List<string> findings)
    {
        bool skipped = _host.State.SkipReadinessCheck;
        List<string> notes = SplitRun.LeftOut(_runs);
        if (!_inspected) notes.AddRange(SplitRun.Problems(_runs));

        ListaProblemow.ItemsSource = blockers.Select(text => new ProblemRow(text, Blocking))
            .Concat(findings.Select(text => new ProblemRow(text, skipped ? Advisory : Blocking)))
            .Concat(notes.Select(text => new ProblemRow($"Uwaga: {text}", Advisory)))
            .ToList();
        RamkaProblemow.Visibility = blockers.Count + findings.Count + notes.Count == 0 ? Visibility.Collapsed : Visibility.Visible;

        // Bez sprawdzonego skoroszytu plan może być pusty, bo danych jeszcze nie ma. Resztę sprawdzi Start, zanim zacznie dzielić.
        _readyToStart = blockers.Count == 0 && (!_inspected || (_planned > 0 && (findings.Count == 0 || skipped)));
        ShowSelectionCount();

        if (blockers.Count > 0)
        {
            StanGotowosci.Text = "Nie można zacząć podziału - popraw poniższe:";
            StanGotowosci.Foreground = Brushes.Firebrick;
        }
        else if (!_inspected)
        {
            StanGotowosci.Text = "Gotowe do startu. Zanim powstanie pierwszy plik, program sprawdzi skoroszyt i dane, a zatrzyma się " +
                                 "tylko wtedy, gdy coś będzie wymagało decyzji." +
                                 (notes.Count > 0 ? " Przed startem przeczytaj uwagi:" : "");
            StanGotowosci.Foreground = Brushes.DarkGreen;
        }
        else if (_planned == 0)
        {
            StanGotowosci.Text = "Nie ma czego tworzyć - wróć do kroku „Kto co dostaje” i wskaż, dla kogo mają powstać pliki.";
            StanGotowosci.Foreground = Brushes.Firebrick;
        }
        else if (findings.Count == 0)
        {
            StanGotowosci.Text = (_runs.Count > 1
                ? $"Gotowe do podziału: {_planned} plik(ów) z {_runs.Count} podziałów."
                : $"Gotowe do podziału: {_planned} plik(ów).") +
                (notes.Count > 0 ? " Przed startem przeczytaj uwagi:" : "");
            StanGotowosci.Foreground = Brushes.DarkGreen;
        }
        else if (skipped)
        {
            StanGotowosci.Text = $"Kontrola gotowości zgłasza zastrzeżenia ({findings.Count}), ale start został " +
                                 "odblokowany na Twoje życzenie. Przeczytaj je, zanim uruchomisz podział:";
            StanGotowosci.Foreground = AdvisoryBrush;
        }
        else
        {
            StanGotowosci.Text = "Nie można zacząć podziału - popraw poniższe:";
            StanGotowosci.Foreground = Brushes.Firebrick;
        }
    }

    private async void Start_Click(object sender, RoutedEventArgs e)
    {
        if (!_readyToStart) return;

        HashSet<string> chosen = _plan.Where(row => row.Selected).Select(row => row.Path).ToHashSet();
        if (chosen.Count == 0 && _plan.Count > 0) return;

        SplitConfig config = _host.State.Config;
        var order = new StartOrder
        {
            Prepare = _needs.PrepareBecause is not null,
            BuildCache = PoleSwiezeDane.Visibility == Visibility.Visible && PoleSwiezeDane.IsChecked == true,
            Inspected = _inspected ? _runs : null,
            Known = StartKnown.From(_runs),
            OnlyThese = chosen.Count == _plan.Count ? null : chosen,
            IgnoreReadiness = _host.State.SkipReadinessCheck,
        };

        PrzyciskStart.IsEnabled = false;
        PrzyciskPrzerwij.IsEnabled = true;
        UstawieniaExceli.IsEnabled = PanelEtapow.IsEnabled = Dodatki.IsEnabled = false;
        PrzyciskRaport.Visibility = PrzyciskMaile.Visibility = Visibility.Collapsed;
        Wynik.Text = "";
        _host.LogLines.Clear();
        _host.BackUpSettings();

        if (chosen.Count < _plan.Count)
            _host.Log(new ProgressLine(ProgressKind.Warning,
                $"powstanie {chosen.Count} z {_plan.Count} plików - pozostałe zostają w folderze " +
                "nietknięte i NIE są sprawdzane w tym przebiegu"));

        try
        {
            StartResult result = await _host.RunCancellableAsync(
                order.Prepare || order.BuildCache ? "Przygotowuję dane i dzielę raport" : $"Dzielę plik na {chosen.Count} części",
                (workspace, reporter, token) => workspace.Start(config, order, reporter, token));

            await ShowResultAsync(result);
        }
        catch (Exception ex)
        {
            Wynik.Text = $"Podział przerwany błędem: {ex.Message}";
            Wynik.Foreground = Brushes.Firebrick;
            _host.Log(new ProgressLine(ProgressKind.Warning, ex.Message));

            // Skoroszyt albo cache mógł się już zmienić, więc wcześniejsze sprawdzenie nie musi być aktualne.
            _inspected = _inspected && !order.Prepare && !order.BuildCache;
            await CheckNeedsAsync([]);
        }
        finally
        {
            PrzyciskPrzerwij.IsEnabled = false;
            UstawieniaExceli.IsEnabled = PanelEtapow.IsEnabled = Dodatki.IsEnabled = true;
            ShowSelectionCount();
        }
    }

    private async Task ShowResultAsync(StartResult result)
    {
        if (result.CacheBuilt) _freshDataChosen = false;
        if (result.Prepared || result.CacheBuilt || result.Stopped) await CheckNeedsAsync([]);

        // Gdy przebieg stanął na przygotowaniach, następny Start musi je dokończyć i sprawdzić skoroszyt od nowa.
        if (_needs.MustRun || result.Runs.Count == 0)
        {
            _inspected = false;
            ShowVerdict([], []);
        }
        else
        {
            _runs = result.Runs;
            if (!result.Stopped) _plan = [];
            ShowInspected();
        }

        if (!result.Stopped)
        {
            ShowOutcomes(result.Outcomes, result.Planned);
            _mailFiles = await Task.Run(() => MailFile.From(result.Outcomes));
            _alreadyDrafted = [];
            PrzyciskMaile.Visibility = _mailFiles.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            _reportPath = result.ReportPath;
            PrzyciskRaport.Visibility = _reportPath is null ? Visibility.Collapsed : Visibility.Visible;
            return;
        }

        foreach (string reason in result.StoppedBecause) _host.Log(new ProgressLine(ProgressKind.Warning, reason));
        ListaProblemow.ItemsSource = result.StoppedBecause.Select(text => new ProblemRow(text, Blocking)).ToList();
        RamkaProblemow.Visibility = Visibility.Visible;
        StanGotowosci.Text = "Zatrzymałem się przed podziałem. Żaden plik jeszcze nie powstał:";
        StanGotowosci.Foreground = Brushes.Firebrick;

        Wynik.Text = _readyToStart
            ? "Jeśli tak ma być, kliknij Start jeszcze raz - gotowe etapy się nie powtórzą."
            : "Popraw to, co wyżej, i wróć do tego kroku.";
        Wynik.Foreground = AdvisoryBrush;
    }

    private void ShowOutcomes(List<SplitOutcome> outcomes, int planned)
    {
        List<SplitOutcome> rejected = outcomes.Where(outcome => !outcome.Ok).ToList();

        foreach (SplitOutcome outcome in rejected)
        {
            _host.Log(new ProgressLine(ProgressKind.Warning,
                $"{outcome.FileName}: {outcome.Error ?? outcome.Verification?.Summary() ?? "kontrola nie przeszła"}"));
        }

        if (rejected.Count > 0)
        {
            Wynik.Text = $"Gotowych plików: {outcomes.Count - rejected.Count} z {planned}. " +
                         $"{rejected.Count} NIE przeszło kontroli - mają w nazwie _NIE_WYSYŁAĆ i nie wolno ich wysyłać.";
            Wynik.Foreground = Brushes.Firebrick;
            return;
        }

        int doubtful = outcomes.Count(outcome => outcome.Doubts.Count > 0);
        Wynik.Text = (outcomes.Count < planned
            ? $"Przerwano. Gotowych i sprawdzonych plików: {outcomes.Count} z {planned}."
            : $"Gotowe: {outcomes.Count} plik(ów), każdy sprawdzony.") +
            (doubtful > 0 ? $" W {doubtful} może brakować wierszy - szczegóły są w logu." : "");
        Wynik.Foreground = doubtful > 0 ? AdvisoryBrush : Brushes.DarkGreen;
    }

    private void Przerwij_Click(object sender, RoutedEventArgs e)
    {
        _host.Cancel();
        PrzyciskPrzerwij.IsEnabled = false;
        _host.Log(new ProgressLine(ProgressKind.Warning, "Przerywam, gdy skończy się to, co jest teraz w toku..."));
    }

    private void ShowExcelOptions(SplitConfig config)
    {
        UstawieniaExceli.Visibility = config.Mode == SplitMode.PowerPivot ? Visibility.Visible : Visibility.Collapsed;

        _showingExcelOptions = true;
        PolePlikowNaraz.SelectedItem = config.PowerPivot.ParallelFiles is >= 1 and <= PowerPivotOptions.MaxParallelFiles
            ? config.PowerPivot.ParallelFiles
            : null;
        PolePlikowNaExcel.SelectedItem = config.PowerPivot.FilesPerExcel is >= 1 and <= PowerPivotOptions.MaxFilesPerExcel
            ? config.PowerPivot.FilesPerExcel
            : null;
        _showingExcelOptions = false;
    }

    private void UstawieniaExceli_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_showingExcelOptions) return;

        foreach (SplitConfig config in _runs.Select(run => run.Config).Prepend(_host.State.Config))
        {
            if (PolePlikowNaraz.SelectedItem is int atOnce) config.PowerPivot.ParallelFiles = atOnce;
            if (PolePlikowNaExcel.SelectedItem is int perExcel) config.PowerPivot.FilesPerExcel = perExcel;
        }
    }

    private void Dodatki_Click(object sender, RoutedEventArgs e)
    {
        foreach (SplitConfig config in _runs.Select(run => run.Config).Prepend(_host.State.Config))
        {
            config.CheckCompleteness = PoleKompletnosc.IsChecked == true;
            config.SaveReport = PoleRaport.IsChecked == true;
        }
    }

    private void Maile_Click(object sender, RoutedEventArgs e)
    {
        if (_mailFiles.Count == 0) return;
        new MailWindow(_host, _mailFiles, _alreadyDrafted) { Owner = Window.GetWindow(this) }.ShowDialog();
    }

    private void Raport_Click(object sender, RoutedEventArgs e)
    {
        if (_reportPath is null) return;
        try
        {
            Process.Start(new ProcessStartInfo(_reportPath) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is Win32Exception or IOException)
        {
            _host.Log(new ProgressLine(ProgressKind.Warning, $"nie udało się otworzyć raportu {_reportPath}: {ex.Message.Trim()}"));
        }
    }

    public sealed class PlanRow(string path, string file, string onDisk, string pass, string values, string sheets)
        : INotifyPropertyChanged
    {
        private bool _selected = true;

        public string Path { get; } = path;
        public string File { get; } = file;

        public string OnDisk { get; } = onDisk;

        public string Pass { get; } = pass;
        public string Values { get; } = values;
        public string Sheets { get; } = sheets;

        public bool Selected
        {
            get => _selected;
            set
            {
                if (_selected == value) return;
                _selected = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Selected)));
            }
        }

        public bool Exists => OnDisk.Length > 0;

        public event PropertyChangedEventHandler? PropertyChanged;
    }

    public sealed record ProblemRow(string Text, string Color);
}
