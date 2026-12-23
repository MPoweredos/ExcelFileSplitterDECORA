namespace ExcelFileSplitter.Core;

/// <summary>Co trzeba zrobić, zanim zacznie się podział.</summary>
/// <param name="PrepareBecause">Dlaczego skoroszyt roboczy trzeba przygotować; null = jest dobry.</param>
/// <param name="CacheMissing">Tabele, których nie ma w cache, choć podział ma je stamtąd czytać.</param>
/// <param name="CacheBuiltAt">Z kiedy jest cache; null = podział go nie używa albo jeszcze go nie ma.</param>
/// <param name="CacheIsOld">Cache nie jest z dzisiaj albo raport był zapisany później niż on.</param>
/// <param name="CacheUnfinished">Ostatnie budowanie cache się nie skończyło albo nie przeszło kontroli.</param>
public sealed record StartNeeds(
    string? PrepareBecause, List<string> CacheMissing, DateTime? CacheBuiltAt, bool CacheIsOld, bool CacheUnfinished = false)
{
    public static readonly StartNeeds Nothing = new(null, [], null, false);

    /// <summary>Bez świeżych danych nie da się zacząć.</summary>
    public bool CacheRequired => CacheMissing.Count > 0 || CacheUnfinished;

    public bool SuggestCache => CacheRequired || CacheIsOld;

    /// <summary>Są przygotowania, których nie wolno pominąć.</summary>
    public bool MustRun => PrepareBecause is not null || CacheRequired;

    public bool Any => PrepareBecause is not null || SuggestCache;

    /// <summary>Sprawdza to po samych plikach, bez uruchamiania Excela.</summary>
    public static StartNeeds Check(SplitConfig config, DateTime now)
    {
        if (config.Mode != SplitMode.PowerPivot) return Nothing;

        string? prepare = WorkbookPreparer.WhyPrepareAgain(config);
        if (!config.PowerPivot.UseCache || string.IsNullOrWhiteSpace(config.PowerPivot.CacheFolder))
            return Nothing with { PrepareBecause = prepare };

        string folder = Path.GetFullPath(config.PowerPivot.CacheFolder);
        List<string> tables = config.PowerPivot.Queries.Where(query => query.Cache).Select(query => query.Name).ToList();
        List<string> missing = tables
            .Where(table => !File.Exists(Path.Combine(folder, table + ".csv"))
                            || !File.Exists(Path.Combine(folder, table + ".types.csv")))
            .ToList();
        bool unfinished = ModelCacheBuilder.IsUnfinished(folder);
        if (tables.Count == 0 || missing.Count > 0) return new StartNeeds(prepare, missing, null, false, unfinished);

        DateTime builtAt = tables.Min(table => File.GetLastWriteTime(Path.Combine(folder, table + ".csv")));
        return new StartNeeds(prepare, [], builtAt, builtAt.Date < now.Date || builtAt < File.GetLastWriteTime(config.SourceWorkbook),
            unfinished);
    }
}

/// <summary>
/// Czego użytkownik już wie o podziale, bo zobaczył to przed kliknięciem Start. O tym samym program nie pyta drugi raz.
/// </summary>
public sealed record StartKnown(
    IReadOnlySet<SplitKey> Unassigned, IReadOnlySet<string> WholeTables, IReadOnlySet<string> OtherSpellings)
{
    public static readonly StartKnown Nothing = From([]);

    public static StartKnown From(IReadOnlyList<PassRun> runs) => new(
        runs.SelectMany(run => run.Plan.Unassigned).ToHashSet(),
        runs.SelectMany(run => run.UnconfirmedWholeTables()).ToHashSet(StringComparer.OrdinalIgnoreCase),
        runs.SelectMany(run => run.Info.OtherSpellings).ToHashSet(StringComparer.Ordinal));

    /// <summary>Sprawy, które wyszły dopiero na świeżych danych i wymagają decyzji człowieka.</summary>
    public List<string> NewDecisions(IReadOnlyList<PassRun> runs)
    {
        var decisions = new List<string>();
        foreach (PassRun run in runs)
        {
            string whose = runs.Count > 1 ? $"[{run.Label}] " : "";

            // Pominiętych w regule użytkownik wybrał sam, więc to nie jest nowa sprawa.
            HashSet<SplitKey> decided = run.Config.Rule?.SkippedKeys().ToHashSet() ?? [];
            List<SplitKey> unassigned = run.Plan.Unassigned
                .Where(key => !Unassigned.Contains(key) && !decided.Contains(key)).ToList();
            if (unassigned.Count > 0)
                decisions.Add($"{whose}w świeżych danych są wartości, których nie ma w żadnym pliku: " +
                              $"{SplitValueChanges.Names(unassigned)}. Jeśli mają dostać plik, dodaj je w kroku „Kto co dostaje”");

            List<string> whole = run.UnconfirmedWholeTables().Where(table => !WholeTables.Contains(table)).ToList();
            if (whole.Count > 0)
                decisions.Add($"{whose}każdy plik dostałby w całości tabele: {string.Join(", ", whole)}, bo ustawienia nic o " +
                              "nich nie mówią. Sprawdź je w kroku „Kolumna i filtry”");

            List<string> spellings = run.Info.OtherSpellings.Where(value => !OtherSpellings.Contains(value)).ToList();
            if (spellings.Count > 0)
                decisions.Add($"{whose}ta sama wartość jest w danych zapisana inaczej niż reszta: '{string.Join("', '", spellings)}' - " +
                              "wierszy z takim zapisem nie będzie w żadnym pliku. Ujednolij zapis w Power Query");
        }
        return decisions;
    }
}

/// <summary>Zlecenie: co zrobić po kliknięciu Start.</summary>
public sealed record StartOrder
{
    public bool Prepare { get; init; }

    public bool BuildCache { get; init; }

    /// <summary>Plan sprawdzony przed chwilą w Excelu; null = trzeba go dopiero sprawdzić.</summary>
    public IReadOnlyList<PassRun>? Inspected { get; init; }

    public StartKnown Known { get; init; } = StartKnown.Nothing;

    /// <summary>Tylko te pliki; null = wszystkie z planu, także te, które dojdą po odświeżeniu danych.</summary>
    public IReadOnlySet<string>? OnlyThese { get; init; }

    /// <summary>Użytkownik kazał nie zatrzymywać się na zastrzeżeniach kontroli gotowości.</summary>
    public bool IgnoreReadiness { get; init; }
}

public sealed record StartResult(
    List<PassRun> Runs, List<SplitOutcome> Outcomes, List<string> StoppedBecause, bool Prepared, bool CacheBuilt)
{
    public bool Stopped => StoppedBecause.Count > 0;

    /// <summary>Ile plików miało powstać.</summary>
    public int Planned { get; init; }

    /// <summary>Raport z podziału, jeśli był włączony i dało się go zapisać.</summary>
    public string? ReportPath { get; init; }
}

/// <summary>Kroki, które robi Excel. Osobno od kolejności, żeby kolejność dało się sprawdzić bez Excela.</summary>
public sealed record StartStages(
    Action Prepare, Func<CacheResult> BuildCache, Func<List<PassRun>> Inspect,
    Func<IReadOnlyList<PassRun>, IReadOnlySet<string>?, List<SplitOutcome>> Split);

/// <summary>
/// Jeden przycisk Start: przygotowanie skoroszytu, świeże dane, sprawdzenie, kto w nich jest, i podział. Zatrzymuje się
/// przed podziałem, gdy coś jest nie tak albo gdy świeże dane przyniosły sprawę, o której musi zdecydować człowiek.
/// </summary>
public static class StartSequence
{
    public static StartResult Run(
        StartOrder order, StartStages stages, IProgressReporter reporter, CancellationToken cancellation = default)
    {
        int all = (order.Prepare ? 1 : 0) + (order.BuildCache ? 1 : 0) + 1;
        int number = 0;
        bool prepared = false, cacheBuilt = false;
        List<PassRun> runs = [.. order.Inspected ?? []];

        StartResult Stop(params IEnumerable<string> because) => new(runs, [], because.ToList(), prepared, cacheBuilt);
        const string cancelled = "przerwano na żądanie użytkownika - podział się nie zaczął";

        void Stage(string name)
        {
            if (all > 1) reporter.Step($"=== Etap {++number} z {all}: {name} ===");
        }

        if (order.Prepare)
        {
            Stage("skoroszyt roboczy");
            stages.Prepare();
            prepared = true;
        }

        if (cancellation.IsCancellationRequested) return Stop(cancelled);

        if (order.BuildCache)
        {
            Stage("świeże dane ze źródeł");
            CacheResult cache = stages.BuildCache();
            if (!cache.SelfCheckPassed)
                return Stop(["świeże dane nie przeszły kontroli, więc nie zaczynam podziału:", .. cache.SelfCheckProblems]);
            cacheBuilt = true;
        }

        if (cancellation.IsCancellationRequested) return Stop(cancelled);

        Stage("podział");
        if (order.Inspected is null || prepared || cacheBuilt) runs = stages.Inspect();

        List<string> findings = [.. SplitRun.Readiness(runs), .. SplitRun.Problems(runs)];
        if (findings.Count > 0 && !order.IgnoreReadiness) return Stop(findings);

        List<string> decisions = order.Known.NewDecisions(runs);
        if (decisions.Count > 0) return Stop(decisions);

        int planned = SplitRun.FileCount(runs, order.OnlyThese);
        if (planned == 0)
            return Stop(order.OnlyThese is null
                ? "nie ma ani jednego pliku do utworzenia"
                : "w świeżych danych nie ma już żadnego z zaznaczonych plików");

        if (cancellation.IsCancellationRequested) return Stop(cancelled);

        foreach (string warning in SplitRun.Warnings(runs)) reporter.Warning(warning);
        return new StartResult(runs, stages.Split(runs, order.OnlyThese), [], prepared, cacheBuilt) { Planned = planned };
    }
}
