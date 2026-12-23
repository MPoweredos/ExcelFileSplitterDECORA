using System.Text;
using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class StartSequenceTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-start-{Guid.NewGuid():N}");
    private readonly List<string> _done = [];
    private readonly Recorder _log = new();

    public StartSequenceTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private sealed class Recorder : IProgressReporter
    {
        public List<string> Lines { get; } = [];
        public void Step(string message) => Lines.Add(message);
        public void Detail(string message) => Lines.Add(message);
        public void Warning(string message) => Lines.Add(message);
    }

    private SplitConfig Config() => new()
    {
        Mode = SplitMode.PowerPivot,
        SourceWorkbook = Path.Combine(_folder, "Raport.xlsx"),
        OutputFolder = Path.Combine(_folder, "out"),
        SplitColumn = "Opiekun",
        SheetsToKeep = ["Raport"],
        PowerPivot = new PowerPivotOptions
        {
            UseCache = true,
            CacheFolder = _folder,
            SplitTable = "dim_Klienci",
            Queries = [new QuerySpec { Name = "dim_Klienci", FilterColumn = "Opiekun", Cache = true }],
        },
    };

    private static PassRun Przebieg(SplitConfig config, string[] people, params string[] tables)
    {
        var info = new WorkbookInfo(
            ["Raport"], ["Raport"], tables.Select(table => new ModelTableInfo(table, [], 1)).ToList(), [],
            people.Select(name => SplitKey.Of(name)).ToList(), new Dictionary<string, string>(), [], [], [], null);
        return new PassRun(config.SplitPasses()[0], config, info, Recipients.BuildPlan(config, info.SplitKeys));
    }

    private StartResult Run(
        StartOrder order, Func<List<PassRun>> inspect, CacheResult? cache = null, CancellationToken cancellation = default) =>
        StartSequence.Run(
            order,
            new StartStages(
                () => _done.Add("skoroszyt"),
                () => { _done.Add("cache"); return cache ?? new CacheResult([], true, []); },
                () => { _done.Add("sprawdzenie"); return inspect(); },
                (runs, only) =>
                {
                    _done.Add("podział");
                    return runs[0].Plan.Files
                        .Where(file => only is null || only.Contains(runs[0].Config.OutputPathFor(file.Name)))
                        .Select(file => new SplitOutcome(file, runs[0].Config.OutputPathFor(file.Name), TimeSpan.Zero, null, null))
                        .ToList();
                }),
            _log, cancellation);

    [Fact]
    public void Start_robi_wszystko_po_kolei_i_mowi_ktory_to_etap()
    {
        StartResult result = Run(
            new StartOrder { Prepare = true, BuildCache = true }, () => [Przebieg(Config(), ["Anna", "Piotr"], "dim_Klienci")]);

        Assert.False(result.Stopped);
        Assert.Equal(["skoroszyt", "cache", "sprawdzenie", "podział"], _done);
        Assert.Equal((2, 2), (result.Planned, result.Outcomes.Count));
        Assert.Contains("=== Etap 2 z 3: świeże dane ze źródeł ===", _log.Lines);
    }

    [Fact]
    public void Sprawdzony_przed_chwila_skoroszyt_nie_jest_sprawdzany_drugi_raz()
    {
        List<PassRun> runs = [Przebieg(Config(), ["Anna"], "dim_Klienci")];

        StartResult result = Run(new StartOrder { Inspected = runs, Known = StartKnown.From(runs) }, () => runs);

        Assert.Equal(["podział"], _done);
        Assert.Single(result.Outcomes);
    }

    [Fact]
    public void Swieze_dane_ktore_nie_przeszly_kontroli_zatrzymuja_przed_podzialem()
    {
        StartResult result = Run(
            new StartOrder { BuildCache = true }, () => throw new InvalidOperationException("nie powinno dojść do sprawdzenia"),
            new CacheResult([], true, ["fact: 10 wierszy zamiast 12"]));

        Assert.True(result.Stopped);
        Assert.False(result.CacheBuilt);
        Assert.Equal(["cache"], _done);
        Assert.Contains("fact: 10 wierszy zamiast 12", result.StoppedBecause);
    }

    [Fact]
    public void Nowa_osoba_objeta_regula_nie_zatrzymuje()
    {
        SplitConfig config = Config();
        StartKnown known = StartKnown.From([Przebieg(config, ["Anna"], "dim_Klienci")]);

        StartResult result = Run(
            new StartOrder { BuildCache = true, Known = known }, () => [Przebieg(config, ["Anna", "Nowa Osoba"], "dim_Klienci")]);

        Assert.False(result.Stopped);
        Assert.Equal(2, result.Outcomes.Count);
    }

    [Fact]
    public void Nowa_osoba_bez_pliku_zatrzymuje_a_znane_braki_nie()
    {
        SplitConfig config = Config();
        config.Values = ["Anna"];
        StartKnown known = StartKnown.From([Przebieg(config, ["Anna", "Piotr"], "dim_Klienci")]);

        StartResult before = Run(
            new StartOrder { BuildCache = true, Known = known }, () => [Przebieg(config, ["Anna", "Piotr"], "dim_Klienci")]);
        Assert.False(before.Stopped);

        StartResult result = Run(
            new StartOrder { BuildCache = true, Known = known }, () => [Przebieg(config, ["Anna", "Piotr", "Zofia"], "dim_Klienci")]);

        string reason = Assert.Single(result.StoppedBecause);
        Assert.Contains("Zofia", reason);
        Assert.DoesNotContain("Piotr", reason);
        Assert.True(result.CacheBuilt);
        Assert.Empty(result.Outcomes);
    }

    [Fact]
    public void Osoba_pominieta_w_regule_nie_jest_nowa_sprawa()
    {
        SplitConfig config = Config();
        config.Rule = new FileRule { Skip = ["Piotr"] };

        Assert.False(Run(new StartOrder(), () => [Przebieg(config, ["Anna", "Piotr"], "dim_Klienci")]).Stopped);
    }

    [Fact]
    public void Tabela_bez_filtra_zatrzymuje_dopoki_uzytkownik_jej_nie_zobaczy()
    {
        List<PassRun> runs = [Przebieg(Config(), ["Anna"], "dim_Klienci", "fact_Marza")];

        StartResult first = Run(new StartOrder { Prepare = true }, () => runs);
        Assert.Contains("fact_Marza", Assert.Single(first.StoppedBecause));
        Assert.True(first.Prepared);

        StartResult second = Run(new StartOrder { Inspected = first.Runs, Known = StartKnown.From(first.Runs) }, () => runs);
        Assert.False(second.Stopped);
        Assert.Equal(["skoroszyt", "sprawdzenie", "podział"], _done);
    }

    [Fact]
    public void Zastrzezenia_kontroli_gotowosci_zatrzymuja_chyba_ze_uzytkownik_je_odblokowal()
    {
        SplitConfig config = Config();
        PassRun run = Przebieg(config, ["Anna"], "dim_Klienci");
        run = run with { Info = run.Info with { OutdatedQueries = ["dim_Klienci"] } };

        Assert.Contains("nie pasuje do ustawień", Assert.Single(Run(new StartOrder(), () => [run]).StoppedBecause));
        Assert.False(Run(new StartOrder { IgnoreReadiness = true }, () => [run]).Stopped);
    }

    [Fact]
    public void Powstaja_tylko_zaznaczone_pliki_nawet_gdy_w_danych_przybylo_osob()
    {
        SplitConfig config = Config();

        StartResult result = Run(
            new StartOrder { BuildCache = true, OnlyThese = new HashSet<string> { config.OutputPathFor("Anna") } },
            () => [Przebieg(config, ["Anna", "Nowa Osoba"], "dim_Klienci")]);

        Assert.Equal("Anna", Assert.Single(result.Outcomes).Recipient.Name);
        Assert.Equal(1, result.Planned);

        StartResult gone = Run(
            new StartOrder { BuildCache = true, OnlyThese = new HashSet<string> { config.OutputPathFor("Kogo Nie Ma") } },
            () => [Przebieg(config, ["Anna"], "dim_Klienci")]);
        Assert.Contains("nie ma już żadnego z zaznaczonych plików", Assert.Single(gone.StoppedBecause));
    }

    [Fact]
    public void Przerwanie_dziala_miedzy_etapami()
    {
        using var source = new CancellationTokenSource();
        source.Cancel();

        StartResult result = Run(new StartOrder { Prepare = true, BuildCache = true }, () => [], cancellation: source.Token);

        Assert.True(result.Stopped);
        Assert.Equal(["skoroszyt"], _done);
    }

    private void Cache(DateTime builtAt)
    {
        File.WriteAllText(Path.Combine(_folder, "dim_Klienci.types.csv"), "");
        string csv = Path.Combine(_folder, "dim_Klienci.csv");
        File.WriteAllText(csv, "Id;Opiekun\r\n1;Anna\r\n2;Piotr\r\n", new UTF8Encoding(true));
        File.SetLastWriteTime(csv, builtAt);
    }

    [Fact]
    public void Bez_skoroszytu_i_cache_start_musi_zrobic_jedno_i_drugie()
    {
        File.WriteAllText(Config().SourceWorkbook, "");

        StartNeeds needs = StartNeeds.Check(Config(), DateTime.Now);

        Assert.Contains("nie ma jeszcze skoroszytu", needs.PrepareBecause);
        Assert.Equal(["dim_Klienci"], needs.CacheMissing);
        Assert.True(needs.CacheRequired);
        Assert.True(needs.MustRun);
    }

    [Fact]
    public void Cache_z_dzisiaj_wystarcza_a_wczorajszy_albo_starszy_od_raportu_jest_do_odswiezenia()
    {
        SplitConfig config = Config();
        var now = new DateTime(2026, 12, 23, 12, 0, 0);
        File.WriteAllText(config.SourceWorkbook, "");
        File.SetLastWriteTime(config.SourceWorkbook, now.AddDays(-7));

        Cache(now.AddHours(-3));
        Assert.False(StartNeeds.Check(config, now).SuggestCache);

        Cache(now.AddDays(-1));
        StartNeeds old = StartNeeds.Check(config, now);
        Assert.True(old.SuggestCache);
        Assert.False(old.CacheRequired);
        Assert.Equal(now.AddDays(-1), old.CacheBuiltAt);

        Cache(now.AddHours(-3));
        File.SetLastWriteTime(config.SourceWorkbook, now.AddHours(-1));
        Assert.True(StartNeeds.Check(config, now).SuggestCache);
    }

    [Fact]
    public void Niedokonczony_cache_trzeba_zbudowac_od_nowa()
    {
        SplitConfig config = Config();
        File.WriteAllText(config.SourceWorkbook, "");
        Cache(DateTime.Now);
        File.WriteAllText(Path.Combine(_folder, "_cache_niegotowy.txt"), "");

        Assert.True(StartNeeds.Check(config, DateTime.Now).CacheRequired);
        Assert.Contains(Preflight.FindProblems(Przebieg(config, ["Anna"]).Info, config, []), problem => problem.Contains("cache nie został dokończony"));
    }

    [Fact]
    public void Podzial_bez_cache_i_zwykly_plik_nie_pytaja_o_swieze_dane()
    {
        SplitConfig config = Config();
        File.WriteAllText(config.SourceWorkbook, "");
        config.PowerPivot.UseCache = false;
        Assert.False(StartNeeds.Check(config, DateTime.Now).SuggestCache);

        config.Mode = SplitMode.Worksheet;
        Assert.Equal(StartNeeds.Nothing, StartNeeds.Check(config, DateTime.Now));
    }

    [Fact]
    public void Skoroszyt_roboczy_starszy_od_raportu_jest_przygotowywany_ponownie()
    {
        SplitConfig config = Config();
        File.WriteAllText(config.PreparedWorkbookPath(), "");
        File.WriteAllText(config.SourceWorkbook, "");
        File.SetLastWriteTime(config.PreparedWorkbookPath(), DateTime.Now.AddHours(-2));

        Assert.Contains("już po przygotowaniu", WorkbookPreparer.WhyPrepareAgain(config));

        File.SetLastWriteTime(config.PreparedWorkbookPath(), DateTime.Now.AddHours(1));
        Assert.Null(WorkbookPreparer.WhyPrepareAgain(config));
    }

    [Fact]
    public void Lista_plikow_z_samego_cache_jest_taka_jak_przy_podziale()
    {
        SplitConfig config = Config();
        Cache(DateTime.Now);
        config.Rule = new FileRule { EverythingName = "TOTAL" };

        PassRun run = Assert.Single(SplitRun.Preview(config, _log));

        Assert.Equal(["Anna", "Piotr", "TOTAL"], run.Plan.Files.Select(file => file.Name).Order());
        Assert.Empty(SplitRun.Problems([run]));
    }
}
