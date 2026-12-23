using System.Text;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Wizard;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class FileRuleTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-rule-{Guid.NewGuid():N}");

    public FileRuleTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private static List<SplitKey> Klucze(params string[] names) => names.Select(name => SplitKey.Of(name)).ToList();

    private static FileRule Pelna() => new() { CollectiveColumn = "Rejon", EverythingName = "PL_TOTAL", Skip = ["Pozostała"] };

    private SplitConfig Config(FileRule? rule)
    {
        string source = Path.Combine(_folder, "Raport.xlsx");
        File.WriteAllText(source, "");
        return new SplitConfig
        {
            Mode = SplitMode.PowerPivot,
            SourceWorkbook = source,
            OutputFolder = Path.Combine(_folder, "out"),
            SplitColumn = "Opiekun",
            SheetsToKeep = ["Raport"],
            Rule = rule,
            PowerPivot = new PowerPivotOptions
            {
                UseCache = true,
                CacheFolder = _folder,
                SplitTable = "Dane",
                Queries = [new QuerySpec { Name = "Dane", FilterColumn = "Opiekun", Cache = true }],
            },
        };
    }

    private static KeyGrouping Rejony(params (string Key, GroupShare[] Shares)[] keys) =>
        new("Rejon", keys.ToDictionary(key => SplitKey.Of(key.Key), key => key.Shares.ToList()));

    private void Cache(params string[] lines) => File.WriteAllText(
        Path.Combine(_folder, "Dane.csv"), string.Join("\r\n", lines) + "\r\n", new UTF8Encoding(true));

    private static IEnumerable<(string, string)> Pliki(RecipientPlan plan) =>
        plan.Files.Select(file => (file.Name, string.Join(",", file.KeyLabels)));

    [Fact]
    public void Regula_daje_pliki_osobne_zbiorcze_i_ze_wszystkim_bez_pominietych()
    {
        RecipientPlan plan = Recipients.BuildPlan(
            Config(Pelna()), Klucze("Anna", "Jan", "Pozostała", "Zofia"),
            Rejony(("Anna", [new("DIY", 5)]), ("Jan", [new("PROFI", 7)]), ("Pozostała", [new("DIY", 2)]), ("Zofia", [new("diy", 1)])));

        Assert.Equal(
        [
            ("Anna", "Anna"), ("Jan", "Jan"), ("Zofia", "Zofia"),
            ("DIY_TOTAL", "Anna,Zofia"), ("PROFI_TOTAL", "Jan"),
            ("PL_TOTAL", "Anna,Jan,Zofia"),
        ], Pliki(plan));
        Assert.Empty(plan.Problems);
        Assert.Empty(plan.Warnings);
        Assert.Empty(plan.CollectiveNotes);
        Assert.Equal("Pozostała", Assert.Single(plan.Unassigned).Display);
        Assert.All(plan.Files, file => Assert.Equal(["Raport"], file.SheetsToKeep));
        Assert.Equal(
            "plików będzie 6 (osobne: 3; zbiorcze: 2 - DIY_TOTAL (wartości: 2), PROFI_TOTAL (wartości: 1); " +
            "ze wszystkim: PL_TOTAL (wartości: 3))", plan.DescribeRuleFiles());
    }

    [Fact]
    public void Nowa_osoba_w_danych_sama_trafia_do_plikow()
    {
        RecipientPlan plan = Recipients.BuildPlan(
            Config(Pelna()), Klucze("Anna", "Nowa"), Rejony(("Anna", [new("DIY", 5)]), ("Nowa", [new("DIY", 1)])));

        Assert.Contains(("Nowa", "Nowa"), Pliki(plan));
        Assert.Contains(("DIY_TOTAL", "Anna,Nowa"), Pliki(plan));
        Assert.Contains(("PL_TOTAL", "Anna,Nowa"), Pliki(plan));
    }

    [Fact]
    public void Kilka_blednych_wierszy_nie_wrzuca_osoby_do_cudzego_pliku_zbiorczego()
    {
        RecipientPlan plan = Recipients.BuildPlan(
            Config(Pelna()), Klucze("Anna", "Jan"),
            Rejony(("Anna", [new("DIY", 10_000), new("PROFI", 3)]), ("Jan", [new("PROFI", 50)])));

        Assert.Contains(("DIY_TOTAL", "Anna"), Pliki(plan));
        Assert.Contains(("PROFI_TOTAL", "Jan"), Pliki(plan));
        string note = Assert.Single(plan.CollectiveNotes);
        Assert.Contains("Anna (DIY: ", note);
        Assert.Contains("PROFI: 3 wiersze", note);
        Assert.DoesNotContain("Jan", note);
    }

    private static FileRule Laczaca(string name, params string[] values) => new()
    {
        CollectiveColumn = "Rejon", PerValue = false, Join = [new JoinedValues { Name = name, Values = [.. values] }],
    };

    [Fact]
    public void Polaczone_rejony_ida_do_jednego_pliku_a_nowy_rejon_nadal_ma_wlasny()
    {
        RecipientPlan plan = Recipients.BuildPlan(
            Config(Laczaca("PROFI i INVEST", "profi", " INVEST ")), Klucze("Anna", "Ewa", "Jan", "Nowa"),
            Rejony(("Anna", [new("DIY", 5)]), ("Ewa", [new("INVEST", 2)]), ("Jan", [new("PROFI", 7)]), ("Nowa", [new("ONLINE", 1)])));

        Assert.Equal([("DIY_TOTAL", "Anna"), ("ONLINE_TOTAL", "Nowa"), ("PROFI i INVEST_TOTAL", "Ewa,Jan")], Pliki(plan));
        Assert.Empty(plan.Problems);
        Assert.Empty(plan.Warnings);
        Assert.Empty(plan.CollectiveNotes);
    }

    [Fact]
    public void Wiersze_z_polaczonych_rejonow_licza_sie_razem()
    {
        RecipientPlan plan = Recipients.BuildPlan(
            Config(Laczaca("PROFI", "PROFI", "INVEST")), Klucze("Anna", "Jan"),
            Rejony(("Anna", [new("DIY", 6), new("INVEST", 5), new("PROFI", 4)]), ("Jan", [new("INVEST", 3), new("PROFI", 1)])));

        Assert.Equal([("PROFI_TOTAL", "Anna,Jan")], Pliki(plan));
        string note = Assert.Single(plan.CollectiveNotes);
        Assert.Contains("Anna (PROFI: 9 wierszy, DIY: 6 wierszy)", note);
        Assert.DoesNotContain("Jan", note);
    }

    [Fact]
    public void Nazwa_polaczenia_nie_moze_dolozyc_do_pliku_rejonu_ktorego_nikt_nie_wskazal()
    {
        KeyGrouping grouping = Rejony(("Anna", [new("DIY", 5)]), ("Ewa", [new("INVEST", 2)]), ("Jan", [new("PROFI", 7)]));

        RecipientPlan plan = Recipients.BuildPlan(Config(Laczaca("diy", "PROFI", "INVEST")), Klucze("Anna", "Ewa", "Jan"), grouping);

        Assert.Contains("nazwa innej wartości", Assert.Single(plan.Problems));
        Assert.Empty(plan.Files);
    }

    [Fact]
    public void Polaczony_rejon_ktorego_nie_ma_w_danych_jest_zglaszany()
    {
        RecipientPlan plan = Recipients.BuildPlan(
            Config(Laczaca("PROFI", "PROFI", "INVEST")), Klucze("Jan"), Rejony(("Jan", [new("PROFI", 7)])));

        Assert.Equal([("PROFI_TOTAL", "Jan")], Pliki(plan));
        Assert.Contains("INVEST", Assert.Single(plan.Warnings));
    }

    [Fact]
    public void Osoba_bez_rejonu_ma_swoj_plik_a_program_mowi_ze_nie_ma_jej_w_zbiorczym()
    {
        KeyGrouping grouping = Rejony(("Anna", [new("DIY", 5)]), ("Jan", []));

        RecipientPlan plan = Recipients.BuildPlan(Config(Pelna()), Klucze("Anna", "Jan"), grouping);
        Assert.Contains(("Jan", "Jan"), Pliki(plan));
        Assert.Contains("pusta dla: Jan", Assert.Single(plan.CollectiveNotes));

        RecipientPlan onlyCollective = Recipients.BuildPlan(
            Config(new FileRule { PerValue = false, CollectiveColumn = "Rejon" }), Klucze("Anna", "Jan"), grouping);
        Assert.Equal([("DIY_TOTAL", "Anna")], Pliki(onlyCollective));
        Assert.Equal("Jan", Assert.Single(onlyCollective.Unassigned).Display);
    }

    [Fact]
    public void Brak_kolumny_laczacej_w_danych_blokuje_podzial()
    {
        RecipientPlan plan = Recipients.BuildPlan(Config(Pelna()), Klucze("Anna"), grouping: null);

        Assert.Contains("kolumny 'Rejon'", Assert.Single(plan.Problems));
    }

    [Fact]
    public void Pominieta_wartosc_ktorej_nie_ma_w_danych_jest_zglaszana_bo_mogla_zmienic_nazwe()
    {
        var rule = new FileRule { Skip = ["Pozostała"] };

        Assert.Contains("Pozostała", Assert.Single(Recipients.BuildPlan(Config(rule), Klucze("Anna", "Pozostałe")).Warnings));
        Assert.Empty(Recipients.BuildPlan(Config(rule), Klucze("Anna", "pozostała")).Warnings);
        Assert.Contains("pomija wszystkie", Assert.Single(Recipients.BuildPlan(Config(rule), Klucze("Pozostała")).Problems));
    }

    [Fact]
    public void Rejon_o_nazwie_osoby_nie_nadpisuje_jej_pliku()
    {
        var rule = new FileRule { CollectiveColumn = "Rejon", CollectiveName = "{value}" };

        RecipientPlan plan = Recipients.BuildPlan(Config(rule), Klucze("Anna", "Jan"), Rejony(("Anna", [new("Jan", 1)]), ("Jan", [new("Jan", 1)])));

        Assert.Contains("ten sam plik", Assert.Single(plan.Problems));
    }

    [Fact]
    public void Podzial_z_cache_sam_ustala_kto_nalezy_do_rejonu()
    {
        Cache("Id;Opiekun;Rejon", "1;Anna;DIY", "2;Anna;DIY", "3;Anna;PROFI", "4;Jan; profi ", "5;Jan;", "6;Ewa;", "7;;DIY");
        SplitConfig config = Config(Pelna());

        WorkbookInfo info = new WorkbookInfo([], [], [], [], [], [], [], [], [], null).WithKeysFromCache(CacheValues.Read(config), config);
        RecipientPlan plan = Recipients.BuildPlan(config, info.SplitKeys, info.Grouping);

        Assert.Equal([("DIY_TOTAL", "Anna"), ("PROFI_TOTAL", "Jan")], Pliki(plan).Where(file => file.Item1.EndsWith("_TOTAL") && file.Item1 != "PL_TOTAL"));
        Assert.Equal([new GroupShare("DIY", 2), new GroupShare("PROFI", 1)], info.Grouping!.SharesOf(SplitKey.Of("Anna")));

        List<string> shown = SplitRun.LeftOut([new PassRun(config.SplitPasses()[0], config, info, plan)]);
        Assert.Contains(shown, note => note.Contains("pusta dla: Ewa"));
        Assert.Contains(shown, note => note.Contains("Anna (DIY: 2 wiersze, PROFI: 1 wiersz)"));
        Assert.Contains(shown, note => note.Contains("bywa pusta (1 wiersz)"));

        config.Rule!.CollectiveColumn = "Dział";
        Assert.Null(CacheValues.Read(config)!.Grouping);
    }

    [Fact]
    public void Program_proponuje_tylko_kolumny_ktore_lacza_odbiorcow()
    {
        var lines = new List<string> { "Nr;Opiekun;Rejon;Email;Miesiąc;Kraj;Dział" };
        string[] people = ["Anna", "Ewa", "Jan", "Zofia"];
        for (int row = 0; row < 600; row++)
        {
            int person = row % people.Length;
            lines.Add($"{row};{people[person]};{(person < 2 ? "DIY" : "PROFI")};{people[person]}@x;{row / 4 % 12};PL;" +
                      (person == 0 && row > 300 ? "B" : person < 3 ? "A" : "B"));
        }
        Cache([.. lines]);

        List<KeyGrouping> suggested = KeyGrouping.Suggest(CacheValues.ReadGroupings(Config(null)));

        Assert.Equal(["Rejon", "Dział"], suggested.Select(grouping => grouping.Column));
        Assert.Equal((2, 4), (suggested[0].ValueCount, suggested[0].KeysInOneValue));
    }

    [Fact]
    public void Regula_sprzeczna_albo_niepelna_nie_przechodzi_kontroli_ustawien()
    {
        Config(Pelna()).Validate();
        Config(null).Validate();

        void Refused(string expected, FileRule rule, Action<SplitConfig>? change = null)
        {
            SplitConfig config = Config(rule);
            change?.Invoke(config);
            Assert.Contains(expected, Assert.Throws<InvalidOperationException>(config.Validate).Message);
        }

        Refused("zostaw jedno z nich", Pelna(), config => config.Values = ["Anna"]);
        Refused("zostaw jedno z nich", Pelna(), config => config.Groups = [new RecipientGroup { Name = "A", Values = ["Anna"] }]);
        Refused("nie tworzy żadnego pliku", new FileRule { PerValue = false });
        Refused("musi zawierać {value}", new FileRule { CollectiveColumn = "Rejon", CollectiveName = "TOTAL" });
        Refused("to kolumna podziału", new FileRule { CollectiveColumn = "opiekun" });
        Refused("wymagają podziału z cache", Pelna(), config => config.PowerPivot.UseCache = false);
        Refused("ma 2 części", new FileRule { SkipKeys = [["A", "B"]] });
        Refused("z której kolumny", new FileRule { Join = [new JoinedValues { Name = "A", Values = ["B"] }] });
        Refused("nie podaje nazwy pliku", Laczaca(" ", "PROFI"));
        Refused("jakie wartości", Laczaca("PROFI", " "));
        Refused("dwa razy", new FileRule
        {
            CollectiveColumn = "Rejon",
            Join = [new JoinedValues { Name = "A", Values = ["PROFI"] }, new JoinedValues { Name = "B", Values = ["profi", "DIY"] }],
        });
    }

    [Fact]
    public void Regula_przezywa_zapis_i_odczyt_ustawien()
    {
        string path = Path.Combine(_folder, "config.json");
        FileRule saved = Pelna();
        saved.Join = [new JoinedValues { Name = "PROFI", Values = ["PROFI", "INVEST"] }];
        Config(saved).SaveTemplate(path);

        var state = new WizardState();
        state.Load(SplitConfig.Load(path), path);
        state.ApplyToConfig();

        FileRule rule = state.Config.Rule!;
        Assert.Equal((true, "Rejon", "{value}_TOTAL", "PL_TOTAL"), (rule.PerValue, rule.CollectiveColumn, rule.CollectiveName, rule.EverythingName));
        Assert.Equal(["Pozostała"], rule.Skip);
        Assert.Equal(["PROFI", "INVEST"], Assert.Single(rule.Join).Values);

        state.UseSplitColumn("Dane", "Kierownik");
        Assert.Null(state.Config.Rule);
    }

    [Fact]
    public void Podglad_w_oknie_liczy_pliki_tak_samo_jak_podzial()
    {
        Cache("Id;Opiekun;Rejon", "1;Anna;DIY", "2;Jan;PROFI", "3;Ewa;DIY", "4;Pozostała;DIY");
        SplitConfig config = Config(Pelna());
        var draft = new PassDraft { Pass = config.SplitPasses()[0], Cached = CacheValues.Read(config) };
        Assert.Contains("nie ma jej w", Assert.Single(draft.Preview(config, Pelna()).Problems));

        draft.Groupings = CacheValues.ReadGroupings(config);

        Assert.Equal(
            Pliki(Recipients.BuildPlan(config, draft.Cached!.Keys.Select(key => key.Key).ToList(), draft.Cached.Grouping)),
            Pliki(draft.Preview(config, Pelna())));

        draft.Cached = CacheValues.Read(config);
        Assert.Null(draft.Groupings);
    }

    [Fact]
    public void Lista_do_adresow_ma_te_same_pliki_co_podzial_i_nie_czyta_cache_bez_potrzeby()
    {
        Cache("Id;Opiekun;Rejon", "1;Anna;DIY", "2;Jan;PROFI", "3;Ewa;INVEST", "4;Pozostała;DIY");
        FileRule rule = Laczaca("PROFI", "PROFI", "INVEST");
        rule.PerValue = true;
        rule.Skip = ["Pozostała"];
        SplitConfig config = Config(rule);
        config.FileNameTemplate = "Raport_{value}.xlsx";

        var state = new WizardState();
        state.Load(config, null);
        Assert.Empty(state.PlannedMailFiles());

        CachedSplitColumn read = CacheValues.Read(config)!;
        state.CurrentDraft.Cached = read;

        List<MailFile> files = state.PlannedMailFiles();
        Assert.Equal(["Anna", "Ewa", "Jan", "DIY_TOTAL", "PROFI_TOTAL"], files.Select(file => file.Recipient));
        Assert.Equal(("Raport_PROFI_TOTAL.xlsx", 2), (files[4].Path, files[4].People));

        Assert.True(CacheValues.IsCurrent(config, read));
        config.SplitColumn = "Rejon";
        Assert.False(CacheValues.IsCurrent(config, read));
        config.SplitColumn = "Opiekun";
        File.SetLastWriteTime(CacheValues.PathOf(config)!, DateTime.Now.AddMinutes(1));
        Assert.False(CacheValues.IsCurrent(config, read));
    }
}
