using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class FilterPlanTests
{
    private const string Opiekun = "Opiekun";

    private static ReportTable Table(string name, params string[] columns) =>
        new(name, name, columns.Select(column => new ModelColumn(column, 0, false)).ToList(), 100);

    private static ModelFacts Facts(
        ReportTable[] tables, ModelRelation[]? relations, params (string Query, string Code)[] codes)
    {
        var queries = tables.Where(table => table.Query is not null).Select(table => table.Query!)
            .Concat(codes.Select(code => code.Query)).Distinct()
            .ToDictionary(
                name => name,
                name => new ReportQuery(name, codes.FirstOrDefault(code => code.Query == name).Code ?? "let a = 1 in a"),
                StringComparer.OrdinalIgnoreCase);
        return new ModelFacts(tables, relations, queries);
    }

    private static readonly ReportTable Klienci = Table("Klienci", "ID", Opiekun, "Miasto");
    private static readonly ReportTable Zamowienia = Table("Zamówienia", "Klient", "Produkt", "Wartość");
    private static readonly ReportTable Pozycje = Table("Pozycje", "Zamówienie", "Ilość");
    private static readonly ReportTable Produkty = Table("Produkty", "ID", "Nazwa");

    private static readonly ModelRelation ZamowieniaKlienci = new("Zamówienia", "Klient", "Klienci", "ID");
    private static readonly ModelRelation ZamowieniaProdukty = new("Zamówienia", "Produkt", "Produkty", "ID");

    private static FilterChoice ChoiceOf(FilterPlan plan, string table) => plan.Tables.Single(row => row.Name == table).Choice;

    private static List<string> Names(IEnumerable<TableFilter> tables) => tables.Select(table => table.Name).ToList();

    private static SplitConfig Config(string table, string column, params QuerySpec[] queries) => new()
    {
        SplitColumn = column,
        PowerPivot = new PowerPivotOptions { SplitTable = table, Queries = [.. queries] },
    };

    [Fact]
    public void Tabela_powiazana_dostaje_filtr_przez_klucz_a_slownik_czeka_na_potwierdzenie()
    {
        FilterPlan plan = FilterPlan.Propose(
            Facts([Zamowienia, Produkty, Klienci], [ZamowieniaKlienci, ZamowieniaProdukty]), "Klienci", Opiekun);

        Assert.Null(plan.Problem());
        Assert.Equal(["Produkty"], Names(plan.Whole));

        List<QuerySpec> queries = plan.ToQueries(new PowerPivotOptions());
        Assert.Equal(["Klienci", "Zamówienia", "Produkty"], queries.Select(query => query.Name));

        Assert.Equal(Opiekun, queries[0].FilterColumn);
        Assert.Null(queries[0].KeyFrom);
        Assert.Equal("Klient", queries[1].FilterColumn);
        Assert.Equal(("Klienci", "ID"), (queries[1].KeyFrom!.Query, queries[1].KeyFrom!.Column));
        Assert.Null(queries[2].FilterColumn);
        Assert.All(queries, query => Assert.True(query.Cache));
    }

    [Fact]
    public void Kalendarz_zawezony_do_dni_z_danymi_jest_zglaszany_a_w_calosci_nie()
    {
        ReportTable kalendarz = Table("Kalendarz", "Data", "Rok");
        ReportTable zamowienia = Table("Zamówienia", "Klient", "Produkt", "Dzień");
        ModelFacts facts = Facts(
            [zamowienia, kalendarz, Produkty, Klienci],
            [ZamowieniaKlienci, ZamowieniaProdukty, new("Zamówienia", "Dzień", "Kalendarz", "Data")]);
        var queries = new Dictionary<string, ReportQuery>(facts.Queries, StringComparer.OrdinalIgnoreCase)
        {
            ["Kalendarz"] = new("Kalendarz", "let a = 1 in a", ["Data", "Rok"], Dates: new HashSet<string> { "Data" }),
            ["Zamówienia"] = new("Zamówienia", "let a = 1 in a", Dates: new HashSet<string> { "Dzień" }),
        };

        FilterPlan plan = FilterPlan.Propose(facts with { Queries = queries }, "Klienci", Opiekun);
        Assert.Equal(["Kalendarz", "Produkty"], Names(plan.Whole).Order());
        Assert.Empty(plan.NarrowedCalendars);

        foreach (string name in new[] { "Kalendarz", "Produkty" })
        {
            TableFilter table = plan.Tables.Single(row => row.Name == name);
            table.Choice = table.Options.Single(option => option.KeyQuery == "Zamówienia");
        }

        Assert.Null(plan.Problem());
        Assert.Equal(["Kalendarz"], Names(plan.NarrowedCalendars));
    }

    [Fact]
    public void Filtr_idzie_dalej_przez_kolejne_powiazania()
    {
        ReportTable zamowienia = Table("Zamówienia", "Nr", "Klient");
        FilterPlan plan = FilterPlan.Propose(
            Facts([Pozycje, zamowienia, Klienci], [new("Pozycje", "Zamówienie", "Zamówienia", "Nr"), ZamowieniaKlienci]),
            "Klienci", Opiekun);

        Assert.Empty(plan.Whole);
        Assert.Equal(new FilterChoice("Zamówienie", "Zamówienia", "Nr"), ChoiceOf(plan, "Pozycje"));
        Assert.Null(plan.Problem());
    }

    [Fact]
    public void Raport_z_jedna_tabela_nie_pyta_o_nic()
    {
        const string column = "Klienci.YR Opiekun Klienta Nazwa";
        ModelFacts facts = Facts([Table("IncomingDane", "Data dok.", column)], [], ("Klienci", "let a = 1 in a"));

        FilterPlan plan = FilterPlan.Propose(facts, "IncomingDane", column);

        Assert.Null(plan.Problem());
        Assert.Empty(plan.Whole);
        QuerySpec query = Assert.Single(plan.ToQueries(new PowerPivotOptions()));
        Assert.Equal(("IncomingDane", column, true), (query.Name, query.FilterColumn, query.Cache));
        Assert.Null(query.KeyFrom);
    }

    [Fact]
    public void Tabela_bez_powiazania_ale_z_ta_sama_kolumna_jest_filtrowana_razem_z_tym_co_od_niej_zalezy()
    {
        ReportTable cele = Table("Cele", "Nr", Opiekun);
        ReportTable raty = Table("Raty", "Cel", "Kwota");
        FilterPlan plan = FilterPlan.Propose(
            Facts([raty, cele, Klienci], [new("Raty", "Cel", "Cele", "Nr")]), "Klienci", Opiekun);

        Assert.Equal(new FilterChoice(Opiekun), ChoiceOf(plan, "Cele"));
        Assert.Equal(new FilterChoice("Cel", "Cele", "Nr"), ChoiceOf(plan, "Raty"));
    }

    [Fact]
    public void Kolumna_o_tej_samej_nazwie_z_innymi_wartosciami_nie_jest_filtrem()
    {
        ReportTable klienci = Table("Klienci", "ID", "Nazwa");
        FilterPlan plan = FilterPlan.Propose(Facts([klienci, Produkty], []), "Klienci", "Nazwa", new HashSet<string> { "Produkty" });

        Assert.Equal(["Produkty"], Names(plan.Whole));
        Assert.Contains("innymi wartościami", plan.Whole[0].Why);
    }

    [Fact]
    public void Nieaktywne_powiazanie_nie_filtruje_samo_ale_mozna_je_wybrac()
    {
        FilterPlan plan = FilterPlan.Propose(
            Facts([Zamowienia, Klienci], [ZamowieniaKlienci with { IsActive = false }]), "Klienci", Opiekun);

        TableFilter zamowienia = Assert.Single(plan.Whole);
        Assert.Contains("nieaktywne", zamowienia.Why);

        zamowienia.Choice = zamowienia.Options.Single(option => option.KeyQuery is not null);
        Assert.Empty(plan.Whole);
        Assert.Null(plan.Problem());
    }

    [Fact]
    public void Nieodczytane_powiazania_daja_same_pytania_a_nie_ciche_przepuszczenie()
    {
        FilterPlan plan = FilterPlan.Propose(Facts([Zamowienia, Klienci], relations: null), "Klienci", Opiekun);

        Assert.Equal(["Zamówienia"], Names(plan.Whole));
        Assert.Contains("Nie udało się odczytać powiązań", plan.Whole[0].Why);
    }

    [Fact]
    public void Slownik_zrobiony_z_tabeli_faktow_nie_moze_dac_jej_kluczy()
    {
        ModelFacts facts = Facts([Zamowienia, Klienci], [ZamowieniaKlienci],
            ("Pośrednie", "let a = Zamówienia in a"), ("Klienci", "Table.Distinct(Pośrednie)"));

        FilterPlan plan = FilterPlan.Propose(facts, "Klienci", Opiekun);

        TableFilter zamowienia = Assert.Single(plan.Whole);
        Assert.Contains("samo z niej korzysta", zamowienia.Why);
        Assert.DoesNotContain(zamowienia.Options, option => option.KeyQuery is not null);
    }

    [Fact]
    public void Klucze_w_kolko_sa_zatrzymane()
    {
        FilterPlan plan = FilterPlan.Propose(Facts([Zamowienia, Klienci, Produkty], [ZamowieniaKlienci, ZamowieniaProdukty]),
            "Klienci", Opiekun);

        plan.Tables.Single(table => table.Name == "Produkty").Choice = new FilterChoice("ID", "Zamówienia", "Produkt");
        Assert.Null(plan.Problem());

        plan.Tables.Single(table => table.Name == "Zamówienia").Choice = new FilterChoice("Produkt", "Produkty", "ID");
        Assert.Contains("nie może brać kluczy", plan.Problem());
    }

    [Fact]
    public void Klucze_z_tabeli_bez_filtra_niczego_nie_odcinaja()
    {
        FilterPlan plan = FilterPlan.Propose(Facts([Zamowienia, Klienci, Produkty], [ZamowieniaKlienci, ZamowieniaProdukty]),
            "Klienci", Opiekun);

        plan.Tables.Single(table => table.Name == "Zamówienia").Choice = new FilterChoice("Produkt", "Produkty", "ID");

        Assert.Contains("niczego by nie odciął", plan.Problem());
    }

    [Fact]
    public void Kolumna_liczona_w_modelu_albo_przemianowana_nie_jest_filtrem()
    {
        var klienci = new ReportTable("Klienci", "Klienci",
            [new("ID", 0, false), new(Opiekun, 0, IsCalculated: true), new("Rejon PP", 0, false)], 10);
        var facts = new ModelFacts([klienci], [], new Dictionary<string, ReportQuery>
        {
            ["Klienci"] = new("Klienci", "1", ["ID", "Rejon"]),
        });

        Assert.Equal(["ID"], facts.FilterableColumns(klienci));
        Assert.Contains("liczy model", FilterPlan.Propose(facts, "Klienci", Opiekun).Problem());
        Assert.Contains("nazywa się inaczej", FilterPlan.Propose(facts, "Klienci", "Rejon PP").Problem());
    }

    [Theory]
    [InlineData(null, true, "nie pochodzi z Power Query")]
    [InlineData("Klienci zapytanie", true, "tę samą nazwę")]
    [InlineData("Klienci", false, "Odśwież wszystko")]
    public void Po_tabeli_ktorej_nie_da_sie_filtrowac_nie_mozna_dzielic(string? query, bool refreshes, string because)
    {
        ReportTable klienci = Klienci with { Query = query, Refreshes = refreshes };

        FilterPlan plan = FilterPlan.Propose(Facts([klienci], []), "Klienci", Opiekun);

        Assert.Contains(because, plan.Problem());
    }

    [Fact]
    public void Powiazana_tabela_spoza_Power_Query_jest_na_liscie_do_potwierdzenia_i_nie_trafia_do_Queries()
    {
        ReportTable zamowienia = Zamowienia with { Query = null };
        FilterPlan plan = FilterPlan.Propose(Facts([zamowienia, Klienci], [ZamowieniaKlienci]), "Klienci", Opiekun);

        Assert.Contains("Łączy się z 'Klienci', ale nie pochodzi z Power Query", Assert.Single(plan.Whole).Why);
        Assert.Equal(["Klienci"], plan.ToQueries(new PowerPivotOptions()).Select(query => query.Name));
    }

    [Fact]
    public void Tabela_z_arkusza_jest_na_liscie_i_nigdy_nie_czyta_z_cache()
    {
        ReportTable zKolumna = Table("Lista", Opiekun) with { InModel = false, Sheet = "Lista" };
        ReportTable bezKolumny = Table("Cennik", "Produkt") with { InModel = false, Sheet = "Cennik" };

        FilterPlan plan = FilterPlan.Propose(Facts([Klienci, zKolumna, bezKolumny], []), "Klienci", Opiekun);

        Assert.Equal(["Cennik"], Names(plan.Whole));
        Assert.False(plan.ToQueries(new PowerPivotOptions()).Single(query => query.Name == "Lista").Cache);
        Assert.DoesNotContain(plan.ToQueries(new PowerPivotOptions()), query => query.Name == "Cennik");
    }

    [Fact]
    public void Skoroszyt_roboczy_wskazany_jako_raport_jest_odrzucany()
    {
        SplitConfig config = Config("Klienci", Opiekun, new QuerySpec { Name = "Klienci", FilterColumn = Opiekun });
        string prepared = WorkbookPreparer.BuildWrappedFormula(config, config.PowerPivot.Queries[0], "1");

        Assert.Contains("oryginalny raport", FilterPlan.Propose(Facts([Klienci], [], ("Klienci", prepared)), "Klienci", Opiekun).Problem());
    }

    [Fact]
    public void Wczytane_ustawienia_przechodza_bez_zmian()
    {
        SplitConfig config = Config("Klienci", Opiekun,
            new QuerySpec { Name = "Klienci", FilterColumn = Opiekun, Cache = false },
            new QuerySpec { Name = "Zamówienia", FilterColumn = "Klient", KeyFrom = new KeyFrom { Query = "Klienci", Column = "ID" } },
            new QuerySpec { Name = "Pomocnicze", FilterColumn = "Dział", Cache = false });
        ModelFacts facts = Facts([Zamowienia, Produkty, Klienci], [ZamowieniaKlienci, ZamowieniaProdukty], ("Pomocnicze", "1"));

        FilterPlan plan = FilterPlan.FromSettings(facts, config);

        Assert.Null(plan.Problem());
        Assert.Equal(["Produkty"], Names(plan.Whole));
        Assert.Equal(Describe(config.PowerPivot.Queries), Describe(plan.ToQueries(config.PowerPivot)));
    }

    [Fact]
    public void Ustawienia_inne_niz_propozycja_zostaja_a_program_mowi_co_proponuje()
    {
        SplitConfig config = Config("Klienci", Opiekun, new QuerySpec { Name = "Klienci", FilterColumn = Opiekun });

        FilterPlan plan = FilterPlan.FromSettings(Facts([Zamowienia, Klienci], [ZamowieniaKlienci]), config);

        TableFilter zamowienia = Assert.Single(plan.Whole);
        Assert.Contains("Nie ma jej w ustawieniach. Program proponuje: tylko powiązane z Klienci", zamowienia.Why);
    }

    [Fact]
    public void Zapytanie_z_ustawien_ktorego_nie_ma_w_raporcie_jest_zglaszane()
    {
        SplitConfig config = Config("Klienci", Opiekun,
            new QuerySpec { Name = "Klienci", FilterColumn = Opiekun }, new QuerySpec { Name = "Stare", FilterColumn = "x" });

        Assert.Equal(["Stare"], FilterPlan.FromSettings(Facts([Klienci], []), config).UnknownQueries);
    }

    [Fact]
    public void Filtr_w_zapytaniu_pomocniczym_wystarcza_tabeli_podzialu_ale_nie_gdy_ta_czyta_z_cache()
    {
        ModelFacts facts = Facts([Klienci], [], ("Surowe", "1"), ("Klienci", "Table.Distinct(Surowe)"));
        var surowe = new QuerySpec { Name = "Surowe", FilterColumn = Opiekun, Cache = false };

        Assert.Null(FilterPlan.FromSettings(facts, Config("Klienci", Opiekun, surowe)).Problem());
        Assert.NotNull(FilterPlan.FromSettings(facts,
            Config("Klienci", Opiekun, surowe, new QuerySpec { Name = "Klienci", Cache = true })).Problem());
    }

    [Fact]
    public void Cache_dostaja_tylko_tabele_ktorych_plik_tam_bedzie()
    {
        ModelFacts facts = Facts([Zamowienia, Klienci, Table("a/b", Opiekun)], [ZamowieniaKlienci]);
        List<QuerySpec> queries = FilterPlan.Propose(facts, "Klienci", Opiekun)
            .ToQueries(new PowerPivotOptions { CacheTables = ["Klienci", "a/b"] });

        Assert.Equal([true, false, false], queries.Select(query => query.Cache));
    }

    [Fact]
    public void Wlasny_wybor_jest_opisany_a_pusty_z_listy_ignorowany()
    {
        FilterPlan plan = FilterPlan.Propose(Facts([Zamowienia, Klienci], [ZamowieniaKlienci]), "Klienci", Opiekun);
        TableFilter zamowienia = plan.Tables.Single(table => table.Name == "Zamówienia");
        var changed = new List<string?>();
        zamowienia.PropertyChanged += (_, change) => changed.Add(change.PropertyName);

        zamowienia.Choice = null!;
        Assert.Empty(changed);

        zamowienia.Choice = FilterChoice.Whole;
        Assert.Contains("Twój wybór", zamowienia.Why);
        Assert.Contains(nameof(TableFilter.GoesWhole), changed);
        Assert.Equal(["Zamówienia"], Names(plan.Whole));
    }

    [Fact]
    public void W_losowych_modelach_kazda_tabela_jest_filtrowana_albo_na_liscie_do_potwierdzenia()
    {
        for (int seed = 0; seed < 3000; seed++)
        {
            var random = new Random(seed);
            int count = random.Next(1, 8);
            ReportTable[] tables = Enumerable.Range(0, count).Select(i =>
            {
                ReportTable table = Table($"T{i}", i == 0 || random.Next(5) == 0 ? ["ID", "K", Opiekun] : ["ID", "K"]);
                return random.Next(8) == 0 && i > 0 ? table with { Query = null } : table;
            }).ToArray();
            ModelRelation[] relations = Enumerable.Range(0, random.Next(0, 10)).Select(_ => new ModelRelation(
                $"T{random.Next(count)}", "K", $"T{random.Next(count)}", "ID", random.Next(4) > 0)).ToArray();
            (string, string)[] codes = Enumerable.Range(0, count)
                .Select(i => ($"T{i}", $"f(T{random.Next(i, count)}, T{random.Next(i, count)})".Replace($"T{i}", "x"))).ToArray();
            ModelFacts facts = Facts(tables, relations, codes);

            FilterPlan plan = FilterPlan.Propose(facts, "T0", Opiekun);

            Assert.True(plan.Problem() is null, $"model {seed}: {plan.Problem()}");
            List<QuerySpec> queries = plan.ToQueries(new PowerPivotOptions());
            var filtered = queries.Where(query => query.FilterColumn is not null).Select(query => query.Name).ToList();
            Assert.Equal(tables.Select(table => table.Name).Order(), filtered.Concat(Names(plan.Whole)).Order());

            // To samo po zapisaniu ustawień i wczytaniu ich z powrotem.
            var saved = new SplitConfig
            {
                SplitColumn = Opiekun,
                PowerPivot = new PowerPivotOptions { SplitTable = "T0", Queries = queries, WholeTables = Names(plan.Whole) },
            };
            FilterPlan loaded = FilterPlan.FromSettings(facts, saved);
            Assert.Equal(Describe(queries), Describe(loaded.ToQueries(saved.PowerPivot)));
            Assert.Equal(Names(plan.Whole), Names(loaded.Whole));
            Assert.Empty(saved.PowerPivot.UnconfirmedWholeTables(tables.Select(table => table.Name)));
        }
    }

    private static List<string> Describe(IEnumerable<QuerySpec> queries) => queries
        .Select(query => $"{query.Name}|{query.FilterColumn}|{query.KeyFrom?.Query}|{query.KeyFrom?.Column}|{query.Cache}").ToList();
}
