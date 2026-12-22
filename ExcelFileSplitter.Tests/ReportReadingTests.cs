using ExcelFileSplitter.Core;
using ExcelFileSplitter.Interop;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class ReportReadingTests : IDisposable
{
    private readonly List<string> _files = [];

    public void Dispose() => _files.ForEach(File.Delete);

    private string Workbook(string code, params (string Query, (string Type, string Value)[] Entries)[] queries)
    {
        string path = MashupFile.Create(code, queries);
        _files.Add(path);
        return path;
    }

    [Theory]
    [InlineData("Query - Klienci", "Klienci")]
    [InlineData("Zapytanie — Klienci", "Klienci")]
    [InlineData("Klienci", "Klienci")]
    [InlineData("Query - Lista - Klienci", "Lista - Klienci")]
    [InlineData("WorksheetConnection_Raport.xlsx!Klienci", null)]
    [InlineData("Query - StariKlienci", null)]
    [InlineData("ThisWorkbookDataModel", null)]
    public void Zapytanie_po_nazwie_polaczenia(string connection, string? query) =>
        Assert.Equal(query, ModelFactsReader.QueryOfConnection(connection, ["Klienci", "Lista - Klienci", "Zamówienia"]));

    [Fact]
    public void Czyta_kolumny_i_przeznaczenie_zapytan()
    {
        string path = Workbook("section Section1;",
            ("Zamówienia", [("FillToDataModelEnabled", "l1"), ("FillColumnNames", "s[\"Klient\",\"Wartość\",\"Data \\\"d\\\"\"]"),
                ("FillColumnTypes", "s" + Convert.ToBase64String([6, 5, 9]))]),
            ("Klienci", [("FillToDataModelEnabled", "l0"), ("FillColumnNames", "sto nie json")]),
            ("Nowe", []));

        Dictionary<string, QueryOutput> outputs = QueryOutput.Read(path)!;

        Assert.True(outputs["Zamówienia"].LoadedToModel);
        Assert.Equal(["Klient", "Wartość", "Data \"d\""], outputs["Zamówienia"].Columns);
        Assert.Equal(["Data \"d\"", "Wartość"], outputs["Zamówienia"].NotText.Order());
        Assert.Equal("Data \"d\"", Assert.Single(outputs["Zamówienia"].Dates));
        Assert.False(outputs["Klienci"].LoadedToModel);
        Assert.Null(outputs["Klienci"].Columns);
        Assert.Null(outputs["Nowe"].LoadedToModel);
    }

    [Fact]
    public void Odczyt_nie_przeszkadza_gdy_skoroszyt_jest_otwarty()
    {
        string path = Workbook("section Section1;", ("Klienci", []));
        using var opened = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);

        Assert.Single(QueryOutput.Read(path)!);
    }

    private static SplitConfig Config(string column = "Opiekun", bool cache = true) => new()
    {
        SplitColumn = column,
        PowerPivot = new PowerPivotOptions
        {
            SplitTable = "Klienci",
            Queries =
            [
                new QuerySpec { Name = "Klienci", FilterColumn = column, Cache = cache },
                new QuerySpec { Name = "Zamówienia", FilterColumn = "Klient", KeyFrom = new KeyFrom { Query = "Klienci", Column = "ID" } },
                new QuerySpec { Name = "Produkty" },
            ],
        },
    };

    private static Dictionary<string, string?> Prepared(SplitConfig config, bool withoutMark = false) =>
        config.PowerPivot.Queries.ToDictionary(
            query => query.Name,
            query =>
            {
                string formula = WorkbookPreparer.BuildWrappedFormula(config, query, "let\r\n    a = 1\r\nin\r\n    a");
                return (string?)(withoutMark ? System.Text.RegularExpressions.Regex.Replace(formula, @" \[ustawienia \w+\]", "") : formula);
            });

    private static string Section(Dictionary<string, string?> formulas) =>
        "section Section1;\r\n\r\n" + string.Join("\r\n\r\n", formulas.Select(query => $"shared {query.Key} = {query.Value};"));

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Skoroszyt_przygotowany_z_tych_ustawien_jest_aktualny(bool madeByOlderVersion)
    {
        Dictionary<string, string?> formulas = Prepared(Config(), madeByOlderVersion);

        Assert.Empty(WorkbookPreparer.FindOutdatedQueries(Config(), formulas));
        Assert.True(WorkbookPreparer.FileMatchesSettings(Workbook(Section(formulas)), Config()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Zmiana_filtra_albo_cache_wymaga_ponownego_przygotowania(bool madeByOlderVersion)
    {
        Dictionary<string, string?> formulas = Prepared(Config(), madeByOlderVersion);
        string path = Workbook(Section(formulas));

        foreach (SplitConfig changed in new[] { Config("Rejon"), Config(cache: false) })
        {
            Assert.Equal(["Klienci (inny filtr niż w ustawieniach)"], WorkbookPreparer.FindOutdatedQueries(changed, formulas));
            Assert.False(WorkbookPreparer.FileMatchesSettings(path, changed));
        }
    }

    [Fact]
    public void Zapytanie_dodane_albo_usuniete_z_ustawien_wymaga_ponownego_przygotowania()
    {
        SplitConfig fewer = Config();
        fewer.PowerPivot.Queries.RemoveAt(1);

        Assert.Equal(["Zamówienia (ma filtr, którego nie ma w ustawieniach)"],
            WorkbookPreparer.FindOutdatedQueries(fewer, Prepared(Config())));
        Assert.False(WorkbookPreparer.FileMatchesSettings(Workbook(Section(Prepared(Config()))), fewer));

        Assert.Equal(["Zamówienia (brak zapytania)"], WorkbookPreparer.FindOutdatedQueries(Config(), Prepared(fewer)));
        Assert.False(WorkbookPreparer.FileMatchesSettings(Workbook(Section(Prepared(fewer))), Config()));
    }

    [Fact]
    public void Nieprzygotowane_zapytanie_jest_nieaktualne()
    {
        Dictionary<string, string?> formulas = Prepared(Config());
        formulas["Klienci"] = "let a = 1 in a";
        formulas["Produkty"] = null;

        Assert.Equal(["Klienci", "Produkty"], WorkbookPreparer.FindOutdatedQueries(Config(), formulas));
    }

    [Fact]
    public void Podsumowanie_ostrzega_o_tabelach_o_ktorych_ustawienia_milcza()
    {
        SplitConfig config = Config();
        config.PowerPivot.WholeTables = ["Kalendarz"];
        var tables = new[] { "Klienci", "Zamówienia", "Produkty", "kalendarz", "Marże" }
            .Select(name => new ModelTableInfo(name, [], 1)).ToList();
        var info = new WorkbookInfo([], [], tables, [], [], new Dictionary<string, string>(), [], [], [], null);
        config.Mode = SplitMode.PowerPivot;

        string warning = Assert.Single(SplitRun.Warnings([new PassRun(new SplitPass(), config, info, new RecipientPlan([], [], []))]));

        Assert.Contains("tabele modelu: Marże -", warning);
    }
}
