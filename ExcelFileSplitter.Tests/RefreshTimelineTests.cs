using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class RefreshTimelineTests
{
    private static readonly DateTime Start = new(2026, 12, 22, 12, 0, 0, 400);

    private static string? Describe(int seconds, params (string Name, DateTime? Date)[] tables) =>
        RefreshTimeline.Describe(Start, Start.AddSeconds(seconds), tables.ToDictionary(table => table.Name, table => table.Date));

    private static DateTime At(double seconds) => Start.AddSeconds(seconds);

    [Fact]
    public void Tabele_ida_w_kolejnosci_konczenia_a_reszta_liczy_sie_od_ostatniej()
    {
        Assert.Equal(
            "dane w modelu gotowe: Kalendarz po 3 s, Zamówienia po 62 s; " +
            "reszta odświeżenia (obliczenia i tabele przestawne): 28 s",
            Describe(90, ("Zamówienia", At(62)), ("Kalendarz", At(3))));
    }

    [Fact]
    public void Tabele_zatwierdzone_razem_nie_sa_wymieniane_po_kolei()
    {
        Assert.Contains("wszystkie tabele (3) po 13 s; ", Describe(41, ("A", At(12)), ("B", At(13)), ("C", At(13))));
    }

    [Fact]
    public void Czasy_z_zapisu_Power_Query_dotycza_tylko_wskazanych_tabel()
    {
        var fills = new Dictionary<string, QueryFill>(StringComparer.OrdinalIgnoreCase)
        {
            ["Zamówienia"] = new("Zamówienia", At(40).ToUniversalTime(), 510_546),
            ["Klienci"] = new("Klienci", At(5).ToUniversalTime(), 100),
        };

        Assert.Equal(
            "dane w modelu gotowe: Zamówienia po 40 s; reszta odświeżenia (obliczenia i tabele przestawne): 8 s",
            RefreshTimeline.Describe(new RefreshTimes(Start, At(48)), fills, ["zamówienia", "Zamówienia", "_Miary"])!
                .Replace("zamówienia po", "Zamówienia po"));
    }

    [Fact]
    public void Tabela_ktora_nie_odswiezyla_sie_przy_budowaniu_cache_jest_zglaszana_z_data_swoich_danych()
    {
        DateTime old = Start.AddDays(-2);
        var fills = new Dictionary<string, QueryFill>(StringComparer.OrdinalIgnoreCase)
        {
            ["Zamówienia"] = new("Zamówienia", old.ToUniversalTime(), 500_000),
            ["Klienci"] = new("Klienci", At(5).ToUniversalTime(), 100),
            ["Produkty"] = new("Produkty", null, null),
        };

        List<string> problems = ModelCacheBuilder.DescribeNotRefreshed(
            fills, ["Klienci", "Zamówienia", "Produkty", "_Miary"], Start.ToUniversalTime(), "ze źródeł");

        Assert.Equal(2, problems.Count);
        Assert.StartsWith($"tabela 'Zamówienia' nie odświeżyła się ze źródeł - ma dane z {old:yyyy-MM-dd HH\\:mm}.", problems[0]);
        Assert.StartsWith("tabela 'Produkty' nie odświeżyła się ze źródeł - Power Query nie zapisał daty", problems[1]);
    }

    [Fact]
    public void Tabela_ze_stara_data_nie_udaje_odswiezonej()
    {
        string text = Describe(10, ("Zamówienia", At(4)), ("_Miary", Start.AddDays(-3)), ("Bez daty", null))!;

        Assert.Contains("Zamówienia po 4 s", text);
        Assert.DoesNotContain("_Miary", text);
        Assert.DoesNotContain("Bez daty", text);
    }

    [Fact]
    public void Bez_dat_z_tego_odswiezenia_nie_ma_opisu()
    {
        Assert.Null(Describe(10));
        Assert.Null(Describe(10, ("A", Start.AddMinutes(-1)), ("B", null)));
    }

    [Fact]
    public void Data_ucieta_do_sekundy_nie_daje_ujemnego_czasu()
    {
        Assert.Contains("A po 0 s", Describe(5, ("A", new DateTime(2026, 12, 22, 12, 0, 0))));
        Assert.Contains("przestawne): 0 s", Describe(5, ("A", At(5.8))));
    }

    [Theory]
    [InlineData(0, "0 wierszy")]
    [InlineData(1, "1 wiersz")]
    [InlineData(3, "3 wiersze")]
    [InlineData(12, "12 wierszy")]
    [InlineData(22, "22 wiersze")]
    [InlineData(112, "112 wierszy")]
    [InlineData(101, "101 wierszy")]
    public void Liczba_wierszy_ma_poprawna_odmiane(long rows, string expected) => Assert.Equal(expected, rows.Rows());

    [Fact]
    public void Tabele_przestawne_zostaja_gdy_zapytanie_czyta_z_arkusza_albo_kodu_nie_widac()
    {
        const string ours = "let P = Excel.CurrentWorkbook(){[Name=\"Params\"]}[Content] in P";
        const string file = "let a = Csv.Document(File.Contents(\"a.csv\")) in a";

        Assert.False(ModelCacheBuilder.ReadsSheets(new Dictionary<string, string?> { ["fnParam"] = ours, ["Klienci"] = file }));
        Assert.True(ModelCacheBuilder.ReadsSheets(new Dictionary<string, string?> { ["fnParam"] = ours, ["Klienci"] = ours }));
        Assert.True(ModelCacheBuilder.ReadsSheets(new Dictionary<string, string?> { ["fnParam"] = ours, ["Klienci"] = null }));
        Assert.True(ModelCacheBuilder.ReadsSheets(new Dictionary<string, string?>()));
    }
}
