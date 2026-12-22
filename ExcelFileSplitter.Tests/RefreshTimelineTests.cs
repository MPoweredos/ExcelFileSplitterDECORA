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
