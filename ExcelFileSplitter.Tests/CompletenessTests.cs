using ExcelFileSplitter.Core;
using ExcelFileSplitter.Interop;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class CompletenessTests
{
    private static Dictionary<string, QueryFill> Fills(params (string Query, long Rows)[] rows) =>
        rows.ToDictionary(row => row.Query, row => new QueryFill(row.Query, DateTime.UtcNow, row.Rows));

    private static readonly SlicedTable Klienci = new("dim_Klienci", 12, 100, null);

    [Fact]
    public void Komplet_wierszy_przechodzi()
    {
        Completeness result = Completeness.OfModel(
            "dim_Klienci", expected: 12, inFile: 12, [Klienci, new SlicedTable("fact", 50, 900, null)], Fills(("dim_Klienci", 12), ("fact", 50)));

        Assert.Empty(result.Wrong);
        Assert.Empty(result.Doubts);
        Assert.Equal(["dim_Klienci 12", "fact 50"], result.Checked);
    }

    [Fact]
    public void Inna_liczba_wierszy_tabeli_podzialu_odrzuca_plik()
    {
        Completeness result = Completeness.OfModel("dim_Klienci", expected: 12, inFile: 11, [Klienci], Fills());

        Assert.Contains("ma 11 wierszy, a w cache odbiorca ma ich 12", Assert.Single(result.Wrong));
        Assert.False(Result(result).Ok);
        Assert.Contains("niekompletne dane", Result(result).Summary());
    }

    [Fact]
    public void Mniej_wierszy_w_innej_tabeli_to_tylko_podejrzenie()
    {
        Completeness result = Completeness.OfModel(
            "dim_Klienci", expected: 12, inFile: 12, [Klienci, new SlicedTable("fact", 50, 900, null)], Fills(("fact", 48)));

        Assert.Contains("fact ma 48 wierszy, a w cache pasuje 50", Assert.Single(result.Doubts));
        Assert.True(Result(result).Ok);
    }

    [Fact]
    public void Czego_nie_ma_z_czym_porownac_program_mowi_wprost()
    {
        Completeness result = Completeness.OfModel(
            "dim_Klienci", expected: null, inFile: 12, [new SlicedTable("kalendarz", null, null, "bez filtra"), new SlicedTable("fact", 50, 900, null)],
            fills: null);

        Assert.Empty(result.Wrong);
        Assert.Empty(result.Doubts);
        Assert.Equal(["dim_Klienci", "kalendarz", "fact"], result.NotChecked);
        Assert.Contains("bez kontroli", result.Describe());
    }

    [Fact]
    public void W_zwyklym_pliku_licza_sie_wiersze_kazdego_odbiorcy_osobno()
    {
        SplitKey anna = SplitKey.Of("Anna"), piotr = SplitKey.Of("Piotr"), zofia = SplitKey.Of("Zofia"), pusty = SplitKey.Of("");

        Assert.Equal(["3 wiersze"], Completeness.OfSheet([anna, anna, piotr], [piotr, anna, anna, pusty]).Checked);

        // Suma się zgadza, a dane i tak są złe.
        Completeness mixed = Completeness.OfSheet([anna, anna, piotr], [anna, piotr, piotr]);
        Assert.Equal(2, mixed.Wrong.Count);

        Assert.Contains("wiersze innych: Zofia", Assert.Single(Completeness.OfSheet([anna], [anna, zofia]).Wrong));
    }

    private static IVerificationResult Result(Completeness completeness) =>
        new VerificationResult("plik.xlsx", ["Anna"], ["Anna"], [], [], [], [], [], 11, null) { Completeness = completeness };
}
