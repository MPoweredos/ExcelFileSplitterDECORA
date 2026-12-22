using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Wizard;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class WizardStateTests
{
    private static WizardState Loaded()
    {
        var state = new WizardState();
        state.Load(new SplitConfig
        {
            Mode = SplitMode.PowerPivot,
            SplitColumn = "Opiekun",
            SheetsToKeep = ["Raport"],
            Groups = [new RecipientGroup { Name = "Północ", Values = ["Anna", "Piotr"] }],
            PowerPivot = new PowerPivotOptions { SplitTable = "Klienci" },
        }, "config.json");
        return state;
    }

    [Fact]
    public void Kolumna_wybrana_w_oknie_bez_wczytanych_ustawien_zostaje_po_kroku_z_grupami()
    {
        var state = new WizardState();

        state.UseSplitColumn("Klienci", "Opiekun");
        state.CurrentPass.SheetsToKeep = ["Raport"];
        state.ApplyToConfig();

        Assert.Equal(("Klienci", "Opiekun"), (state.Config.PowerPivot.SplitTable, state.Config.SplitColumn));
        Assert.Equal(["Raport"], state.Config.SheetsToKeep);
    }

    [Fact]
    public void Ta_sama_kolumna_nie_kasuje_plikow_zbiorczych()
    {
        WizardState state = Loaded();

        state.UseSplitColumn("Klienci", "Opiekun");

        Assert.Equal("Północ", Assert.Single(state.Config.Groups).Name);
        Assert.Equal(["Raport"], state.Config.SheetsToKeep);
    }

    [Theory]
    [InlineData("Klienci", "Rejon")]
    [InlineData("Zamówienia", "Opiekun")]
    public void Inna_kolumna_zaczyna_wybor_plikow_od_nowa(string table, string column)
    {
        WizardState state = Loaded();

        state.UseSplitColumn(table, column);

        Assert.Empty(state.Config.Groups);
        Assert.Equal((table, column), (state.Config.PowerPivot.SplitTable, state.Config.SplitColumn));
        Assert.Equal(["Raport"], state.Config.SheetsToKeep);
    }
}
