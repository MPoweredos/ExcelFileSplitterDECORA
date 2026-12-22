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

    private static List<SplitKeyCount> Wartosci(params (string Name, long Rows)[] values) =>
        values.Select(value => new SplitKeyCount(SplitKey.Of(value.Name), value.Rows)).ToList();

    private static CachedSplitColumn Cache(params (string Name, long Rows)[] values) =>
        new("Klienci", "Opiekun", Wartosci(values), 0, [], DateTime.Now);

    [Fact]
    public void Lista_z_cache_zastepuje_liste_z_raportu_i_oznacza_nowe_osoby()
    {
        PassDraft draft = Loaded().CurrentDraft;
        draft.Keys = SplitKeyCount.Unknown([SplitKey.Of("Anna"), SplitKey.Of("Piotr")]);

        draft.Cached = Cache(("Anna", 12), ("Zofia", 3));

        Assert.Equal(
            [("Anna", "12 wierszy", true), ("Zofia", "3 wiersze, nowa, nie ma jej jeszcze w raporcie", false),
             ("Piotr", "nie ma jej już w danych", true)],
            draft.Choices(Loaded().Config.Groups[0].RequestedKeys())
                .Select(choice => (choice.Key.Display, choice.Note, choice.IsSelected)));
        Assert.Equal(
            "tych wartości nie ma w żadnym pliku (1 z 2): Zofia",
            draft.DescribeUnassigned([SplitKey.Of("Anna"), SplitKey.Of("Piotr")]));
    }

    [Fact]
    public void Bez_cache_wraca_lista_z_raportu_a_nowy_odczyt_raportu_uniewaznia_cache()
    {
        PassDraft draft = Loaded().CurrentDraft;
        draft.Keys = SplitKeyCount.Unknown([SplitKey.Of("Anna")]);

        draft.Cached = Cache(("Zofia", 3));
        draft.Cached = null;
        Assert.Equal("Anna", Assert.Single(draft.Keys).Display);

        draft.Cached = Cache(("Zofia", 3));
        draft.Keys = SplitKeyCount.Unknown([SplitKey.Of("Piotr")]);
        Assert.Equal("Piotr", Assert.Single(draft.Keys).Display);
    }

    [Fact]
    public void Wybrane_wartosci_zostaja_na_liscie_gdy_nie_ma_z_czym_ich_porownac()
    {
        KeyChoice choice = Assert.Single(new PassDraft().Choices([SplitKey.Of("Anna")]));

        Assert.Equal(("Anna", "", true), (choice.Key.Display, choice.Note, choice.IsSelected));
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
