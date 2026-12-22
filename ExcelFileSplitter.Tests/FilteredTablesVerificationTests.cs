using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class FilteredTablesVerificationTests
{
    private static readonly QuerySpec Targets = new() { Name = "fact_Cele", FilterColumn = "Handlowiec" };

    [Fact]
    public void Tabela_filtrowana_wprost_moze_miec_tylko_wartosci_odbiorcy()
    {
        Assert.Null(SplitVerifier.ForeignFilterValues(Targets, ["Anna"], ["Anna", "Piotr"]));
        Assert.Null(SplitVerifier.ForeignFilterValues(Targets, [], ["Anna"]));

        string? problem = SplitVerifier.ForeignFilterValues(Targets, ["Anna", "Piotr", "anna"], ["Anna"]);
        Assert.Contains("'fact_Cele' ma w kolumnie [Handlowiec] obce wartości (2): Piotr, anna", problem);
    }

    [Fact]
    public void Nie_do_sprawdzenia_sa_tylko_filtrowane_wprost_tabele_bez_kolumny_w_modelu()
    {
        var config = new SplitConfig
        {
            SplitColumn = "Opiekun",
            PowerPivot = new PowerPivotOptions
            {
                SplitTable = "dim_Klienci",
                Queries =
                [
                    new QuerySpec { Name = "dim_Klienci", FilterColumn = "Opiekun" },
                    new QuerySpec
                    {
                        Name = "fact_Zamowienia", FilterColumn = "Klient",
                        KeyFrom = new KeyFrom { Query = "dim_Klienci", Column = "Id" },
                    },
                    new QuerySpec { Name = "dim_Kalendarz" },
                    Targets,
                    new QuerySpec { Name = "fact_Pomocnicze", FilterColumn = "Handlowiec" },
                ],
            },
        };

        Assert.Equal(["fact_Pomocnicze"], SplitVerifier.FilteredButNotVerifiable(
            config, [new ModelTableInfo("FACT_CELE", [new ModelColumn("handlowiec", 8, false)], 1)]));
    }
}
