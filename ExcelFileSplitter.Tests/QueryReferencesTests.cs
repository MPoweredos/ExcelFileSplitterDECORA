using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class QueryReferencesTests
{
    private static List<string> Find(string code, params string[] queries) =>
        QueryReferences.Find(code, queries).OrderBy(name => name, StringComparer.Ordinal).ToList();

    [Fact]
    public void Widzi_zapytanie_dolaczone_do_innego()
    {
        const string code = """
            let
                Source = Folder.Files("C:\Klienci"),
                #"Merged Queries" = Table.NestedJoin(Source, {"Odbiorca"}, Klienci, {"Klient"}, "Klienci", JoinKind.LeftOuter),
                #"Dodane" = Table.AddColumn(#"Merged Queries", "Plik", each #"Transform File"([Content]))
            in
                #"Dodane"
            """;

        Assert.Equal(["Klienci", "Transform File"], Find(code, "Klienci", "Transform File", "Odbiorca", "Content", "Plik"));
    }

    [Fact]
    public void Kolumna_tekst_i_komentarz_to_nie_odwolanie()
    {
        const string code = """"
            let
                // Klienci w komentarzu
                /* Klienci w dłuższym
                   komentarzu */
                Source = Table.SelectRows(Dane, each [Klienci] <> null and [Rejon Klienci] = "Klienci ""stali""" and [#"Klienci"] <> ""),
                Opis = [Klienci = 1, Inne = "x"]
            in
                Source
            """";

        Assert.Equal(["Dane"], Find(code, "Klienci", "Dane", "Rejon"));
    }

    [Fact]
    public void Wlasny_krok_o_nazwie_zapytania_to_nie_odwolanie()
    {
        const string code = """
            let
                Klienci = Table.FromRows({}),
                Wynik = Table.Distinct(Klienci)
            in
                Wynik
            """;

        Assert.Empty(Find(code, "Klienci"));
    }

    [Fact]
    public void Widzi_odwolanie_w_rekordzie_i_w_zagniezdzonym_let()
    {
        const string code = """
            let
                Ustawienia = [Zrodlo = Klienci, Ile = 3],
                Wynik = let a = Produkty, b = a in Table.Join(b, "x", Zamowienia, "y"),
                Koniec = if Wynik = null then Zapas else Wynik
            in
                Koniec
            """;

        Assert.Equal(["Klienci", "Produkty", "Zamowienia", "Zapas"],
            Find(code, "Klienci", "Produkty", "Zamowienia", "Zapas", "Zrodlo", "Ile"));
    }

    [Theory]
    [InlineData("Klienci")]
    [InlineData("#\"Klienci\"")]
    [InlineData("(Klienci)")]
    [InlineData("Klienci[[ID]]")]
    [InlineData("Klienci{0}[ID]")]
    [InlineData("#\"Klienci\" meta [IsParameterQuery=true, Type=\"Binary\"]")]
    public void Widzi_odwolanie_bez_let(string code) => Assert.Equal(["Klienci"], Find(code, "Klienci", "ID", "Type"));

    [Theory]
    [InlineData("")]
    [InlineData("let")]
    [InlineData("]])}} in in Klienci")]
    [InlineData("let a = [b = ")]
    [InlineData("\"niedomknięty")]
    [InlineData("#\"niedomknięty")]
    [InlineData("/* niedomknięty")]
    public void Urwany_kod_nie_wywraca_odczytu(string code) => Find(code, "Klienci");
}
