using System.Text;
using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class CacheSlicerTests : IDisposable
{
    private static readonly Encoding Utf8Bom = new UTF8Encoding(true);

    private readonly string _cache;

    public CacheSlicerTests()
    {
        _cache = Path.Combine(Path.GetTempPath(), $"efs-slice-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_cache);
    }

    public void Dispose()
    {
        if (Directory.Exists(_cache)) Directory.Delete(_cache, recursive: true);
    }

    private void Table(string name, string[] types, params string[] lines)
    {
        File.WriteAllText(Path.Combine(_cache, name + ".csv"), string.Join("\r\n", lines) + "\r\n", Utf8Bom);
        File.WriteAllText(
            Path.Combine(_cache, name + ".types.csv"),
            "Column;Type\r\n" + string.Join("\r\n", types) + "\r\n", Utf8Bom);
    }

    private static PowerPivotOptions Options(params QuerySpec[] queries) => new() { Queries = [.. queries] };

    private static QuerySpec Dimension(string filterColumn = "Opiekun") =>
        new() { Name = "dim_Klienci", FilterColumn = filterColumn, Cache = true };

    private static QuerySpec Facts(string keyColumn = "Id", string filterColumn = "Odbiorca") => new()
    {
        Name = "fact_Zamowienia",
        FilterColumn = filterColumn,
        KeyFrom = new KeyFrom { Query = "dim_Klienci", Column = keyColumn },
        Cache = true,
    };

    private void Klienci() => Table(
        "dim_Klienci", ["Id;int", "Opiekun;text", "Miasto;text"],
        "Id;Opiekun;Miasto",
        "1;ANNA LEWANDOWSKA;Gdańsk",
        "2;ŁUKASZ DUDZIK;\"Kraków; centrum\"",
        "3;ANNA LEWANDOWSKA;\"wiele\r\nlinii\"",
        "4;PH DIY GDAŃSK;Gdańsk");

    private void Zamowienia() => Table(
        "fact_Zamowienia", ["Dok;int", "Odbiorca;number", "Kwota;number"],
        "Dok;Odbiorca;Kwota",
        "100;1;10.5",
        "101;2;20",
        "102;3.0;30",
        "103;4;40",
        "104;99;50");

    private static string[] Lines(CacheSlice slice, string table)
    {
        string text = File.ReadAllText(Path.Combine(slice.Folder, table + ".csv"));
        Assert.EndsWith("\r\n", text);

        var reader = new CsvRecordReader(new StringReader(text));
        var records = new List<string>();
        while (reader.Next() is { } record) records.Add(record);
        return records.ToArray();
    }

    private static SlicedTable Info(CacheSlice slice, string table) =>
        slice.Tables.Single(info => info.Name == table);

    [Fact]
    public void Wymiar_zostaje_tylko_z_wierszami_odbiorcy_przepisanymi_znak_w_znak()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.Equal(
            ["Id;Opiekun;Miasto", "1;ANNA LEWANDOWSKA;Gdańsk", "3;ANNA LEWANDOWSKA;\"wiele\r\nlinii\""],
            Lines(slice, "dim_Klienci"));
        Assert.Equal(2, Info(slice, "dim_Klienci").KeptRows);
        Assert.Equal(4, Info(slice, "dim_Klienci").AllRows);
    }

    [Fact]
    public void Wycinek_ma_BOM_i_kopie_pliku_typow()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        byte[] bytes = File.ReadAllBytes(Path.Combine(slice.Folder, "dim_Klienci.csv"));
        Assert.Equal(Utf8Bom.GetPreamble(), bytes[..3]);
        Assert.Equal(
            File.ReadAllText(Path.Combine(_cache, "dim_Klienci.types.csv")),
            File.ReadAllText(Path.Combine(slice.Folder, "dim_Klienci.types.csv")));
        Assert.EndsWith(Path.DirectorySeparatorChar.ToString(), slice.Folder);
    }

    [Fact]
    public void Grupa_dostaje_wiersze_wszystkich_swoich_wartosci()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);

        CacheSlice slice = slicer.Create(CacheSlicer.SplitValueFor(["ŁUKASZ DUDZIK", "PH DIY GDAŃSK"]));

        Assert.Equal(
            ["Id;Opiekun;Miasto", "2;ŁUKASZ DUDZIK;\"Kraków; centrum\"", "4;PH DIY GDAŃSK;Gdańsk"],
            Lines(slice, "dim_Klienci"));
    }

    [Fact]
    public void Porownanie_jest_luzniejsze_niz_w_M_wielkosc_liter_i_spacje_nie_odrzucaja_wiersza()
    {
        Table("dim_Klienci", ["Id;int", "Opiekun;text"],
            "Id;Opiekun", "1;anna lewandowska", "2;  ANNA LEWANDOWSKA ", "3;ANNA LEWANDOWSKA", "4;ANNA");
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA\r");

        Assert.Equal(3, Info(slice, "dim_Klienci").KeptRows);
        Assert.DoesNotContain("4;ANNA", Lines(slice, "dim_Klienci"));
    }

    [Fact]
    public void Znacznik_wszystkich_wartosci_daje_cala_tabele()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);

        CacheSlice slice = slicer.Create("__ALL__");

        Assert.True(Info(slice, "dim_Klienci").IsWhole);
        Assert.Equal(
            File.ReadAllBytes(Path.Combine(_cache, "dim_Klienci.csv")),
            File.ReadAllBytes(Path.Combine(slice.Folder, "dim_Klienci.csv")));
    }

    [Fact]
    public void Tabela_bez_filtra_idzie_w_calosci()
    {
        Klienci();
        Table("dim_Produkty", ["Kod;text"], "Kod", "A", "B");
        using var slicer = new CacheSlicer(
            Options(Dimension(), new QuerySpec { Name = "dim_Produkty", Cache = true }), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.True(Info(slice, "dim_Produkty").IsWhole);
        Assert.Equal(["Kod", "A", "B"], Lines(slice, "dim_Produkty"));
    }

    [Fact]
    public void Zapytanie_bez_cache_nie_dostaje_pliku_w_wycinku()
    {
        Klienci();
        using var slicer = new CacheSlicer(
            Options(Dimension(), new QuerySpec { Name = "zrodlo_bez_cache", FilterColumn = "X", Cache = false }), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.Single(slice.Tables);
        Assert.False(File.Exists(Path.Combine(slice.Folder, "zrodlo_bez_cache.csv")));
    }

    [Fact]
    public void Fakty_sa_ciete_po_kluczach_wierszy_odbiorcy_z_wymiaru_liczby_po_wartosci()
    {
        Klienci();
        Zamowienia();
        using var slicer = new CacheSlicer(Options(Dimension(), Facts()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.Equal(["Dok;Odbiorca;Kwota", "100;1;10.5", "102;3.0;30"], Lines(slice, "fact_Zamowienia"));
    }

    [Fact]
    public void Fakty_z_wymiaru_spoza_cache_ida_w_calosci()
    {
        Klienci();
        Zamowienia();
        QuerySpec dimension = Dimension();
        dimension.Cache = false;
        using var slicer = new CacheSlicer(Options(dimension, Facts()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.True(Info(slice, "fact_Zamowienia").IsWhole);
        Assert.Contains("ze źródła", Info(slice, "fact_Zamowienia").WholeBecause);
    }

    [Fact]
    public void Klucz_calkowity_z_ulamkiem_daje_cala_tabele_zamiast_zgadywania()
    {
        Table("dim_Klienci", ["Id;int", "Opiekun;text"], "Id;Opiekun", "1.5;ANNA LEWANDOWSKA", "2;ŁUKASZ DUDZIK");
        Zamowienia();
        using var slicer = new CacheSlicer(Options(Dimension(), Facts()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.True(Info(slice, "fact_Zamowienia").IsWhole);
        Assert.False(Info(slice, "dim_Klienci").IsWhole);
    }

    [Fact]
    public void Klucz_typu_waluta_daje_cala_tabele()
    {
        Klienci();
        Table("fact_Zamowienia", ["Dok;int", "Odbiorca;currency"], "Dok;Odbiorca", "100;1", "101;2");
        using var slicer = new CacheSlicer(Options(Dimension(), Facts()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.True(Info(slice, "fact_Zamowienia").IsWhole);
    }

    [Fact]
    public void Brak_kolumny_filtra_daje_cala_tabele()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension(filterColumn: "Nie ma takiej")), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.True(Info(slice, "dim_Klienci").IsWhole);
    }

    [Fact]
    public void Brak_pliku_cache_przerywa_ciecie()
    {
        Klienci();
        using var slicer = new CacheSlicer(
            Options(Dimension(), new QuerySpec { Name = "nie_zrzucona", Cache = true }), _cache);

        Assert.Throws<CacheSliceException>(() => slicer.Create("ANNA LEWANDOWSKA"));
        string root = Path.Combine(_cache, CacheSlicer.RootFolderName);
        Assert.False(Directory.Exists(root) && Directory.EnumerateDirectories(root).Any());
    }

    [Fact]
    public void Lancuch_kluczy_przechodzi_przez_kilka_tabel()
    {
        Klienci();
        Zamowienia();
        Table("fact_Pozycje", ["Poz;int", "Dok;int"], "Poz;Dok", "1;100", "2;101", "3;102", "4;104");
        QuerySpec items = new()
        {
            Name = "fact_Pozycje",
            FilterColumn = "Dok",
            KeyFrom = new KeyFrom { Query = "fact_Zamowienia", Column = "Dok" },
            Cache = true,
        };
        using var slicer = new CacheSlicer(Options(Dimension(), Facts(), items), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.Equal(["Poz;Dok", "1;100", "3;102"], Lines(slice, "fact_Pozycje"));
    }

    [Fact]
    public void Pusty_klucz_w_wierszu_odbiorcy_zostawia_fakty_z_pustym_kluczem()
    {
        Table("dim_Klienci", ["Id;int", "Opiekun;text"], "Id;Opiekun", ";ANNA LEWANDOWSKA", "2;ŁUKASZ DUDZIK");
        Table("fact_Zamowienia", ["Dok;int", "Odbiorca;int"], "Dok;Odbiorca", "100;", "101;2");
        using var slicer = new CacheSlicer(Options(Dimension(), Facts()), _cache);

        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");

        Assert.Equal(["Dok;Odbiorca", "100;"], Lines(slice, "fact_Zamowienia"));
    }

    [Fact]
    public void Dispose_sprzata_foldery_wycinkow()
    {
        Klienci();
        string root = Path.Combine(_cache, CacheSlicer.RootFolderName);
        var slicer = new CacheSlicer(Options(Dimension()), _cache);
        slicer.Create("ANNA LEWANDOWSKA");
        slicer.Create("ŁUKASZ DUDZIK");

        slicer.Dispose();

        Assert.False(Directory.Exists(root));
        Assert.True(File.Exists(Path.Combine(_cache, "dim_Klienci.csv")));
    }

    [Fact]
    public void DeleteLeftovers_nie_rusza_wycinka_w_uzyciu()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);
        CacheSlice inUse = slicer.Create("ANNA LEWANDOWSKA");

        Assert.Equal(0, slicer.DeleteLeftovers());

        Assert.True(File.Exists(Path.Combine(inUse.Folder, "dim_Klienci.csv")));
    }

    [Fact]
    public void Oddany_wycinek_ktorego_nie_dalo_sie_skasowac_kasuje_DeleteLeftovers()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);
        CacheSlice slice = slicer.Create("ANNA LEWANDOWSKA");
        CacheSlice other = slicer.Create("ŁUKASZ DUDZIK");

        slicer.DeleteDirectory = _ => throw new IOException("plik jest używany");
        Assert.False(slicer.Delete(slice.Folder));
        Assert.True(Directory.Exists(slice.Folder));

        slicer.DeleteDirectory = path => Directory.Delete(path, recursive: true);
        Assert.Equal(0, slicer.DeleteLeftovers());

        Assert.False(Directory.Exists(slice.Folder));
        Assert.True(Directory.Exists(other.Folder));
    }

    [Fact]
    public void Wycinki_z_wielu_watkow_sa_osobne_i_wszystkie_znikaja()
    {
        Klienci();
        string root = Path.Combine(_cache, CacheSlicer.RootFolderName);
        var slicer = new CacheSlicer(Options(Dimension()), _cache);
        string[] values = ["ANNA LEWANDOWSKA", "ŁUKASZ DUDZIK", "ANNA LEWANDOWSKA\nŁUKASZ DUDZIK", "__ALL__"];

        CacheSlice[] slices = values.AsParallel().Select(slicer.Create).ToArray();

        Assert.Equal(slices.Length, slices.Select(slice => slice.Folder).Distinct().Count());
        foreach (CacheSlice slice in slices.Take(2)) Assert.True(slicer.Delete(slice.Folder));

        slicer.Dispose();

        Assert.False(Directory.Exists(root));
    }

    [Fact]
    public void Delete_usuwa_wycinek_ale_nie_cache()
    {
        Klienci();
        using var slicer = new CacheSlicer(Options(Dimension()), _cache);
        CacheSlice slice = slicer.Create("__ALL__");

        Assert.True(slicer.Delete(slice.Folder));

        Assert.False(Directory.Exists(slice.Folder));
        Assert.True(File.Exists(Path.Combine(_cache, "dim_Klienci.csv")));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void Wycinek_zawsze_zawiera_wszystko_co_zostawilby_filtr_w_M(int seed)
    {
        var random = new Random(seed);
        string[] names = ["Anna Nowak", "ANNA NOWAK", "anna nowak ", "Jan Kowalski", "Łukasz Dudzik", "Ewa", ""];
        var dimension = new List<(int Id, string Owner)>();
        for (int id = 1; id <= 200; id++) dimension.Add((id, names[random.Next(names.Length)]));
        var facts = new List<(int Doc, string Key)>();
        for (int doc = 1; doc <= 1000; doc++)
        {
            int key = random.Next(1, 230);
            facts.Add((doc, random.Next(3) switch { 0 => key.ToString(), 1 => key + ".0", _ => key.ToString("N0") }));
        }

        Table("dim_Klienci", ["Id;int", "Opiekun;text"],
            ["Id;Opiekun", .. dimension.Select(row => $"{row.Id};{row.Owner}")]);
        Table("fact_Zamowienia", ["Dok;int", "Odbiorca;number"],
            ["Dok;Odbiorca", .. facts.Select(row => $"{row.Doc};\"{row.Key}\"")]);

        string[] recipient = ["Anna Nowak", "Łukasz Dudzik"];
        using var slicer = new CacheSlicer(Options(Dimension(), Facts()), _cache);
        CacheSlice slice = slicer.Create(CacheSlicer.SplitValueFor(recipient));

        var keptByM = dimension.Where(row => recipient.Contains(row.Owner, StringComparer.Ordinal)).ToList();
        var keysByM = keptByM.Select(row => (double)row.Id).ToHashSet();
        var factsByM = facts
            .Where(row => keysByM.Contains(double.Parse(row.Key, System.Globalization.NumberStyles.Float
                                                                  | System.Globalization.NumberStyles.AllowThousands,
                System.Globalization.CultureInfo.InvariantCulture)))
            .ToList();

        string[] dimensionSlice = Lines(slice, "dim_Klienci");
        string[] factSlice = Lines(slice, "fact_Zamowienia");
        Assert.All(keptByM, row => Assert.Contains($"{row.Id};{row.Owner}", dimensionSlice));
        Assert.All(factsByM, row => Assert.Contains($"{row.Doc};\"{row.Key}\"", factSlice));
        Assert.True(factSlice.Length < facts.Count, "wycinek faktów powinien być mniejszy niż cała tabela");
    }
}
