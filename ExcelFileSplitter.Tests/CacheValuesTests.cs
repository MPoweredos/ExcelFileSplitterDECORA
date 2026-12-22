using System.Text;
using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class CacheValuesTests : IDisposable
{
    private readonly string _cache = Path.Combine(Path.GetTempPath(), $"efs-values-{Guid.NewGuid():N}");

    public CacheValuesTests() => Directory.CreateDirectory(_cache);

    public void Dispose() => Directory.Delete(_cache, recursive: true);

    private SplitConfig Config() => new()
    {
        Mode = SplitMode.PowerPivot,
        SplitColumn = "Opiekun",
        PowerPivot = new PowerPivotOptions
        {
            UseCache = true,
            CacheFolder = _cache,
            SplitTable = "dim_Klienci",
            Queries = [new QuerySpec { Name = "dim_Klienci", FilterColumn = "Opiekun", Cache = true }],
        },
    };

    private void Klienci(params string[] lines) => File.WriteAllText(
        Path.Combine(_cache, "dim_Klienci.csv"), string.Join("\r\n", lines) + "\r\n", new UTF8Encoding(true));

    private static WorkbookInfo Raport(params string[] keys) =>
        new([], [], [], [], keys.Select(key => SplitKey.Of(key)).ToList(), new Dictionary<string, string>(), [], [], [], null);

    private static PassRun Przebieg(SplitConfig config, WorkbookInfo info) =>
        new(config.SplitPasses()[0], config, info, Recipients.BuildPlan(config, info.SplitKeys));

    [Fact]
    public void Odbiorcy_z_cache_maja_liczbe_wierszy_i_porzadek_alfabetyczny()
    {
        Klienci("Id;Opiekun;Miasto", "1;Zofia;Gdańsk", "2;Anna;\"Kraków; centrum\"", "3;Anna;\"dwie\r\nlinie\"", "4;\"Piotr \"\"P\"\"\";");

        CachedSplitColumn cached = CacheValues.Read(Config())!;

        Assert.Equal([("Anna", 2L), ("Piotr \"P\"", 1L), ("Zofia", 1L)], cached.Keys.Select(key => (key.Display, key.RowCount!.Value)));
        Assert.Empty(cached.LeftOut());
    }

    [Fact]
    public void Wiersze_bez_odbiorcy_sa_zgloszone()
    {
        Klienci("Id;Opiekun", "1;Anna", "2;", "3;  ", "4");

        CachedSplitColumn cached = CacheValues.Read(Config())!;

        Assert.Equal("Anna", Assert.Single(cached.Keys).Display);
        Assert.Equal(3, cached.RowsWithoutValue);
        Assert.Contains("(3 wiersze)", Assert.Single(cached.LeftOut()));
    }

    [Fact]
    public void Odbiorca_dostaje_zapis_z_danych_a_inne_zapisy_sa_zgloszone_bo_filtr_ich_nie_znajdzie()
    {
        Klienci("Id;Opiekun", "1;JAN KOWALSKI", "2;Jan Kowalski", "3;Jan Kowalski", "4;Jan Kowalski ", "5;Jan Kowalski ", "6;Jan Kowalski ");

        CachedSplitColumn cached = CacheValues.Read(Config())!;

        SplitKeyCount key = Assert.Single(cached.Keys);
        Assert.Equal(("Jan Kowalski", 2L), (key.Display, key.RowCount!.Value));
        Assert.Equal([("JAN KOWALSKI", 1L), ("Jan Kowalski ", 3L)], cached.OtherSpellings);
        Assert.Contains("'Jan Kowalski ' (3 wiersze)", Assert.Single(cached.LeftOut()));
    }

    [Fact]
    public void Bez_uzywanego_cache_listy_nie_ma()
    {
        Klienci("Id;Opiekun", "1;Anna");
        Assert.NotNull(CacheValues.PathOf(Config()));

        SplitConfig direct = Config();
        direct.PowerPivot.UseCache = false;
        SplitConfig uncached = Config();
        uncached.PowerPivot.Queries[0].Cache = false;
        SplitConfig otherTable = Config();
        otherTable.PowerPivot.SplitTable = "dim_Produkty";
        SplitConfig otherColumn = Config();
        otherColumn.SplitColumn = "Rejon";
        SplitConfig worksheet = Config();
        worksheet.Mode = SplitMode.Worksheet;

        Assert.All([direct, uncached, otherTable, otherColumn, worksheet], config => Assert.Null(CacheValues.Read(config)));
    }

    [Fact]
    public void Plan_idzie_za_cache_a_weryfikacja_szuka_tez_osob_ktore_sa_juz_tylko_w_raporcie()
    {
        Klienci("Id;Opiekun", "1;Anna", "2;Zofia");
        SplitConfig config = Config();

        WorkbookInfo info = Raport("Anna", "Piotr").WithKeysFromCache(CacheValues.Read(config), config);

        Assert.Equal(["Anna", "Zofia"], Przebieg(config, info).Plan.Files.Select(file => file.Name));
        Assert.Equal(["Anna", "Zofia", "Piotr"], info.KeysToLookFor.Select(key => key.Display));
        Assert.Empty(SplitRun.LeftOut([Przebieg(config, info)]));
    }

    [Fact]
    public void Nowa_osoba_spoza_plikow_zbiorczych_jest_w_uwagach_przed_podzialem()
    {
        Klienci("Id;Opiekun", "1;Anna", "2;Zofia", "3;");
        SplitConfig config = Config();
        config.Groups = [new RecipientGroup { Name = "Zespół", Values = ["Anna"] }];

        WorkbookInfo info = Raport("Anna").WithKeysFromCache(CacheValues.Read(config), config);
        List<string> left = SplitRun.LeftOut([Przebieg(config, info)]);

        Assert.Equal(2, left.Count);
        Assert.Equal("tych wartości nie ma w żadnym pliku (1 z 2): Zofia", left[0]);
        Assert.Contains("(1 wiersz)", left[1]);
        Assert.All(left, text => Assert.Contains(text, SplitRun.Warnings([Przebieg(config, info)])));
    }

    [Fact]
    public void Lista_z_modelu_raportu_ostrzega_ze_moze_byc_nieaktualna()
    {
        SplitConfig config = Config();
        config.PowerPivot.UseCache = false;

        WorkbookInfo info = Raport("Anna").WithKeysFromCache(null, config);

        Assert.Equal(["Anna"], info.SplitKeys.Select(key => key.Display));
        Assert.Contains("nie czyta z cache", Assert.Single(info.SplitColumnWarnings));
    }

    [Fact]
    public void Roznica_wobec_raportu_jest_opisana_a_nieczytelny_raport_nie_robi_wszystkich_nowymi()
    {
        SplitKey[] now = [SplitKey.Of("Anna"), SplitKey.Of("Zofia")];

        Assert.Equal(
            "w porównaniu z modelem zapisanym w raporcie doszło 1: Zofia; ubyło 1: Piotr",
            SplitValueChanges.Between([SplitKey.Of("ANNA"), SplitKey.Of("Piotr")], now).Describe());
        Assert.Null(SplitValueChanges.Between([], now).Describe());
        Assert.Equal("A, B i 1 inn.", SplitValueChanges.Names([SplitKey.Of("A"), SplitKey.Of("B"), SplitKey.Of("C")], shown: 2));
    }
}
