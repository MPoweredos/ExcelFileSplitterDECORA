using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class ExcelReuseTests
{
    private const long Gigabyte = 1L << 30;

    private static readonly MachineMemory Plenty = new(16 * Gigabyte, RunningLow: false);

    [Fact]
    public void Excel_zostaje_dopoki_nie_zrobi_ustawionej_liczby_plikow()
    {
        var reuse = new ExcelReuse(filesPerExcel: 3, memoryLimitBytes: 2 * Gigabyte);

        Assert.Null(reuse.WhyReplace(1, Gigabyte, Plenty));
        Assert.Null(reuse.WhyReplace(2, Gigabyte, Plenty));
        Assert.Contains("zrobił 3 plik", reuse.WhyReplace(3, Gigabyte, Plenty));
    }

    [Fact]
    public void Excel_ktory_trzyma_za_duzo_pamieci_jest_wymieniany_wczesniej()
    {
        var reuse = new ExcelReuse(filesPerExcel: 10, memoryLimitBytes: 2 * Gigabyte);

        Assert.Null(reuse.WhyReplace(1, 2 * Gigabyte, Plenty));
        Assert.Contains("nadal zajmował", reuse.WhyReplace(1, 2 * Gigabyte + 1, Plenty));
    }

    [Fact]
    public void Przy_konczacej_sie_pamieci_komputera_wymieniany_jest_tylko_Excel_ktorego_zamkniecie_cos_zwolni()
    {
        var reuse = new ExcelReuse(filesPerExcel: 10, memoryLimitBytes: 2 * Gigabyte + 7 * Gigabyte / 10);
        var full = new MachineMemory(14 * Gigabyte, RunningLow: true, UsedBytes: 13 * Gigabyte);

        Assert.Null(reuse.WhyReplace(1, Gigabyte * 3 / 10, full));
        Assert.Contains("kończy się pamięć (zajęte 13", reuse.WhyReplace(1, Gigabyte, full));
        Assert.Null(reuse.WhyReplace(1, Gigabyte, Plenty));
    }

    [Fact]
    public void O_konczacej_sie_pamieci_program_mowi_raz_na_przebieg()
    {
        var reuse = new ExcelReuse(filesPerExcel: 1, memoryLimitBytes: 2 * Gigabyte);
        var full = new MachineMemory(14 * Gigabyte, RunningLow: true, UsedBytes: 13 * Gigabyte);

        Assert.Null(reuse.LowMemoryWarning(Plenty));
        Assert.Contains("zajęte 13", reuse.LowMemoryWarning(full));
        Assert.Null(reuse.LowMemoryWarning(full));
    }

    [Fact]
    public void Nieznana_pamiec_Excela_nie_wymusza_wymiany()
    {
        Assert.Null(new ExcelReuse(5, 2 * Gigabyte).WhyReplace(1, excelBytes: 0, Plenty));
    }

    [Fact]
    public void Przy_jednym_pliku_na_Excela_kazdy_plik_ma_wlasnego()
    {
        var reuse = new ExcelReuse(filesPerExcel: 1, memoryLimitBytes: 2 * Gigabyte);

        Assert.False(reuse.On);
        Assert.Equal("", reuse.WhyReplace(1, 0, Plenty));
        Assert.False(reuse.TurnOff());
    }

    [Theory]
    [InlineData(14, 1, 5.6)]
    [InlineData(14, 2, 2.8)]
    [InlineData(14, 6, 1.0)]
    [InlineData(0, 1, 1.0)]
    public void Granica_pamieci_dzieli_sie_na_Excele_i_nie_spada_ponizej_gigabajta(
        int machineGigabytes, int excels, double expectedGigabytes)
    {
        long limit = ExcelReuse.MemoryLimitFor(machineGigabytes * Gigabyte, excels);

        Assert.Equal(expectedGigabytes, limit / (double)Gigabyte, precision: 2);
    }

    [Fact]
    public void Drugi_nieudany_plik_wylacza_uzywanie_Excela_i_mowi_o_tym_tylko_raz()
    {
        var reuse = new ExcelReuse(filesPerExcel: 5, memoryLimitBytes: 2 * Gigabyte);

        Assert.False(reuse.NoteProblem());
        Assert.True(reuse.On);
        Assert.True(reuse.NoteProblem());
        Assert.False(reuse.On);
        Assert.False(reuse.NoteProblem());
    }
}
