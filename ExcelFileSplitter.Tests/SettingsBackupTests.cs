using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class SettingsBackupTests : IDisposable
{
    private static readonly DateTime Start = new(2026, 12, 23, 8, 0, 0);

    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-kopie-{Guid.NewGuid():N}");
    private readonly SettingsBackup _backup;

    public SettingsBackupTests() => _backup = new SettingsBackup(_folder);

    public void Dispose()
    {
        if (Directory.Exists(_folder)) Directory.Delete(_folder, recursive: true);
    }

    private static SplitConfig Config(string source = "Raport.xlsm", string column = "Opiekun") => new()
    {
        Mode = SplitMode.Worksheet,
        SourceWorkbook = Path.Combine(Path.GetTempPath(), source),
        OutputFolder = Path.GetTempPath(),
        SplitColumn = column,
        SheetsToKeep = ["Raport"],
    };

    private int Files() => Directory.EnumerateFiles(_folder).Count();

    [Fact]
    public void Kopie_da_sie_wczytac_jak_zwykle_ustawienia()
    {
        string path = _backup.Save(Config(), Start);

        SplitConfig loaded = SplitConfig.Load(path);
        Assert.Equal("Opiekun", loaded.SplitColumn);
        Assert.Equal(["Raport"], loaded.SheetsToKeep);

        SavedSettings saved = Assert.Single(_backup.Recent(5));
        Assert.Equal((path, Start, "Raport.xlsm", "Opiekun"), (saved.Path, saved.SavedAt, saved.Report, saved.SplitBy));
    }

    [Fact]
    public void Te_same_ustawienia_maja_jedna_kopie_z_ostatnia_data()
    {
        _backup.Save(Config(), Start);
        _backup.Save(Config(), Start.AddMinutes(5));

        Assert.Equal(1, Files());
        Assert.Equal(Start.AddMinutes(5), Assert.Single(_backup.Recent(5)).SavedAt);
    }

    [Fact]
    public void Zostaje_ostatnie_dziesiec_wersji_ustawien_jednego_raportu()
    {
        for (int i = 0; i < 15; i++)
        {
            SplitConfig config = Config();
            config.Values = [$"Osoba {i}"];
            _backup.Save(config, Start.AddMinutes(i));
        }

        Assert.Equal(SettingsBackup.KeptPerReport, Files());
        Assert.Equal(["Osoba 14"], Assert.Single(_backup.Recent(5)).Config.Values);
    }

    [Fact]
    public void Lista_pokazuje_kazdy_raport_i_kazda_kolumne_raz_od_najnowszych()
    {
        _backup.Save(Config("A.xlsx"), Start);
        _backup.Save(Config("B.xlsx"), Start.AddMinutes(1));
        _backup.Save(Config("A.xlsx", "Region"), Start.AddMinutes(2));

        Assert.Equal([("A.xlsx", "Region"), ("B.xlsx", "Opiekun"), ("A.xlsx", "Opiekun")],
            _backup.Recent(5).Select(saved => (saved.Report, saved.SplitBy)));
        Assert.Equal(2, _backup.Recent(2).Count);
    }

    [Fact]
    public void Uszkodzona_kopia_i_obcy_plik_nie_przeszkadzaja()
    {
        Assert.Empty(_backup.Recent(5));

        _backup.Save(Config(), Start);
        File.WriteAllText(Path.Combine(_folder, "Raport 2026-12-23 09-00-00.json"), "{ to nie jest");
        File.WriteAllText(Path.Combine(_folder, "notatki.json"), "{}");

        Assert.Single(_backup.Recent(5));
    }
}
