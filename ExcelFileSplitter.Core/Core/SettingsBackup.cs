using System.Globalization;
using System.Text.Json;

namespace ExcelFileSplitter.Core;

/// <summary>Kopia ustawień zapisana przy podziale.</summary>
public sealed record SavedSettings(string Path, DateTime SavedAt, SplitConfig Config)
{
    public string Report => System.IO.Path.GetFileName(Config.SourceWorkbook);

    /// <summary>Według czego dzielony był raport.</summary>
    public string SplitBy => string.Join("; ", Config.SplitPasses()
        .Select(pass => string.Join(" + ", SplitConfig.ColumnNames(pass.SplitColumns, pass.SplitColumn)))
        .Where(columns => columns.Length > 0));

    /// <summary>Ten sam raport dzielony po czymś innym to osobne ustawienia.</summary>
    internal string Identity => (Config.SourceWorkbook + "\u0001" + SplitBy).ToUpperInvariant();
}

/// <summary>
/// Przy każdym podziale odkłada kopię ustawień, na wypadek gdyby użytkownik ich nie zapisał. Nie ma w nich danych z
/// raportu, tylko ścieżki, nazwy tabel i kolumn, nazwy odbiorców oraz adresy do wysyłki.
/// </summary>
public sealed class SettingsBackup(string folder)
{
    /// <summary>Ile ostatnich wersji ustawień zostaje dla jednego raportu.</summary>
    public const int KeptPerReport = 10;

    private const string DateFormat = "yyyy-MM-dd HH-mm-ss";

    public static SettingsBackup Default { get; } = new(Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelFileSplitter", "ustawienia"));

    /// <summary>Zapisuje kopię i zwraca jej ścieżkę. Takie same ustawienia jak ostatnio dostają tylko nową datę.</summary>
    public string Save(SplitConfig config, DateTime now)
    {
        Directory.CreateDirectory(folder);
        string name = SplitConfig.SafeFileNamePart(Path.GetFileNameWithoutExtension(config.SourceWorkbook));
        string path = Path.Combine(folder, $"{name} {now.ToString(DateFormat, CultureInfo.InvariantCulture)}.json");
        config.Save(path);

        string identity = new SavedSettings(path, now, config).Identity;
        List<SavedSettings> earlier = Read().Where(saved => saved.Path != path && saved.Identity == identity).ToList();
        if (earlier.FirstOrDefault() is { } last && File.ReadAllText(last.Path) == File.ReadAllText(path))
        {
            LocalWork.TryDeleteFile(last.Path);
            earlier.RemoveAt(0);
        }

        foreach (SavedSettings old in earlier.Skip(KeptPerReport - 1)) LocalWork.TryDeleteFile(old.Path);
        return path;
    }

    /// <summary>Ostatnie ustawienia każdego raportu, od najnowszych.</summary>
    public List<SavedSettings> Recent(int count) => Read().DistinctBy(saved => saved.Identity).Take(count).ToList();

    private List<SavedSettings> Read()
    {
        try
        {
            if (!Directory.Exists(folder)) return [];
            return Directory.EnumerateFiles(folder, "*.json")
                .Select(TryRead)
                .OfType<SavedSettings>()
                .OrderByDescending(saved => saved.SavedAt)
                .ToList();
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return [];
        }
    }

    private static SavedSettings? TryRead(string path)
    {
        string name = Path.GetFileNameWithoutExtension(path);
        if (name.Length <= DateFormat.Length
            || !DateTime.TryParseExact(name[^DateFormat.Length..], DateFormat, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out DateTime savedAt))
            return null;

        try
        {
            return new SavedSettings(path, savedAt, SplitConfig.Load(path));
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or JsonException
                                              or InvalidOperationException)
        {
            return null;
        }
    }
}
