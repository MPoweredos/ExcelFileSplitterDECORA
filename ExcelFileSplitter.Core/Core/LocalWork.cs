using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using ExcelFileSplitter.Interop;

namespace ExcelFileSplitter.Core;

/// <summary>
/// Praca na dysku lokalnym, gdy duży raport, jego cache albo folder wynikowy jest na dysku sieciowym. Każdy plik
/// odbiorcy jest po drodze kilka razy kopiowany, otwierany i czytany, więc przez sieć idzie wtedy wielokrotność
/// raportu. Z kopią lokalną idzie raz raport i raz każdy gotowy plik.
/// Kopie mają dane wszystkich odbiorców, dlatego żyją najwyżej tyle co program, który je zrobił.
/// </summary>
public sealed class LocalWork
{
    public const int DefaultMegabytes = 25;

    private const long Megabyte = 1024 * 1024;

    /// <summary>Tyle ma zostać wolne na dysku lokalnym po zrobieniu kopii.</summary>
    private const long SpareSpace = 1024 * Megabyte;

    public static LocalWork Default { get; } = new(
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelFileSplitter", "robocze"),
        IsOnNetwork, FreeSpace);

    private readonly string _root;
    private readonly Func<string, bool> _isRemote;
    private readonly Func<string, long?> _freeSpace;
    private readonly object _gate = new();

    public LocalWork(string root, Func<string, bool> isRemote, Func<string, long?>? freeSpace = null)
    {
        _root = root;
        _isRemote = isRemote;
        _freeSpace = freeSpace ?? (_ => null);
    }

    /// <summary>Folder tego uruchomienia programu. Po nazwie widać, czyj jest, więc resztki po awarii da się posprzątać.</summary>
    private string Own => Path.Combine(_root, OwnerName(Environment.ProcessId, ExcelProcessRegistry.Lookup(Environment.ProcessId)?.StartTicks ?? 0));

    /// <summary>Czy ten plik albo folder jest na dysku sieciowym (także zamapowanym pod literą).</summary>
    public bool IsRemote(string path) => !string.IsNullOrWhiteSpace(path) && _isRemote(path);

    /// <summary>Czy plik z tej ścieżki dostanie kopię lokalną.</summary>
    public bool Applies(string path, int overMegabytes) =>
        overMegabytes > 0 && IsRemote(path) && SizeOf(path) is long size && size >= overMegabytes * Megabyte;

    /// <summary>
    /// Skąd czytać plik: kopia lokalna, jeśli jest na dysku sieciowym i jest duży, a w każdym innym wypadku on sam.
    /// Kopia powstaje raz i jest odnawiana, gdy plik na dysku sieciowym się zmieni.
    /// </summary>
    public string CopyOf(string path, int overMegabytes, IProgressReporter? reporter)
    {
        if (!Applies(path, overMegabytes)) return path;

        lock (_gate)
        {
            string copy = PathOfCopy(path);
            try
            {
                if (IsSameFile(path, copy)) return copy;

                long size = new FileInfo(path).Length;
                if (!HasRoom(size, reporter)) return path;

                var stopwatch = Stopwatch.StartNew();
                Directory.CreateDirectory(Path.GetDirectoryName(copy)!);
                File.Copy(path, copy, overwrite: true);
                File.SetAttributes(copy, FileAttributes.Normal);
                reporter?.Detail($"{Path.GetFileName(path)} jest na dysku sieciowym ({Megabytes(size)}) - skopiowany na dysk " +
                                 $"lokalny w {stopwatch.Elapsed.Text()}, dalej program czyta tę kopię");
                return copy;
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                reporter?.Warning($"nie udało się skopiować {Path.GetFileName(path)} na dysk lokalny " +
                                  $"({exception.Message.Trim()}) - pracuję na dysku sieciowym, wolniej");
                return path;
            }
        }
    }

    /// <summary>
    /// Miejsce na dysku lokalnym dla pliku, który ma trafić na dysk sieciowy; null = można go tworzyć od razu na miejscu.
    /// Gotowy plik przenosi <see cref="Deliver"/> i wtedy to samo miejsce służy jako jego kopia.
    /// </summary>
    public string? PlaceFor(string target, string madeFrom, int overMegabytes, IProgressReporter? reporter)
    {
        if (overMegabytes <= 0 || !IsRemote(target)) return null;
        if (SizeOf(madeFrom) is not long size || size < overMegabytes * Megabyte || !HasRoom(size * 2, reporter)) return null;

        string place = PathOfCopy(target);
        Directory.CreateDirectory(Path.GetDirectoryName(place)!);
        return place;
    }

    /// <summary>Folder na pliki odbiorców, z którego gotowe idą do folderu wynikowego; null = powstają od razu na miejscu.</summary>
    public LocalOutputs? OutputsFor(string outputFolder, string workbook, int overMegabytes, int filesAtOnce, IProgressReporter reporter)
    {
        if (overMegabytes <= 0 || !IsRemote(outputFolder)) return null;
        if (SizeOf(workbook) is not long size || size < overMegabytes * Megabyte) return null;
        if (!HasRoom(size * 2 * Math.Max(1, filesAtOnce), reporter)) return null;

        string folder = Path.Combine(Own, "pliki", Guid.NewGuid().ToString("N"));
        try
        {
            Directory.CreateDirectory(folder);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            reporter.Warning($"nie da się pracować na dysku lokalnym ({exception.Message.Trim()}) - pliki powstaną od razu " +
                             "w folderze wynikowym na dysku sieciowym, wolniej");
            return null;
        }

        reporter.Detail("folder wynikowy jest na dysku sieciowym - każdy plik powstaje i jest sprawdzany na dysku lokalnym, " +
                        "a do folderu wynikowego trafia dopiero gotowy");
        return new LocalOutputs(folder);
    }

    /// <summary>
    /// Kopiuje na dysk lokalny pliki cache potrzebne do podziału. Null = cache jest lokalny albo zostaje tam, gdzie jest.
    /// </summary>
    public string? CopyOfFolder(string folder, IReadOnlyList<string> files, int overMegabytes, IProgressReporter reporter)
    {
        if (overMegabytes <= 0 || !IsRemote(folder)) return null;

        string? copy = null;
        try
        {
            long size = files.Sum(file => new FileInfo(Path.Combine(folder, file)).Length);
            if (size < overMegabytes * Megabyte || !HasRoom(size * 2, reporter)) return null;

            var stopwatch = Stopwatch.StartNew();
            copy = Path.Combine(Own, "cache", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(copy);
            foreach (string file in files) File.Copy(Path.Combine(folder, file), Path.Combine(copy, file));

            reporter.Detail($"folder cache jest na dysku sieciowym ({Megabytes(size)}) - skopiowany na dysk lokalny w " +
                            $"{stopwatch.Elapsed.Text()}. Szybciej będzie wskazać folder cache na tym komputerze");
            return copy;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            if (copy is not null) DeleteFolder(copy);
            reporter.Warning($"nie udało się skopiować cache na dysk lokalny ({exception.Message.Trim()}) - podział czyta go z " +
                             "dysku sieciowego, wolniej");
            return null;
        }
    }

    /// <summary>
    /// Kopiuje gotowy plik na miejsce. Najpierw pod nazwą tymczasową, żeby przerwane kopiowanie nigdy nie zostawiło
    /// niepełnego pliku pod właściwą nazwą.
    /// </summary>
    public static void Deliver(string from, string to, int attempts = 3, Action<TimeSpan>? wait = null)
    {
        string temporary = Path.Combine(Path.GetDirectoryName(to)!, $"~{Guid.NewGuid():N}.tmp");
        for (int attempt = 1; ; attempt++)
        {
            try
            {
                File.Copy(from, temporary, overwrite: true);
                File.Move(temporary, to, overwrite: true);
                return;
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                TryDeleteFile(temporary);
                if (attempt >= attempts) throw;
                (wait ?? Thread.Sleep)(TimeSpan.FromSeconds(attempt * 2 - 1));
            }
        }
    }

    /// <summary>Kasuje wszystko, co zrobiło to uruchomienie programu.</summary>
    public void DeleteOwn()
    {
        lock (_gate) DeleteFolder(Own);
    }

    /// <summary>Kasuje kopie po uruchomieniach, które nie zdążyły po sobie posprzątać. Zwraca, ile folderów nie dało się skasować.</summary>
    public int DeleteLeftByEarlierRuns()
    {
        try
        {
            if (!Directory.Exists(_root)) return 0;
            return Directory.EnumerateDirectories(_root)
                .Where(folder => OwnerIsGone(Path.GetFileName(folder), ExcelProcessRegistry.Lookup))
                .ToList()
                .Count(folder => !DeleteFolder(folder));
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return 0;
        }
    }

    private static string OwnerName(int processId, long startTicks) =>
        string.Create(CultureInfo.InvariantCulture, $"{processId}-{startTicks}");

    /// <summary>Folderu o obcej nazwie nie ruszamy.</summary>
    internal static bool OwnerIsGone(string folderName, Func<int, RunningProcess?> lookup)
    {
        string[] parts = folderName.Split('-');
        return parts.Length == 2
               && int.TryParse(parts[0], NumberStyles.None, CultureInfo.InvariantCulture, out int processId)
               && long.TryParse(parts[1], NumberStyles.None, CultureInfo.InvariantCulture, out long startTicks)
               && lookup(processId)?.StartTicks != startTicks;
    }

    private string PathOfCopy(string path)
    {
        string full = Path.GetFullPath(path);
        string hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(full.ToUpperInvariant())))[..12];
        return Path.Combine(Own, "kopie", hash, Path.GetFileName(full));
    }

    /// <summary>Dyski sieciowe potrafią zaokrąglać czas zapisu, więc dwie sekundy różnicy to nadal ten sam plik.</summary>
    private static bool IsSameFile(string path, string copy)
    {
        var there = new FileInfo(path);
        var here = new FileInfo(copy);
        return here.Exists && here.Length == there.Length
               && (here.LastWriteTimeUtc - there.LastWriteTimeUtc).Duration() <= TimeSpan.FromSeconds(2);
    }

    private bool HasRoom(long needed, IProgressReporter? reporter)
    {
        if (_freeSpace(_root) is not long free || free >= needed + SpareSpace) return true;

        reporter?.Warning($"na dysku lokalnym jest za mało miejsca na kopię (wolne {Megabytes(free)}, potrzeba " +
                          $"{Megabytes(needed + SpareSpace)}) - pracuję na dysku sieciowym, wolniej");
        return false;
    }

    private static long? SizeOf(string path)
    {
        try
        {
            var file = new FileInfo(path);
            return file.Exists ? file.Length : null;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException
                                              or NotSupportedException)
        {
            return null;
        }
    }

    private static long? FreeSpace(string path)
    {
        try
        {
            string? root = Path.GetPathRoot(Path.GetFullPath(path));
            return root is null ? null : new DriveInfo(root).AvailableFreeSpace;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException)
        {
            return null;
        }
    }

    public static bool IsOnNetwork(string path)
    {
        if (!OperatingSystem.IsWindows()) return false;
        try
        {
            return IsOnNetwork(Path.GetFullPath(path), root => new DriveInfo(root).DriveType);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException
                                              or NotSupportedException or System.Security.SecurityException)
        {
            return false;
        }
    }

    internal static bool IsOnNetwork(string fullPath, Func<string, DriveType> typeOfDrive)
    {
        if (fullPath.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) return true;

        if (fullPath.StartsWith(@"\\?\", StringComparison.Ordinal) || fullPath.StartsWith(@"\\.\", StringComparison.Ordinal))
            fullPath = fullPath[4..];
        else if (fullPath.StartsWith(@"\\", StringComparison.Ordinal))
            return true;

        return fullPath.Length >= 2 && char.IsAsciiLetter(fullPath[0]) && fullPath[1] == ':'
               && typeOfDrive(fullPath[0] + @":\") == DriveType.Network;
    }

    internal static string Megabytes(long bytes) => $"{bytes / (double)Megabyte:N0} MB";

    internal static bool TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
            return true;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    internal static bool DeleteFolder(string folder)
    {
        try
        {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
            return true;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }
}

/// <summary>Folder na dysku lokalnym, w którym powstają pliki odbiorców, zanim trafią do folderu wynikowego.</summary>
public sealed class LocalOutputs(string folder) : IDisposable
{
    /// <summary>Do testów: jak przenosić gotowy plik.</summary>
    internal Action<string, string> Deliver { get; set; } = (from, to) => LocalWork.Deliver(from, to);

    public string PathFor(string outputPath) => Path.Combine(folder, Path.GetFileName(outputPath));

    public void Dispose() => LocalWork.DeleteFolder(folder);
}
