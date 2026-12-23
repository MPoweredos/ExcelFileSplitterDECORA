namespace ExcelFileSplitter.Core;

/// <summary>Pamięć komputera: ile jest w sumie i czy właśnie się kończy.</summary>
public readonly record struct MachineMemory(long TotalBytes, bool RunningLow, long UsedBytes = 0)
{
    /// <summary>Stan z ostatniego sprzątania .NET - robimy je przy każdym zamknięciu skoroszytu.</summary>
    public static MachineMemory Now()
    {
        GCMemoryInfo info = GC.GetGCMemoryInfo();
        if (info.TotalAvailableMemoryBytes == 0)
        {
            GC.Collect(0);
            info = GC.GetGCMemoryInfo();
        }

        return new MachineMemory(
            info.TotalAvailableMemoryBytes,
            info.HighMemoryLoadThresholdBytes > 0 && info.MemoryLoadBytes >= info.HighMemoryLoadThresholdBytes,
            info.MemoryLoadBytes);
    }

    public string Describe() => UsedBytes > 0
        ? $"zajęte {ExcelReuse.Gigabytes(UsedBytes)} z {ExcelReuse.Gigabytes(TotalBytes)}"
        : $"w sumie {ExcelReuse.Gigabytes(TotalBytes)}";
}

/// <summary>
/// Zasady używania jednego Excela do kilku plików: ile plików najwyżej, kiedy wymienić go wcześniej i kiedy
/// przestać, bo nie działa. Wspólne dla wszystkich wątków przebiegu.
/// </summary>
public sealed class ExcelReuse(int filesPerExcel, long memoryLimitBytes)
{
    /// <summary>Po tylu nieudanych plikach w używanym Excelu każdy następny plik dostaje własnego.</summary>
    public const int ProblemsUntilOff = 2;

    private const long OneGigabyte = 1L << 30;

    private int _problems;
    private int _off;
    private int _lowMemoryReported;

    public int FilesPerExcel { get; } = Math.Max(filesPerExcel, 1);

    public long MemoryLimitBytes { get; } = memoryLimitBytes;

    /// <summary>
    /// Granica, gdy w komputerze kończy się pamięć. Excel po zamknięciu pliku trzyma zwykle ok. 0,3 GB i nowy zajmie
    /// tyle samo, więc wymiana takiego nic nie zwalnia, a kosztuje ok. 10 s na plik.
    /// </summary>
    public long LowMemoryLimitBytes => Math.Max(OneGigabyte / 2, MemoryLimitBytes / 4);

    public bool On => FilesPerExcel > 1 && Volatile.Read(ref _off) == 0;

    /// <summary>
    /// Excel, który po zamknięciu pliku nadal trzyma więcej niż swoją część z 40% pamięci komputera, tylko zabiera
    /// ją następnym plikom i sąsiednim Excelom.
    /// </summary>
    public static long MemoryLimitFor(long machineBytes, int excelsAtOnce) =>
        Math.Max(OneGigabyte, machineBytes / 5 * 2 / Math.Max(excelsAtOnce, 1));

    /// <summary>
    /// null = Excel zostaje na następny plik; inaczej powód wymiany (pusty, gdy każdy plik i tak ma własnego).
    /// </summary>
    public string? WhyReplace(int filesDone, long excelBytes, MachineMemory machine)
    {
        if (!On) return "";
        if (filesDone >= FilesPerExcel) return $"zrobił {filesDone} plik(ów), następny plik dostanie nowego";
        if (excelBytes > MemoryLimitBytes)
            return $"po zamknięciu pliku nadal zajmował {Gigabytes(excelBytes)} pamięci (granica " +
                   $"{Gigabytes(MemoryLimitBytes)}), następny plik dostanie nowego";
        if (machine.RunningLow && excelBytes > LowMemoryLimitBytes)
            return $"w komputerze kończy się pamięć ({machine.Describe()}), a po zamknięciu pliku nadal zajmował " +
                   $"{Gigabytes(excelBytes)}, następny plik dostanie nowego";
        return null;
    }

    /// <summary>Ostrzeżenie o kończącej się pamięci komputera; null = pamięci nie brakuje albo już o tym było.</summary>
    public string? LowMemoryWarning(MachineMemory machine) =>
        machine.RunningLow && Interlocked.Exchange(ref _lowMemoryReported, 1) == 0
            ? $"w komputerze kończy się pamięć ({machine.Describe()}) i to spowalnia podział - zamknij programy, " +
              "których teraz nie potrzebujesz"
            : null;

    /// <summary>Plik nie udał się w używanym Excelu. Zwraca true, gdy to przesądziło o wyłączeniu.</summary>
    public bool NoteProblem() => Interlocked.Increment(ref _problems) >= ProblemsUntilOff && TurnOff();

    /// <summary>Od teraz każdy plik dostaje własnego Excela. Zwraca true tylko temu, kto wyłączył pierwszy.</summary>
    public bool TurnOff() => FilesPerExcel > 1 && Interlocked.Exchange(ref _off, 1) == 0;

    internal static string Gigabytes(long bytes) => $"{bytes / (double)OneGigabyte:0.0} GB";
}
