using System.Diagnostics;
using ExcelFileSplitter.Interop;

namespace ExcelFileSplitter.Core;

/// <summary>
/// Excele wątków roboczych. Każdy wątek ma najwyżej jednego: tworzy w nim plik, sprawdza go i - jeśli pozwala na to
/// <see cref="ExcelReuse"/> - zostawia na następny. Excel, w którym coś się nie udało, nigdy nie zostaje.
/// </summary>
internal sealed class WorkerExcels(ExcelReuse rules, Func<IExcelProcess> start, Func<MachineMemory> machine) : IDisposable
{
    private sealed class Slot
    {
        public IExcelProcess? Excel;
        public int FilesInExcel;
        public bool WaitsForVerification;
        public bool FileInReusedExcel;

        public int Files;
        public int Starts;
    }

    private readonly ThreadLocal<Slot> _slots = new(() => new Slot(), trackAllValues: true);

    private Slot Mine => _slots.Value!;

    /// <summary>Czy bieżąca próba utworzenia pliku idzie w Excelu, który robił już inny plik.</summary>
    public bool FileInReusedExcel => Mine.FileInReusedExcel;

    /// <summary>Excel, który utworzył plik i czeka, żeby go sprawdzić.</summary>
    public IExcelProcess? WaitingForVerification => Mine.WaitsForVerification ? Mine.Excel : null;

    /// <summary>Przed każdą próbą: dopóki próba nie weźmie Excela, żaden błąd nie jest winą używanego.</summary>
    public void BeginAttempt() => Mine.FileInReusedExcel = false;

    public IExcelProcess Take(IProgressReporter reporter)
    {
        Slot slot = Mine;
        if (slot.Excel is not null)
        {
            string? problem = rules.On
                ? slot.Excel.WhyNotReadyForNextFile()
                : "używanie jednego Excela do kilku plików zostało w tym przebiegu wyłączone";
            if (problem is null)
            {
                slot.FilesInExcel++;
                slot.FileInReusedExcel = true;
                long memory = slot.Excel.MemoryBytes();
                reporter.Detail($"Excel z poprzedniego pliku: robi {slot.FilesInExcel}. plik z najwyżej " +
                                $"{rules.FilesPerExcel}" +
                                (memory > 0 ? $", zajmuje {ExcelReuse.Gigabytes(memory)} pamięci" : ""));
                return slot.Excel;
            }

            Close(reporter, $"nie nadawał się na następny plik: {problem}");
        }

        IExcelProcess fresh = start();
        reporter.Detail($"start Excela {fresh.Startup.Text()}");

        slot.Excel = fresh;
        slot.FilesInExcel = 1;
        slot.FileInReusedExcel = false;
        slot.Starts++;
        return fresh;
    }

    public void KeepForVerification() => Mine.WaitsForVerification = true;

    /// <summary>Plik gotowy i sprawdzony: Excel zostaje na następny albo ustępuje miejsca nowemu.</summary>
    public void KeepForNextFile(IProgressReporter reporter)
    {
        Slot slot = Mine;
        slot.WaitsForVerification = false;
        if (slot.Excel is null) return;

        MachineMemory memory = machine();
        if (rules.LowMemoryWarning(memory) is { } warning) reporter.Warning(warning);

        string? why = rules.WhyReplace(slot.FilesInExcel, slot.Excel.MemoryBytes(), memory);
        if (why is not null) Close(reporter, why);
    }

    public void Close(IProgressReporter reporter, string why = "")
    {
        Slot slot = Mine;
        slot.WaitsForVerification = false;
        if (slot.Excel is not IExcelProcess excel) return;

        slot.Excel = null;
        Quit("", excel, reporter, why);
    }

    public static void Quit(string what, IExcelProcess excel, IProgressReporter reporter, string why = "")
    {
        var closing = Stopwatch.StartNew();
        excel.Dispose();

        reporter.Detail($"{what}zamknięcie Excela {closing.Elapsed.Text()} ({excel.DescribeShutdown()})" +
                        (why.Length > 0 ? $" - {why}" : ""));
        if (excel.Crashed)
            reporter.Warning($"{what}Excel zakończył się awarią (kod {excel.ExitCodeText()}). Jeśli w tle pojawił " +
                             "się wtedy pusty Excel, to Windows uruchomił go ponownie po tej awarii - można go zamknąć");
    }

    /// <summary>Plik nie udał się w używanym Excelu i powstaje jeszcze raz na nowym.</summary>
    public void NoteProblem(IProgressReporter reporter)
    {
        if (rules.NoteProblem())
            reporter.Warning($"to już {ExcelReuse.ProblemsUntilOff}. plik, który nie udał się w Excelu używanym do " +
                             "kilku plików - do końca przebiegu każdy plik dostanie własnego Excela");
    }

    public void NoteFileVerified() => Mine.Files++;

    public void EndWorker(IProgressReporter reporter)
    {
        Slot slot = Mine;
        Close(reporter);

        if (rules.FilesPerExcel > 1 && slot.Files > 0)
            reporter.Detail($"sprawdzonych plików w tym wątku: {slot.Files}, startów Excela: {slot.Starts}");
    }

    public void Dispose()
    {
        foreach (Slot slot in _slots.Values)
        {
            slot.Excel?.Dispose();
            slot.Excel = null;
        }

        _slots.Dispose();
    }
}
