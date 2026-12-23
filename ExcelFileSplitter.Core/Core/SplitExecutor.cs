using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.ExceptionServices;
using ExcelFileSplitter.Interop;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelFileSplitter.Core;

public interface IVerificationResult
{
    bool Ok { get; }

    /// <summary>Wiersze odbiorcy w gotowym pliku; null = nie wiadomo.</summary>
    long? RowCount => null;

    /// <summary>Wynik kontroli kompletności; null = nie była włączona.</summary>
    Completeness? Completeness => null;

    string Summary();
}

public sealed record SplitEvidence(
    List<SplitKey> KeysInData,
    long KeptRowCount,
    bool DataSheetInFile,
    HashSet<string>? LegalInOtherColumns,
    List<string> StaleSlicerItems,
    List<string> BrokenFormulas)
{
    public List<string> StalePivotTables { get; init; } = [];

    public required PivotRefresh PivotRefresh { get; init; }

    public Completeness? Completeness { get; init; }
}

public interface ISplitStrategy : IDisposable
{
    void PrepareOnce(IProgressReporter reporter);

    SplitEvidence? CreateRecipientWorkbook(Recipient recipient, string outputPath, IProgressReporter reporter);

    IVerificationResult Verify(string outputPath, Recipient recipient, SplitEvidence? evidence, IProgressReporter reporter);
}

/// <summary>
/// Strategia, która umie tworzyć kilka plików naraz: każdy wątek STA ma własnego Excela, a
/// <see cref="ISplitStrategy.CreateRecipientWorkbook"/> i <see cref="ISplitStrategy.Verify"/> jednego pliku
/// wołane są zawsze na tym samym wątku.
/// </summary>
public interface IParallelSplitStrategy : ISplitStrategy
{
    /// <summary>Ile plików naraz; 1 = jeden po drugim.</summary>
    int FilesAtOnce { get; }

    /// <summary>
    /// Woła go po ostatnim pliku wątek, który tworzył pliki (także przy pracy jeden po drugim): zwalnia to, co ten
    /// wątek jeszcze trzyma.
    /// </summary>
    void EndWorker(IProgressReporter reporter);
}

public sealed record SplitOutcome(
    Recipient Recipient, string Path, TimeSpan Duration, IVerificationResult? Verification, string? Error)
{
    public bool Ok => Error is null && (Verification is null || Verification.Ok);

    /// <summary>Plik jest dobry, ale może w nim czegoś brakować.</summary>
    public IReadOnlyList<string> Doubts => Verification?.Completeness?.Doubts ?? [];

    public string FileName => Path.Length == 0
        ? $"(plik odbiorcy {Recipient.Name} został skasowany)"
        : System.IO.Path.GetFileName(Path);
}

public static class SplitExecutor
{
    public static List<SplitOutcome> CreateRecipientFiles(
        SplitConfig config, IReadOnlyList<Recipient> recipients, ISplitStrategy strategy, IProgressReporter reporter,
        CancellationToken cancellation = default)
    {
        Directory.CreateDirectory(Path.GetFullPath(config.OutputFolder));

        strategy.PrepareOnce(reporter);

        using LocalOutputs? local = config.Local.OutputsFor(
            Path.GetFullPath(config.OutputFolder), config.WorkbookToProcess(), config.LocalCopyOverMegabytes,
            (strategy as IParallelSplitStrategy)?.FilesAtOnce ?? 1, reporter);
        return CreateRecipientFiles(config, recipients, strategy, local, reporter, cancellation);
    }

    internal static List<SplitOutcome> CreateRecipientFiles(
        SplitConfig config, IReadOnlyList<Recipient> recipients, ISplitStrategy strategy, LocalOutputs? local,
        IProgressReporter reporter, CancellationToken cancellation)
    {
        int atOnce = strategy is IParallelSplitStrategy parallel
            ? Math.Min(Math.Max(parallel.FilesAtOnce, 1), recipients.Count)
            : 1;

        var stopwatch = Stopwatch.StartNew();
        List<SplitOutcome> outcomes = atOnce > 1
            ? CreateSeveralAtOnce(config, recipients, (IParallelSplitStrategy)strategy, atOnce, local, reporter, cancellation)
            : CreateOneByOne(config, recipients, strategy, local, reporter, cancellation);

        if (outcomes.Count > 0)
            reporter.Detail($"czas tworzenia plików: {stopwatch.Elapsed:mm\\:ss} ({outcomes.Count} plik(ów)" +
                            (atOnce > 1 ? $", po {atOnce} naraz)" : ", jeden po drugim)"));

        return outcomes;
    }

    private static List<SplitOutcome> CreateOneByOne(
        SplitConfig config, IReadOnlyList<Recipient> recipients, ISplitStrategy strategy, LocalOutputs? local,
        IProgressReporter reporter, CancellationToken cancellation)
    {
        var outcomes = new List<SplitOutcome>();
        try
        {
            for (int i = 0; i < recipients.Count; i++)
            {
                if (cancellation.IsCancellationRequested)
                {
                    reporter.Warning(Cancelled(outcomes.Count, recipients.Count));
                    break;
                }

                outcomes.Add(CreateOne(config, recipients, i, strategy, local, reporter));
            }
        }
        finally
        {
            (strategy as IParallelSplitStrategy)?.EndWorker(reporter);
        }

        return outcomes;
    }

    /// <summary>
    /// Kilka plików naraz: każdy wątek STA bierze kolejnego odbiorcę i tworzy jego plik we własnym Excelu.
    /// Kontrole i weryfikacja są te same co przy pracy jeden po drugim. Log pliku trafia do okna w całości,
    /// gdy plik jest gotowy, żeby wpisy kilku plików się nie przeplatały.
    /// </summary>
    private static List<SplitOutcome> CreateSeveralAtOnce(
        SplitConfig config, IReadOnlyList<Recipient> recipients, IParallelSplitStrategy strategy, int atOnce,
        LocalOutputs? local, IProgressReporter reporter, CancellationToken cancellation)
    {
        reporter.Step($"Tworzę po {atOnce} pliki naraz, każdy w osobnym Excelu ({DescribeMachine()}). Log pliku " +
                      "pojawia się w całości, gdy plik jest gotowy; pliki z największą liczbą wartości zaczynają się " +
                      "pierwsze, żeby na końcu nie czekać na jeden duży plik");

        int[] order = StartOrder(recipients);
        var outcomes = new SplitOutcome?[recipients.Count];
        var logGate = new object();
        var failures = new ConcurrentQueue<Exception>();
        int taken = -1;

        void Flush(BufferedProgressReporter buffer)
        {
            lock (logGate) buffer.FlushTo(reporter);
        }

        void Work()
        {
            try
            {
                while (!cancellation.IsCancellationRequested && failures.IsEmpty)
                {
                    int slot = Interlocked.Increment(ref taken);
                    if (slot >= order.Length) return;

                    int index = order[slot];
                    var buffer = new BufferedProgressReporter();
                    try
                    {
                        outcomes[index] = CreateOne(config, recipients, index, strategy, local, buffer);
                    }
                    finally
                    {
                        Flush(buffer);
                    }
                }
            }
            catch (Exception exception)
            {
                failures.Enqueue(exception);
            }
            finally
            {
                var buffer = new BufferedProgressReporter();
                try
                {
                    strategy.EndWorker(buffer);
                }
                catch (Exception exception)
                {
                    failures.Enqueue(exception);
                }
                finally
                {
                    Flush(buffer);
                }
            }
        }

        List<Thread> workers = Enumerable.Range(1, atOnce).Select(number =>
        {
            var thread = new Thread(Work, 16 * 1024 * 1024) { IsBackground = true, Name = $"Excel (STA) {number}" };
            if (OperatingSystem.IsWindows()) thread.SetApartmentState(ApartmentState.STA);
            return thread;
        }).ToList();

        foreach (Thread worker in workers) worker.Start();
        foreach (Thread worker in workers) worker.Join();

        if (failures.TryDequeue(out Exception? failure)) ExceptionDispatchInfo.Capture(failure).Throw();

        List<SplitOutcome> done = outcomes.OfType<SplitOutcome>().ToList();
        if (done.Count < recipients.Count && cancellation.IsCancellationRequested)
            reporter.Warning(Cancelled(done.Count, recipients.Count));

        return done;
    }

    private static string DescribeMachine()
    {
        long memory = GC.GetGCMemoryInfo().TotalAvailableMemoryBytes;
        return $"komputer: {Environment.ProcessorCount} rdzeni logicznych" +
               (memory > 0 ? $", {memory / 1073741824.0:0} GB pamięci" : "");
    }

    /// <summary>Kolejność startu przy kilku plikach naraz: najpierw te z największą liczbą wartości.</summary>
    internal static int[] StartOrder(IReadOnlyList<Recipient> recipients) =>
        Enumerable.Range(0, recipients.Count)
            .OrderByDescending(index => recipients[index].Keys.Count)
            .ThenBy(index => index)
            .ToArray();

    private static string Cancelled(int done, int all) =>
        $"przerwano na żądanie użytkownika - gotowych plików: {done} z {all}, reszta nie powstała";

    private static SplitOutcome CreateOne(
        SplitConfig config, IReadOnlyList<Recipient> recipients, int index, ISplitStrategy strategy,
        LocalOutputs? local, IProgressReporter reporter)
    {
        Recipient recipient = recipients[index];
        string finalPath = config.OutputPathFor(recipient.Name);
        string rejectedPath = RejectedPathFor(finalPath);
        string outputPath = local?.PathFor(finalPath) ?? finalPath;
        var stopwatch = Stopwatch.StartNew();

        if (File.Exists(rejectedPath)) TryDelete(rejectedPath, reporter);

        reporter.Step($"({index + 1}/{recipients.Count}) {recipient.Name}" +
                      (recipient.IsGroup ? $"  <- {string.Join(", ", recipient.KeyLabels)}" : ""));

        IVerificationResult? verification = null;
        string? error = null;
        try
        {
            SplitEvidence? evidence = strategy.CreateRecipientWorkbook(recipient, outputPath, reporter);
            if (config.Verify)
            {
                var verifyTimer = Stopwatch.StartNew();
                verification = strategy.Verify(outputPath, recipient, evidence, reporter);
                reporter.Detail($"weryfikacja {verifyTimer.Elapsed:mm\\:ss} - {verification.Summary()}");
                if (verification.Completeness is { } completeness)
                {
                    if (completeness.Doubts.Count > 0) reporter.Warning($"{recipient.Name}: {completeness.Describe()}");
                    else reporter.Detail($"kompletność: {completeness.Describe()}");
                }
            }
        }
        catch (Exception ex)
        {
            error = ex.Message;
            reporter.Detail($"BŁĄD: {ex.Message}");
        }

        var outcome = new SplitOutcome(recipient, outputPath, TimeSpan.Zero, verification, error);
        if (local is not null) outcome = PutInOutputFolder(outcome, finalPath, rejectedPath, local, reporter);
        else if (!outcome.Ok)
            outcome = outcome with
            {
                Path = File.Exists(outputPath) ? Quarantine(outputPath, rejectedPath, reporter) : "",
            };

        stopwatch.Stop();
        reporter.Detail($"razem {stopwatch.Elapsed:mm\\:ss} -> {outcome.FileName}");
        return outcome with { Duration = stopwatch.Elapsed };
    }

    /// <summary>
    /// Przenosi plik zrobiony na dysku lokalnym do folderu wynikowego. Gdy nowy plik się nie udał, znika też ten z
    /// poprzedniego podziału - tak samo jak wtedy, gdy pliki powstają od razu na miejscu - żeby nikt go nie wysłał
    /// zamiast nowego.
    /// </summary>
    private static SplitOutcome PutInOutputFolder(
        SplitOutcome outcome, string finalPath, string rejectedPath, LocalOutputs local, IProgressReporter reporter)
    {
        string made = outcome.Path;
        bool delivered = false;
        try
        {
            if (!File.Exists(made)) return outcome with { Path = "" };

            var stopwatch = Stopwatch.StartNew();
            string target = outcome.Ok ? finalPath : rejectedPath;
            local.Deliver(made, target);
            reporter.Detail($"przeniesienie do folderu wynikowego {stopwatch.Elapsed.Text()} " +
                            $"({LocalWork.Megabytes(new FileInfo(made).Length)})");
            delivered = outcome.Ok;
            return outcome with { Path = target };
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            string problem = $"nie udało się zapisać pliku w folderze wynikowym ({exception.Message.Trim()})";
            reporter.Warning($"{Path.GetFileName(finalPath)}: {problem}");
            return outcome with
            {
                Path = "",
                Error = outcome.Ok
                    ? $"plik powstał i przeszedł kontrolę, ale {problem}. Sprawdź, czy ktoś nie ma go otwartego i czy folder jest " +
                      "dostępny, i uruchom podział tylko dla niego"
                    : outcome.Error ?? outcome.Verification?.Summary(),
            };
        }
        finally
        {
            if (!LocalWork.TryDeleteFile(made))
                reporter.Warning($"nie udało się skasować kopii lokalnej {made} - program skasuje ją przy zamknięciu");
            if (!delivered && File.Exists(finalPath)) TryDelete(finalPath, reporter);
        }
    }

    private static bool TryDelete(string path, IProgressReporter reporter)
    {
        try
        {
            File.Delete(path);
            return true;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            reporter.Warning($"nie udało się skasować {Path.GetFileName(path)} ({exception.Message.Trim()})");
            return false;
        }
    }

    private static string Quarantine(string outputPath, string rejectedPath, IProgressReporter reporter)
    {
        try
        {
            File.Move(outputPath, rejectedPath, overwrite: true);
            return rejectedPath;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            reporter.Warning($"nie udało się zmienić nazwy odrzuconego pliku na _NIE_WYSYŁAĆ " +
                             $"({exception.Message.Trim()}) - kasuję go, żeby nie został wysłany przez pomyłkę");
            if (TryDelete(outputPath, reporter)) return "";

            reporter.Warning($"NIE UDAŁO SIĘ SKASOWAĆ pliku {outputPath}. Zawiera on dane WSZYSTKICH " +
                             "odbiorców, a jego nazwa niczym nie ostrzega - skasuj go ręcznie, zanim " +
                             "cokolwiek wyślesz.");
            return outputPath;
        }
    }

    public static ISplitStrategy CreateStrategy(ExcelSession session, SplitConfig config, WorkbookInfo info) =>
        config.Mode == SplitMode.Worksheet
            ? new WorksheetSplit(session, config, info.SplitKeys)
            : new PowerPivotSplit(config, info.KeysToLookFor, info.ModelTables);

    public static string RejectedPathFor(string outputPath) =>
        Path.Combine(Path.GetDirectoryName(outputPath)!,
            Path.GetFileNameWithoutExtension(outputPath) + "_NIE_WYSYŁAĆ" + Path.GetExtension(outputPath));

    public static void DeleteSheetsNotKept(Excel.Workbook workbook, IReadOnlyList<string> sheetsToKeep)
    {
        List<string> present = Interop.Sheets.List(workbook).Select(sheet => sheet.Name).ToList();

        var missing = sheetsToKeep
            .Where(kept => !present.Contains(kept, StringComparer.OrdinalIgnoreCase))
            .ToList();
        if (missing.Count > 0)
            throw new InvalidOperationException(
                $"SheetsToKeep wskazuje arkusze, których nie ma w skoroszycie: {string.Join(", ", missing)}");

        Interop.Sheets.DeleteAllExcept(workbook, sheetsToKeep.ToList());
    }
}
