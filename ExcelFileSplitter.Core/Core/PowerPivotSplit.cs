using System.Collections.Concurrent;
using System.Diagnostics;
using System.Xml;
using ExcelFileSplitter.Interop;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelFileSplitter.Core;

public sealed class RefreshNotConfirmedException(string message, string summary)
    : InvalidOperationException(message)
{
    public string Summary { get; } = summary;
}

public sealed class PowerPivotSplit : IParallelSplitStrategy
{
    private readonly SplitConfig _config;
    private readonly IReadOnlyList<string> _allSplitColumnValues;
    private readonly IReadOnlyList<ModelTableInfo> _referenceTables;
    private List<CollapsedPivot> _collapsedPivots = [];

    private string? _basePath;
    private string? _localCache;
    private string? _expandedCopyPath;
    private List<CollapsedPivot> _expandedInCopy = [];
    private CacheSlicer? _slicer;
    private ExcelReuse _reuse = new(filesPerExcel: 1, memoryLimitBytes: 0);
    private WorkerExcels? _workerExcels;
    private int _skippedQueriesReported;
    private CachedSplitColumn? _rowsOfRecipients;

    /// <summary>Co wczytał ostatnio utworzony plik o tej ścieżce. Dla kontroli kompletności.</summary>
    private readonly ConcurrentDictionary<string, LoadedRows> _loadedRows = new(StringComparer.OrdinalIgnoreCase);

    private sealed record LoadedRows(IReadOnlyList<SlicedTable>? Slice, Dictionary<string, QueryFill>? Fills);
    private bool _queriesSkippedInCopy;

    public PowerPivotSplit(
        SplitConfig config, IReadOnlyList<SplitKey> allSplitKeys, IReadOnlyList<ModelTableInfo> referenceTables)
    {
        _config = config;
        _allSplitColumnValues = allSplitKeys.Select(key => key.Values[0]).ToList();
        _referenceTables = referenceTables;
    }

    // Wszystko, co dotyka Excela przy tworzeniu pliku odbiorcy, idzie przez te pola: testy podstawiają tu
    // udawanego Excela i sprawdzają kolejność prób oraz to, kiedy Excel zostaje na następny plik.
    internal delegate DateTime FileProcessor(
        IExcelProcess excel, Recipient recipient, string outputPath, string splitValue, CacheSlice? slice, bool fromCopy,
        IProgressReporter reporter);

    internal delegate VerificationResult FileVerifier(
        IExcelProcess excel, string outputPath, Recipient recipient, IProgressReporter reporter);

    internal Func<IExcelProcess> StartExcel { get; init; } = () => new ExcelSession();

    internal FileProcessor? ProcessFile { get; init; }

    internal FileVerifier? VerifyFile { get; init; }

    internal Func<MachineMemory> ReadMachineMemory { get; init; } = MachineMemory.Now;

    private WorkerExcels Excels => _workerExcels ??= new WorkerExcels(_reuse, StartExcel, ReadMachineMemory);

    /// <summary>Skoroszyt, z którego powstają pliki. Ustalany raz, żeby w połowie przebiegu nie zmienił się na inny.</summary>
    private string BasePath => _basePath ??= _config.WorkbookToProcess();

    public void PrepareOnce(IProgressReporter reporter)
    {
        PrepareExcelReuse(reporter);

        string path = _basePath = _config.WorkbookToRead(reporter);
        try
        {
            _collapsedPivots = CollapsedPivotLayout.Find(path, _config.PowerPivot.NarrowedTables());
        }
        catch (Exception exception) when (exception is IOException or InvalidDataException or XmlException
                                              or UnauthorizedAccessException)
        {
            _collapsedPivots = [];
            reporter.Warning($"nie udało się odczytać układu tabel przestawnych z {Path.GetFileName(path)} " +
                             $"({exception.Message.Trim()}) - zwinięte tabele nie zostaną rozwinięte na czas " +
                             "odświeżenia; czy nie pamiętają pozycji innych odbiorców, sprawdzi weryfikacja");
        }

        foreach (CollapsedPivot pivot in _collapsedPivots)
            reporter.Detail($"{pivot.Describe()} - w każdym pliku, do którego trafia jej arkusz, zostanie " +
                            "rozwinięta na czas odświeżenia i zwinięta z powrotem");

        PrepareCacheSlices(reporter);
        PrepareCompletenessCheck(reporter);
        if (_collapsedPivots.Count > 0) PrepareExpandedCopy(reporter);
    }

    private void PrepareCompletenessCheck(IProgressReporter reporter)
    {
        if (!_config.CheckCompleteness) return;

        string? why = null;
        if (!_config.Verify) why = "weryfikacja plików jest wyłączona";
        else if ((_rowsOfRecipients = CacheValues.Read(_config, reporter)) is null)
            why = _config.PowerPivot.UseCache
                ? $"nie da się odczytać z cache tabeli '{_config.PowerPivot.SplitTable}'"
                : "podział nie czyta z cache, więc nie ma z czym porównać";

        if (why is not null) reporter.Warning($"kontrola kompletności się nie odbędzie: {why}");
    }

    private VerificationResult WithCompleteness(VerificationResult result, Recipient recipient)
    {
        if (_rowsOfRecipients is null || result.Error is not null) return result;

        _loadedRows.TryGetValue(result.FilePath, out LoadedRows? loaded);
        var keys = recipient.Keys.ToHashSet();
        long expected = _rowsOfRecipients.Keys.Where(entry => keys.Contains(entry.Key)).Sum(entry => entry.RowCount ?? 0);
        return result with
        {
            Completeness = Completeness.OfModel(
                _config.PowerPivot.SplitTable, expected, result.DimensionRowCount, loaded?.Slice, loaded?.Fills),
        };
    }

    private void PrepareExcelReuse(IProgressReporter reporter)
    {
        PowerPivotOptions options = _config.PowerPivot;
        if (options.FilesPerExcel > 1 && !_config.Verify)
            reporter.Warning($"FilesPerExcel = {options.FilesPerExcel} działa tylko z weryfikacją plików, a Verify jest " +
                             "wyłączone - każdy plik dostanie własnego Excela");

        List<string> notVerifiable = SplitVerifier.FilteredButNotVerifiable(_config, _referenceTables);
        if (options.FilesPerExcel > 1 && _config.Verify && notVerifiable.Count > 0)
            reporter.Warning($"weryfikacja nie sprawdzi filtrowanych zapytań: {string.Join(", ", notVerifiable)} (w modelu " +
                             "nie ma ich kolumny filtra), dlatego mimo FilesPerExcel = " +
                             $"{options.FilesPerExcel} każdy plik dostanie własnego Excela");

        _reuse = new ExcelReuse(
            _config.Verify && notVerifiable.Count == 0 ? options.FilesPerExcel : 1,
            ExcelReuse.MemoryLimitFor(ReadMachineMemory().TotalBytes, options.ParallelFiles));
        _workerExcels = new WorkerExcels(_reuse, StartExcel, ReadMachineMemory);

        if (_reuse.On)
            reporter.Detail($"jeden Excel robi po kolei do {_reuse.FilesPerExcel} plików. Wymieniam go wcześniej, gdy " +
                            "coś się w nim nie uda albo gdy po zamknięciu pliku nadal zajmuje ponad " +
                            $"{ExcelReuse.Gigabytes(_reuse.MemoryLimitBytes)} pamięci");
    }

    private void PrepareCacheSlices(IProgressReporter reporter)
    {
        PowerPivotOptions options = _config.PowerPivot;
        if (!options.UseCache || !options.SliceCache || string.IsNullOrWhiteSpace(options.CacheFolder)
            || !options.Queries.Any(query => query.Cache))
            return;

        try
        {
            _localCache = _config.Local.CopyOfFolder(
                Path.GetFullPath(options.CacheFolder), CacheSlicer.FilesOf(options), _config.LocalCopyOverMegabytes, reporter);
            _slicer = new CacheSlicer(options, _localCache ?? options.CacheFolder);
            reporter.Detail("cache CSV będzie cięty na odbiorców - każdy plik czyta tylko wiersze, które mogą do " +
                            "niego trafić; o zawartości pliku nadal decyduje filtr w zapytaniu, a sprawdza ją weryfikacja");
        }
        catch (Exception exception) when (exception is ArgumentException or NotSupportedException
                                              or PathTooLongException or System.Security.SecurityException)
        {
            reporter.Warning($"cache nie będzie cięty na odbiorców ({exception.Message.Trim()}) - każdy plik " +
                             "przeczyta pełny cache, jak dotąd");
        }
    }

    private void PrepareExpandedCopy(IProgressReporter reporter)
    {
        const string what = "kopia z rozwiniętymi tabelami: ";
        string source = BasePath;
        string path = Path.Combine(
            Path.GetTempPath(), $"efs-rozwiniete-{Guid.NewGuid():N}{Path.GetExtension(source)}");
        var stopwatch = Stopwatch.StartNew();

        ExcelSession? session = null;
        Excel.Workbook? workbook = null;
        bool ready = false;
        try
        {
            reporter.Step("Przygotowanie: rozwijam zwinięte tabele przestawne raz, w kopii, z której powstaną " +
                          "wszystkie pliki");

            File.Copy(source, path, overwrite: true);
            File.SetAttributes(path, FileAttributes.Normal);

            session = new ExcelSession();
            reporter.Detail($"{what}start Excela {session.Startup.Text()}");
            workbook = session.OpenWorkbook(path);
            ExcelSession.ReleaseUnusedComObjects();

            List<CollapsedPivot> expanded = CollapsedPivots.ExpandBeforeRefresh(workbook, _collapsedPivots, reporter);
            if (expanded.Count == 0)
            {
                reporter.Detail("w kopii nie udało się rozwinąć żadnej tabeli - każdy plik spróbuje to zrobić sam");
                return;
            }

            var skipping = Stopwatch.StartNew();
            List<string> skipped = Com.Or(() => ConnectionOnlyQueries.ExcludeFromRefreshAll(workbook), []);
            if (skipped.Count > 0)
            {
                reporter.Detail($"{ConnectionOnlyQueries.Describe(skipped)} - ustawione raz, w kopii " +
                                $"({skipping.Elapsed.Text()})");
                Interlocked.Exchange(ref _skippedQueriesReported, 1);
            }

            workbook.Save();
            _expandedCopyPath = path;
            _expandedInCopy = expanded;
            _queriesSkippedInCopy = true;
            ready = true;
            reporter.Detail($"kopia z rozwiniętymi tabelami gotowa {stopwatch.Elapsed.Text()} - pliki odbiorców " +
                            "powstają z niej i po odświeżeniu tylko zwijają tabele z powrotem");
        }
        catch (Exception exception) when (exception is not OutOfMemoryException)
        {
            reporter.Warning("nie udało się przygotować kopii z rozwiniętymi tabelami przestawnymi " +
                             $"({exception.Message.Trim()}) - każdy plik rozwinie je sam, jak dotąd (wolniej)");
        }
        finally
        {
            if (session is not null)
            {
                ExcelSession.CloseWorkbook(workbook, save: false);
                WorkerExcels.Quit(what, session, reporter);
            }

            if (!ready) DeleteFile(path);
        }
    }

    public int FilesAtOnce => _config.PowerPivot.ParallelFiles;

    public void EndWorker(IProgressReporter reporter) => Excels.EndWorker(reporter);

    public void Dispose()
    {
        _workerExcels?.Dispose();
        _workerExcels = null;

        _slicer?.Dispose();
        _slicer = null;

        if (_expandedCopyPath is not null)
        {
            DeleteFile(_expandedCopyPath);
            _expandedCopyPath = null;
        }

        if (_localCache is not null)
        {
            LocalWork.DeleteFolder(_localCache);
            _localCache = null;
        }
    }

    private static void DeleteFile(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
        }
    }

    public IVerificationResult Verify(
        string outputPath, Recipient recipient, SplitEvidence? evidence, IProgressReporter reporter)
    {
        VerificationResult result = VerifyOnce(outputPath, recipient, reporter);
        if (!result.Ok && Excels.FileInReusedExcel)
        {
            reporter.Warning($"{result.Summary()} - ten plik powstał w Excelu, który robił już inne pliki, więc tworzę " +
                             "go jeszcze raz od początku, na nowym Excelu; liczy się tylko wynik tej drugiej próby");

            CreateRecipientWorkbook(recipient, outputPath, reporter);
            result = VerifyOnce(outputPath, recipient, reporter);

            if (result.Ok && _reuse.TurnOff())
                reporter.Warning("na nowym Excelu ten plik jest dobry, więc zawiódł Excel używany do kilku plików - do " +
                                 "końca przebiegu każdy plik dostanie własnego Excela. Pliki, które powstały wcześniej, " +
                                 "przeszły weryfikację każdy z osobna");
        }

        Excels.NoteFileVerified();
        return result;
    }

    private VerificationResult VerifyOnce(string outputPath, Recipient recipient, IProgressReporter reporter)
    {
        FileVerifier check = VerifyFile ?? VerifyInExcel;
        FileVerifier verify = (excel, path, whose, log) => WithCompleteness(check(excel, path, whose, log), whose);

        if (Excels.WaitingForVerification is IExcelProcess sameExcel)
        {
            VerificationResult? inSameExcel = null;
            try
            {
                inSameExcel = verify(sameExcel, outputPath, recipient, reporter);
            }
            finally
            {
                if (inSameExcel is { Ok: true }) Excels.KeepForNextFile(reporter);
                else Excels.Close(reporter);
            }

            if (inSameExcel.Error is null) return inSameExcel;

            reporter.Warning($"weryfikacja w Excelu, który tworzył plik, nie powiodła się ({inSameExcel.Error.Trim()}) - " +
                             "powtarzam ją na nowym Excelu");
            if (Excels.FileInReusedExcel) Excels.NoteProblem(reporter);
        }

        const string what = "weryfikacja: ";
        IExcelProcess fresh = StartExcel();
        reporter.Detail($"{what}start Excela {fresh.Startup.Text()}");
        try
        {
            return verify(fresh, outputPath, recipient, reporter);
        }
        finally
        {
            WorkerExcels.Quit(what, fresh, reporter);
        }
    }

    private VerificationResult VerifyInExcel(
        IExcelProcess excel, string outputPath, Recipient recipient, IProgressReporter reporter) =>
        SplitVerifier.VerifyRecipientFile(
            (ExcelSession)excel, outputPath, _config, recipient, _allSplitColumnValues, _referenceTables, reporter);

    public SplitEvidence? CreateRecipientWorkbook(Recipient recipient, string outputPath, IProgressReporter reporter)
    {
        if (Excels.WaitingForVerification is not null) Excels.Close(reporter);
        _slicer?.DeleteLeftovers();

        string splitValue = CacheSlicer.SplitValueFor(recipient.Keys.Select(key => key.Values[0]));
        CacheSlice? slice = SliceCache(splitValue, reporter);
        bool fromCopy = _expandedCopyPath is not null;

        // Próba w używanym Excelu jest dodatkowa: gdy się nie uda, plik ma jeszcze tyle samo prób na nowym Excelu,
        // ile miałby bez tego ustawienia. Po błędzie Excel jest zamykany, więc taka próba zdarza się najwyżej raz.
        bool secondChance = true;
        try
        {
            while (true)
            {
                try
                {
                    DateTime refreshStarted = CreateOnce(recipient, outputPath, splitValue, slice, fromCopy, reporter);
                    Dictionary<string, QueryFill>? fills = CheckQueriesRefreshedInFile(outputPath, refreshStarted, reporter);
                    _loadedRows[outputPath] = new LoadedRows(slice?.Tables, fills);
                    return null;
                }
                catch (RefreshNotConfirmedException exception) when (secondChance || Excels.FileInReusedExcel)
                {
                    bool inReusedExcel = Excels.FileInReusedExcel;
                    reporter.Warning($"{exception.Summary} - tworzę ten plik jeszcze raz od początku, na nowym Excelu" +
                                     (inReusedExcel
                                         ? " (ten robił już inne pliki)"
                                         : "; jeśli i wtedy się nie potwierdzi, plik dostanie _NIE_WYSYŁAĆ"));
                    DescribeModelInFile(outputPath, reporter);
                    Excels.Close(reporter);

                    if (inReusedExcel) Excels.NoteProblem(reporter);
                    else secondChance = false;
                }
                catch (ParamsTableNotFoundException exception) when (secondChance || Excels.FileInReusedExcel)
                {
                    bool inReusedExcel = Excels.FileInReusedExcel;
                    reporter.Warning($"w otwartym pliku nie ma tabeli parametrów '{_config.PowerPivot.ParamsTable}' " +
                                     $"{exception.Opened}; {DescribeFilesAndDisk(outputPath)} - tworzę ten plik " +
                                     "jeszcze raz" + (fromCopy
                                         ? ", tym razem wprost z przygotowanego skoroszytu (tabele przestawne " +
                                           "rozwinie sam)"
                                         : "") +
                                     (inReusedExcel
                                         ? ", na nowym Excelu (ten robił już inne pliki)"
                                         : "; jeśli i wtedy się nie uda, plik nie powstanie"));
                    fromCopy = false;
                    Excels.Close(reporter);

                    if (inReusedExcel) Excels.NoteProblem(reporter);
                    else secondChance = false;
                }
            }
        }
        catch
        {
            Excels.Close(reporter);
            throw;
        }
        finally
        {
            // Excel, który zostaje na weryfikację albo na następny plik, może jeszcze trzymać pliki wycinka - wtedy
            // skasuje go DeleteLeftovers przed którymś z następnych plików albo Dispose po ostatnim.
            if (slice is not null) _slicer?.Delete(slice.Folder);
        }
    }

    private CacheSlice? SliceCache(string splitValue, IProgressReporter reporter)
    {
        if (_slicer is null) return null;

        var stopwatch = Stopwatch.StartNew();
        try
        {
            CacheSlice slice = _slicer.Create(splitValue);
            reporter.Detail($"wycinek cache {stopwatch.Elapsed.Text()}: {slice.Describe()}");
            return slice;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException
                                              or CacheSliceException or ArgumentException or NotSupportedException)
        {
            reporter.Warning($"nie udało się przyciąć cache dla tego pliku ({exception.Message.Trim()}) - czyta " +
                             "pełny cache, jak dotąd (wolniej)");
            return null;
        }
    }

    private string DescribeFilesAndDisk(string outputPath)
    {
        static string Size(string? path)
        {
            try
            {
                return path is not null && File.Exists(path)
                    ? $"{new FileInfo(path).Length / 1048576.0:0.0} MB"
                    : "brak pliku";
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                return "?";
            }
        }

        static string Free(string path)
        {
            try
            {
                string? root = Path.GetPathRoot(Path.GetFullPath(path));
                return root is null ? "?" : $"{new DriveInfo(root).AvailableFreeSpace / 1073741824.0:0.0} GB";
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException
                                                  or ArgumentException)
            {
                return "?";
            }
        }

        return (_expandedCopyPath is null ? "" : $"kopia z rozwiniętymi tabelami {Size(_expandedCopyPath)}, ") +
               $"przygotowany skoroszyt {Size(BasePath)}, wolne miejsce: {Free(outputPath)} " +
               $"na dysku plików odbiorców, {Free(Path.GetTempPath())} na dysku TEMP";
    }

    private DateTime CreateOnce(
        Recipient recipient, string outputPath, string splitValue, CacheSlice? slice, bool fromCopy,
        IProgressReporter reporter)
    {
        bool excelDiedBefore = false;
        while (true)
        {
            try
            {
                return CopyAndProcess(recipient, outputPath, splitValue, slice, fromCopy, reporter);
            }
            catch (Exception exception) when (Excels.FileInReusedExcel && Com.WorthRetryingOnFreshExcel(exception))
            {
                Excels.Close(reporter);
                reporter.Warning($"nie udało się utworzyć pliku w Excelu, który robił już inne pliki " +
                                 $"({exception.Message.Trim()}) - zaczynam ten plik od nowa, na nowym Excelu");
                Excels.NoteProblem(reporter);
            }
            catch (Exception exception) when (!excelDiedBefore && Com.SessionIsDead(exception))
            {
                excelDiedBefore = true;
                Excels.Close(reporter);
                reporter.Warning($"Excel przestał działać w trakcie tworzenia pliku ({exception.Message.Trim()}) - " +
                                 "zaczynam ten plik od nowa, na nowym Excelu");
            }
        }
    }

    private DateTime CopyAndProcess(
        Recipient recipient, string outputPath, string splitValue, CacheSlice? slice, bool fromCopy,
        IProgressReporter reporter)
    {
        Excels.BeginAttempt();
        fromCopy = fromCopy && _expandedCopyPath is not null;

        var copying = Stopwatch.StartNew();
        File.Copy(fromCopy ? _expandedCopyPath! : BasePath, outputPath, overwrite: true);
        File.SetAttributes(outputPath, FileAttributes.Normal);
        reporter.Detail($"kopia skoroszytu {copying.Elapsed.Text()}");

        bool done = false;
        try
        {
            IExcelProcess excel = Excels.Take(reporter);
            DateTime refreshStarted = (ProcessFile ?? ProcessInExcel)(
                excel, recipient, outputPath, splitValue, slice, fromCopy, reporter);
            done = true;
            return refreshStarted;
        }
        finally
        {
            if (done && _config.Verify) Excels.KeepForVerification();
            else Excels.Close(reporter);

            if (!done) DeleteUnprocessedCopy(outputPath, reporter);
        }
    }

    private static void DeleteUnprocessedCopy(string outputPath, IProgressReporter reporter)
    {
        try
        {
            File.Delete(outputPath);
            reporter.Detail($"skasowano nieprzetworzoną kopię {Path.GetFileName(outputPath)} - miała dane " +
                            "wszystkich odbiorców");
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            reporter.Warning($"nie udało się skasować nieprzetworzonej kopii {Path.GetFileName(outputPath)} " +
                             $"({exception.Message.Trim()}) - ma dane wszystkich odbiorców");
        }
    }

    private string? ConfiguredCacheFolder()
    {
        if (string.IsNullOrWhiteSpace(_config.PowerPivot.CacheFolder)) return null;

        string cacheFolder = _localCache ?? Path.GetFullPath(_config.PowerPivot.CacheFolder);
        return cacheFolder.EndsWith(Path.DirectorySeparatorChar) ? cacheFolder : cacheFolder + Path.DirectorySeparatorChar;
    }

    private static IEnumerable<CollapsedPivot> OnKeptSheets(Recipient recipient, IEnumerable<CollapsedPivot> pivots) =>
        pivots.Where(pivot => recipient.SheetsToKeep.Contains(pivot.Table.Sheet, StringComparer.OrdinalIgnoreCase));

    private DateTime ProcessInExcel(
        IExcelProcess excel, Recipient recipient, string outputPath, string splitValue, CacheSlice? slice,
        bool fromCopy, IProgressReporter reporter)
    {
        var session = (ExcelSession)excel;

        Excel.Workbook? workbook = null;
        DateTime refreshStarted;
        try
        {
            var opening = Stopwatch.StartNew();
            workbook = session.OpenWorkbook(outputPath);
            reporter.Detail($"otwarcie skoroszytu {opening.Elapsed.Text()}");

            var parameters = Stopwatch.StartNew();

            WorkbookParams.SetParameter(
                workbook, _config.PowerPivot.ParamsTable, _config.PowerPivot.UseCacheParamName,
                _config.PowerPivot.UseCache ? "1" : "0");
            WorkbookParams.SetParameter(
                workbook, _config.PowerPivot.ParamsTable, _config.PowerPivot.SplitParamName, splitValue);

            string? cacheFolder = slice?.Folder ?? ConfiguredCacheFolder();
            if (cacheFolder is not null)
                WorkbookParams.SetParameter(
                    workbook, _config.PowerPivot.ParamsTable, _config.PowerPivot.CachePathParamName, cacheFolder);

            reporter.Detail($"parametry podziału {parameters.Elapsed.Text()}");

            ExcelSession.ReleaseUnusedComObjects();
            if (!fromCopy || !_queriesSkippedInCopy) SkipConnectionOnlyQueries(workbook, reporter);

            List<CollapsedPivot> expanded = fromCopy
                ? OnKeptSheets(recipient, _expandedInCopy).ToList()
                : CollapsedPivots.ExpandBeforeRefresh(workbook, OnKeptSheets(recipient, _collapsedPivots), reporter);

            var stopwatch = Stopwatch.StartNew();
            refreshStarted = session.RefreshAllAndWait(workbook, _config.PowerPivot.RefreshPivotCaches, reporter).Started;

            CollapsedPivots.CollapseBack(workbook, expanded, reporter);

            var charts = Stopwatch.StartNew();
            int refreshedCharts = CachedData.RefreshChartCaches(workbook, reporter);
            reporter.Detail($"odświeżenie {stopwatch.Elapsed.Text()} (w tym {refreshedCharts} wykres(ów) {charts.Elapsed.Text()})");

            stopwatch.Restart();
            SplitExecutor.DeleteSheetsNotKept(workbook, recipient.SheetsToKeep);
            ApplyHardening(workbook, reporter);
            ExcelSession.ReleaseUnusedComObjects();
            workbook.Save();
            reporter.Detail($"czyszczenie i zapis {stopwatch.Elapsed.Text()}");

            if (_config.Verify)
            {
                stopwatch.Restart();
                ExcelSession.CloseWorkbook(workbook, save: false);
                workbook = null;
                reporter.Detail($"zamknięcie skoroszytu {stopwatch.Elapsed.Text()} - ten sam Excel sprawdzi plik");
            }
        }
        finally
        {
            ExcelSession.CloseWorkbook(workbook, save: false);
        }

        return refreshStarted;
    }

    private void SkipConnectionOnlyQueries(Excel.Workbook workbook, IProgressReporter reporter)
    {
        var stopwatch = Stopwatch.StartNew();
        List<string> skipped = Com.Or(() => ConnectionOnlyQueries.ExcludeFromRefreshAll(workbook), []);

        if (skipped.Count > 0 && Interlocked.Exchange(ref _skippedQueriesReported, 1) == 0)
        {
            reporter.Detail($"{ConnectionOnlyQueries.Describe(skipped)} ({stopwatch.Elapsed.Text()})");
        }
        else if (stopwatch.Elapsed >= TimeSpan.FromSeconds(1))
        {
            reporter.Detail($"sprawdzenie zapytań tylko z połączeniem {stopwatch.Elapsed.Text()}");
        }
    }

    private void DescribeModelInFile(string outputPath, IProgressReporter reporter)
    {
        if (Excels.WaitingForVerification is not ExcelSession session) return;

        try
        {
            List<string> counts = session.WithWorkbook(outputPath, readOnly: true, workbook =>
            {
                using var model = new ModelQuery(workbook);
                return _config.PowerPivot.Queries
                    .Select(query => (query.Name, Rows: Com.Or(() => model.CountTableRows(query.Name), -1L)))
                    .Select(table => table.Rows < 0 ? $"{table.Name} ?" : $"{table.Name} {table.Rows:N0}")
                    .ToList();
            });

            reporter.Detail("dla porównania - wiersze w modelu zapisanego pliku: " + string.Join(", ", counts) +
                            ". Jeśli to liczby tego odbiorcy, a nie całości, to model był dobry, a nieaktualny był " +
                            "tylko zapis odświeżenia zapytań w pliku");
        }
        catch (Exception exception) when (exception is not OutOfMemoryException)
        {
            reporter.Detail($"nie udało się odczytać wierszy w modelu zapisanego pliku ({exception.Message.Trim()})");
        }
    }

    private Dictionary<string, QueryFill>? CheckQueriesRefreshedInFile(string outputPath, DateTime refreshStarted, IProgressReporter reporter)
    {
        Dictionary<string, QueryFill>? fills = QueryRefreshLog.Read(outputPath);
        List<string> queries = _config.PowerPivot.Queries.Select(query => query.Name).ToList();
        if (fills is null)
        {
            reporter.Warning("w pliku nie ma zapisu odświeżenia zapytań Power Query - nie da się potwierdzić, że się " +
                             "odświeżyły; zostaje sama weryfikacja zawartości");
            return null;
        }

        reporter.Detail("wiersze po odświeżeniu: " + string.Join(", ", queries.Select(query =>
            fills.TryGetValue(query, out QueryFill? fill) && fill.Rows is long rows
                ? $"{query} {rows:N0}{ReadyAfter(fill, refreshStarted)}"
                : $"{query} ?")));

        List<QueryFill> stale = QueryRefreshLog.NotRefreshed(fills, queries, refreshStarted.ToUniversalTime());
        if (stale.Count == 0) return fills;

        string details = string.Join("; ", stale.Select(fill =>
            $"'{fill.Query}' - " + (fill.LastFilledUtc is DateTime lastFilled
                ? $"ostatnio {lastFilled.ToLocalTime():yyyy-MM-dd HH\\:mm}" + (fill.Rows is long rows ? $", {rows:N0} wierszy" : "")
                : "brak zapisu odświeżenia")));
        throw new RefreshNotConfirmedException(
            $"zapytania nie odświeżyły się przy podziale: {details}. W modelu zostały ich dane sprzed podziału, " +
            "czyli dane wszystkich odbiorców. Otwórz przygotowany skoroszyt, odśwież te zapytania i sprawdź, jaki " +
            "błąd zgłasza Power Query (np. brak dostępu do plików źródłowych albo do cache CSV) i czy są " +
            "włączone w „Odśwież wszystko”.",
            $"zapis odświeżenia zapytań w pliku jest nieaktualny ({details})");
    }

    /// <summary>Kiedy tabela była gotowa. Reszta czasu odświeżenia to obliczenia i tabele przestawne.</summary>
    private static string ReadyAfter(QueryFill fill, DateTime refreshStarted) =>
        fill.LastFilledUtc?.ToLocalTime() - refreshStarted is { Ticks: >= 0 } after ? $" (gotowe po {after.TotalSeconds:0} s)" : "";

    private void ApplyHardening(Excel.Workbook workbook, IProgressReporter reporter)
    {
        HardeningOptions hardening = _config.Hardening;

        if (hardening.RemoveSplitColumnSlicers)
        {
            int removed = CachedData.RemoveSlicersBoundToColumn(workbook, _config.SplitColumn, reporter);
            if (removed > 0) reporter.Detail($"usunięto {removed} fragmentator(ów) na '{_config.SplitColumn}'");
        }

        if (hardening.DisableRefreshOnOpen) CachedData.DisableRefreshOnOpen(workbook, reporter);

        if (hardening.StubQueries)
            PowerQuery.ReplaceAllFormulasWithError(
                workbook, "Zapytanie zostało usunięte przy podziale pliku.", reporter);

        if (hardening.DeleteQueries)
            PowerQuery.DeleteAllQueries(workbook, reporter);

        if (hardening.ProtectStructure)
        {
            if (!Com.Try(() => workbook.Protect(Structure: true, Windows: false)))
                reporter.Warning("nie udało się zablokować struktury skoroszytu");
        }
    }
}
