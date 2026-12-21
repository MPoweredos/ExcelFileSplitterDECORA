using System.Diagnostics;
using System.Xml;
using ExcelFileSplitter.Interop;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelFileSplitter.Core;

public sealed class RefreshNotConfirmedException(string message, string summary, bool fileWasSaved)
    : InvalidOperationException(message)
{
    public string Summary { get; } = summary;

    public bool FileWasSaved { get; } = fileWasSaved;
}

public sealed class PowerPivotSplit : IParallelSplitStrategy
{
    private readonly SplitConfig _config;
    private readonly IReadOnlyList<string> _allSplitColumnValues;
    private readonly IReadOnlyList<ModelTableInfo> _referenceTables;
    private List<CollapsedPivot> _collapsedPivots = [];

    private string? _expandedCopyPath;
    private List<CollapsedPivot> _expandedInCopy = [];
    private CacheSlicer? _slicer;
    // Excel, który utworzył plik i czeka, żeby go sprawdzić. Przy kilku plikach naraz każdy wątek ma własny.
    private readonly ThreadLocal<ExcelSession?> _sessionToVerify = new(trackAllValues: true);
    private int _skippedQueriesReported;
    private bool _queriesSkippedInCopy;

    public PowerPivotSplit(
        SplitConfig config, IReadOnlyList<SplitKey> allSplitKeys, IReadOnlyList<ModelTableInfo> referenceTables)
    {
        _config = config;
        _allSplitColumnValues = allSplitKeys.Select(key => key.Values[0]).ToList();
        _referenceTables = referenceTables;
    }

    public void PrepareOnce(IProgressReporter reporter)
    {
        string path = _config.WorkbookToProcess();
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
        if (_collapsedPivots.Count > 0) PrepareExpandedCopy(reporter);
    }

    private void PrepareCacheSlices(IProgressReporter reporter)
    {
        PowerPivotOptions options = _config.PowerPivot;
        if (!options.UseCache || !options.SliceCache || string.IsNullOrWhiteSpace(options.CacheFolder)
            || !options.Queries.Any(query => query.Cache))
            return;

        try
        {
            _slicer = new CacheSlicer(options, options.CacheFolder);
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
        string source = _config.WorkbookToProcess();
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

            session = Fresh(what, reporter);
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
            if (session is not null) Close(what, session, workbook, reporter);
            if (!ready) DeleteFile(path);
        }
    }

    public int FilesAtOnce => _config.PowerPivot.ParallelFiles;

    public void EndWorker(IProgressReporter reporter) => DiscardSessionToVerify(reporter);

    public void Dispose()
    {
        foreach (ExcelSession? pending in _sessionToVerify.Values) pending?.Dispose();
        _sessionToVerify.Dispose();

        _slicer?.Dispose();
        _slicer = null;

        if (_expandedCopyPath is not null)
        {
            DeleteFile(_expandedCopyPath);
            _expandedCopyPath = null;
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

    private static ExcelSession Fresh(string what, IProgressReporter reporter)
    {
        var session = new ExcelSession();
        reporter.Detail($"{what}start Excela {session.Startup.Text()}");
        return session;
    }

    private static void Close(string what, ExcelSession session, Excel.Workbook? workbook, IProgressReporter reporter)
    {
        var closing = Stopwatch.StartNew();
        ExcelSession.CloseWorkbook(workbook, save: false);
        session.Dispose();

        reporter.Detail($"{what}zamknięcie Excela {closing.Elapsed.Text()} ({session.DescribeShutdown()})");
        if (session.Crashed)
            reporter.Warning($"{what}Excel zakończył się awarią (kod {session.ExitCodeText()}). Jeśli w tle pojawił " +
                             "się wtedy pusty Excel, to Windows uruchomił go ponownie po tej awarii - można go zamknąć");
    }

    private void DiscardSessionToVerify(IProgressReporter reporter)
    {
        ExcelSession? pending = _sessionToVerify.Value;
        if (pending is null) return;

        _sessionToVerify.Value = null;
        Close("", pending, workbook: null, reporter);
    }

    public IVerificationResult Verify(
        string outputPath, Recipient recipient, SplitEvidence? evidence, IProgressReporter reporter)
    {
        ExcelSession? sameExcel = _sessionToVerify.Value;
        _sessionToVerify.Value = null;

        if (sameExcel is not null)
        {
            VerificationResult inSameExcel;
            try
            {
                inSameExcel = SplitVerifier.VerifyRecipientFile(
                    sameExcel, outputPath, _config, recipient, _allSplitColumnValues, _referenceTables, reporter);
            }
            finally
            {
                Close("", sameExcel, workbook: null, reporter);
            }

            if (inSameExcel.Error is null) return inSameExcel;

            reporter.Warning($"weryfikacja w Excelu, który tworzył plik, nie powiodła się ({inSameExcel.Error.Trim()}) - " +
                             "powtarzam ją na nowym Excelu");
        }

        ExcelSession session = Fresh("weryfikacja: ", reporter);
        try
        {
            return SplitVerifier.VerifyRecipientFile(
                session, outputPath, _config, recipient, _allSplitColumnValues, _referenceTables, reporter);
        }
        finally
        {
            Close("weryfikacja: ", session, workbook: null, reporter);
        }
    }

    public SplitEvidence? CreateRecipientWorkbook(Recipient recipient, string outputPath, IProgressReporter reporter)
    {
        DiscardSessionToVerify(reporter);
        _slicer?.DeleteLeftovers();

        string splitValue = CacheSlicer.SplitValueFor(recipient.Keys.Select(key => key.Values[0]));
        CacheSlice? slice = SliceCache(splitValue, reporter);
        bool fromCopy = _expandedCopyPath is not null;
        try
        {
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    DateTime refreshStarted = CreateOnce(recipient, outputPath, splitValue, slice, fromCopy, reporter);
                    CheckQueriesRefreshedInFile(outputPath, refreshStarted, reporter);
                    return null;
                }
                catch (RefreshNotConfirmedException exception) when (attempt == 1)
                {
                    reporter.Warning($"{exception.Summary} - tworzę ten plik jeszcze raz od początku, na nowym " +
                                     "Excelu; jeśli i wtedy się nie potwierdzi, plik dostanie _NIE_WYSYŁAĆ");
                    if (exception.FileWasSaved) DescribeModelInFile(outputPath, reporter);
                    DiscardSessionToVerify(reporter);
                }
                catch (ParamsTableNotFoundException exception) when (attempt == 1)
                {
                    reporter.Warning($"w otwartym pliku nie ma tabeli parametrów '{_config.PowerPivot.ParamsTable}' " +
                                     $"{exception.Opened}; {DescribeFilesAndDisk(outputPath)} - tworzę ten plik " +
                                     "jeszcze raz" + (fromCopy
                                         ? ", tym razem wprost z przygotowanego skoroszytu (tabele przestawne " +
                                           "rozwinie sam)"
                                         : "") +
                                     "; jeśli i wtedy się nie uda, plik nie powstanie");
                    fromCopy = false;
                    DiscardSessionToVerify(reporter);
                }
            }
        }
        catch
        {
            DiscardSessionToVerify(reporter);
            throw;
        }
        finally
        {
            // Excel czekający na weryfikację może jeszcze trzymać pliki wycinka - wtedy skasuje go
            // DeleteLeftovers przed następnym plikiem albo Dispose po ostatnim.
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
               $"przygotowany skoroszyt {Size(_config.WorkbookToProcess())}, wolne miejsce: {Free(outputPath)} " +
               $"na dysku plików odbiorców, {Free(Path.GetTempPath())} na dysku TEMP";
    }

    private DateTime CreateOnce(
        Recipient recipient, string outputPath, string splitValue, CacheSlice? slice, bool fromCopy,
        IProgressReporter reporter)
    {
        try
        {
            return CopyAndProcess(recipient, outputPath, splitValue, slice, fromCopy, reporter);
        }
        catch (Exception exception) when (Com.SessionIsDead(exception))
        {
            DiscardSessionToVerify(reporter);
            reporter.Warning($"Excel przestał działać w trakcie tworzenia pliku ({exception.Message.Trim()}) - " +
                             "zaczynam ten plik od nowa, na nowym Excelu");
            return CopyAndProcess(recipient, outputPath, splitValue, slice, fromCopy, reporter);
        }
    }

    private DateTime CopyAndProcess(
        Recipient recipient, string outputPath, string splitValue, CacheSlice? slice, bool fromCopy,
        IProgressReporter reporter)
    {
        fromCopy = fromCopy && _expandedCopyPath is not null;

        var copying = Stopwatch.StartNew();
        File.Copy(fromCopy ? _expandedCopyPath! : _config.WorkbookToProcess(), outputPath, overwrite: true);
        File.SetAttributes(outputPath, FileAttributes.Normal);
        reporter.Detail($"kopia skoroszytu {copying.Elapsed.Text()}");

        try
        {
            return ProcessInExcel(recipient, outputPath, splitValue, slice, fromCopy, reporter);
        }
        catch
        {
            DeleteUnprocessedCopy(outputPath, reporter);
            throw;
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

        string cacheFolder = Path.GetFullPath(_config.PowerPivot.CacheFolder);
        return cacheFolder.EndsWith(Path.DirectorySeparatorChar) ? cacheFolder : cacheFolder + Path.DirectorySeparatorChar;
    }

    private static IEnumerable<CollapsedPivot> OnKeptSheets(Recipient recipient, IEnumerable<CollapsedPivot> pivots) =>
        pivots.Where(pivot => recipient.SheetsToKeep.Contains(pivot.Table.Sheet, StringComparer.OrdinalIgnoreCase));

    private DateTime ProcessInExcel(
        Recipient recipient, string outputPath, string splitValue, CacheSlice? slice, bool fromCopy,
        IProgressReporter reporter)
    {
        ExcelSession session = Fresh("", reporter);

        Excel.Workbook? workbook = null;
        bool keepForVerification = false;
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

            refreshStarted = DateTime.Now;

            var stopwatch = Stopwatch.StartNew();
            session.RefreshAllAndWait(workbook, _config.PowerPivot.RefreshPivotCaches, reporter);

            var checking = Stopwatch.StartNew();
            var notRefreshed = ModelSchema.FindTablesNotRefreshed(
                refreshStarted, ModelSchema.ReadRefreshDates(workbook),
                _config.PowerPivot.Queries.Select(query => query.Name));
            if (notRefreshed.Count > 0)
                throw new RefreshNotConfirmedException(
                    $"nie odświeżyły się tabele: {string.Join(", ", notRefreshed)} - zostałyby w nich dane sprzed podziału. " +
                    $"Odświeżenie zaczęło się {refreshStarted:yyyy-MM-dd HH\\:mm\\:ss}. " +
                    "Sprawdź zapytania w przygotowanym skoroszycie (edytor Power Query).",
                    $"model zgłasza, że nie odświeżyły się tabele: {string.Join(", ", notRefreshed)}",
                    fileWasSaved: false);
            if (checking.Elapsed >= TimeSpan.FromSeconds(1))
                reporter.Detail($"sprawdzenie dat odświeżenia w modelu {checking.Elapsed.Text()}");

            CollapsedPivots.CollapseBack(workbook, expanded, reporter);

            int refreshedCharts = CachedData.RefreshChartCaches(workbook, reporter);
            reporter.Detail($"odświeżenie {stopwatch.Elapsed.Text()} ({refreshedCharts} wykres(ów))");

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
                keepForVerification = true;
                reporter.Detail($"zamknięcie skoroszytu {stopwatch.Elapsed.Text()} - ten sam Excel sprawdzi plik");
            }
        }
        finally
        {
            if (keepForVerification) _sessionToVerify.Value = session;
            else Close("", session, workbook, reporter);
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
        ExcelSession? session = _sessionToVerify.Value;
        if (session is null) return;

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

    private void CheckQueriesRefreshedInFile(string outputPath, DateTime refreshStarted, IProgressReporter reporter)
    {
        Dictionary<string, QueryFill>? fills = QueryRefreshLog.Read(outputPath);
        List<string> queries = _config.PowerPivot.Queries.Select(query => query.Name).ToList();
        if (fills is null)
        {
            reporter.Detail("w pliku nie ma zapisu odświeżenia zapytań Power Query - nie da się sprawdzić go w pliku");
            return;
        }

        reporter.Detail("wiersze po odświeżeniu: " + string.Join(", ", queries.Select(query =>
            fills.TryGetValue(query, out QueryFill? fill) && fill.Rows is long rows ? $"{query} {rows:N0}" : $"{query} ?")));

        List<QueryFill> stale = QueryRefreshLog.NotRefreshed(fills, queries, refreshStarted.ToUniversalTime());
        if (stale.Count == 0) return;

        string details = string.Join("; ", stale.Select(fill =>
            $"'{fill.Query}' - " + (fill.LastFilledUtc is DateTime lastFilled
                ? $"ostatnio {lastFilled.ToLocalTime():yyyy-MM-dd HH\\:mm}" + (fill.Rows is long rows ? $", {rows:N0} wierszy" : "")
                : "brak zapisu odświeżenia")));
        throw new RefreshNotConfirmedException(
            $"zapytania nie odświeżyły się przy podziale: {details}. W modelu zostały ich dane sprzed podziału, " +
            "czyli dane wszystkich odbiorców. Otwórz przygotowany skoroszyt, odśwież te zapytania i sprawdź, jaki " +
            "błąd zgłasza Power Query (np. brak dostępu do plików źródłowych albo do cache CSV) i czy są " +
            "włączone w „Odśwież wszystko”.",
            $"zapis odświeżenia zapytań w pliku jest nieaktualny ({details})",
            fileWasSaved: true);
    }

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
