using ExcelFileSplitter.Interop;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelFileSplitter.Core;

public sealed record WorkbookInfo(
    List<string> Sheets,
    List<string> VisibleSheets,
    List<ModelTableInfo> ModelTables,
    List<string> QueryNames,
    List<SplitKey> SplitKeys,
    Dictionary<string, string> SheetsWithModelTables,
    List<SheetDependency> Dependencies,
    List<string> OutdatedQueries,
    List<string> DataProblems,
    string? DataSheetName)
{
    /// <summary>
    /// Wartości, które są tylko w modelu zapisanym w raporcie, a w świeżych danych już nie. Plików dla nich nie ma,
    /// ale raport nadal je pamięta (np. w tabelach przestawnych), więc weryfikacja musi ich szukać.
    /// </summary>
    public List<SplitKey> KeysOnlyInWorkbook { get; init; } = [];

    /// <summary>Kogo lista odbiorców może nie obejmować i które wiersze nie trafią do nikogo.</summary>
    public List<string> SplitColumnWarnings { get; init; } = [];

    /// <summary>Zapisy wartości podziału, których filtr nie znajdzie, bo różnią się od częstszego zapisu tej samej wartości.</summary>
    public List<string> OtherSpellings { get; init; } = [];

    /// <summary>Podział odbiorców na pliki zbiorcze według kolumny z reguły; null = reguła go nie używa albo kolumny nie ma.</summary>
    public KeyGrouping? Grouping { get; init; }

    /// <summary>Wszystkie znane wartości - tych spoza odbiorcy weryfikacja szuka w jego pliku.</summary>
    public IReadOnlyList<SplitKey> KeysToLookFor => [.. SplitKeys, .. KeysOnlyInWorkbook];

    /// <summary>
    /// Podstawia odbiorców z cache w miejsce tych z modelu raportu. Bez cache zostaje lista z raportu i ostrzeżenie,
    /// że może być nieaktualna.
    /// </summary>
    public WorkbookInfo WithKeysFromCache(CachedSplitColumn? cached, SplitConfig config)
    {
        if (cached is null)
            return this with { SplitColumnWarnings = SplitKeys.Count > 0 ? [CacheValues.NotFresh(config)] : [] };

        List<SplitKey> fresh = cached.Keys.Select(entry => entry.Key).ToList();
        return this with
        {
            SplitKeys = fresh,
            KeysOnlyInWorkbook = SplitValueChanges.Between(SplitKeys, fresh).Gone,
            SplitColumnWarnings = cached.LeftOut(),
            OtherSpellings = cached.OtherSpellings.Select(other => other.Value).ToList(),
            Grouping = cached.Grouping,
        };
    }
}

public static class WorkbookInspector
{
    public static WorkbookInfo ReadWorkbookInfo(
        ExcelSession session, SplitConfig config, IProgressReporter reporter, bool readSplitValues = true)
    {
        return session.WithWorkbook(
            config.WorkbookToRead(reporter), readOnly: true,
            workbook => ReadOpenWorkbook(session, workbook, config, reporter, readSplitValues));
    }

    public static WorkbookInfo ReadOpenWorkbook(
        ExcelSession session, Excel.Workbook workbook, SplitConfig config, IProgressReporter reporter,
        bool readSplitValues = true)
    {
        List<SheetInfo> sheets = Interop.Sheets.List(workbook);
        List<string> queryNames = PowerQuery.ListQueryNames(workbook);
        Dictionary<string, string> sheetsWithModelTables = SheetDependencies.FindSheetsWithModelTables(workbook);
        List<SheetDependency> dependencies = SheetDependencies.FindDependencies(workbook);
        List<string> outdatedQueries = WorkbookPreparer.FindOutdatedQueries(config, PowerQuery.ReadFormulas(workbook));

        List<ModelTableInfo> modelTables;
        var splitKeys = new List<SplitKey>();
        CachedSplitColumn? cached = null;

        using (var model = new ModelQuery(workbook))
        {
            modelTables = ModelSchema.ReadTables(workbook, model, countRows: true);

            if (readSplitValues && !string.IsNullOrWhiteSpace(config.PowerPivot.SplitTable) && !string.IsNullOrWhiteSpace(config.SplitColumn))
            {
                splitKeys = ReadSplitColumnValues(model, config, reporter).Select(value => SplitKey.Of(value)).ToList();
                cached = CacheValues.Read(config, reporter);
            }
        }

        if (cached is not null)
        {
            string? changed = SplitValueChanges.Between(splitKeys, cached.Keys.Select(entry => entry.Key)).Describe();
            reporter.Detail($"odbiorcy z cache z {cached.BuiltAt:yyyy-MM-dd HH\\:mm}: {cached.Keys.Count}" +
                            (changed is null ? "" : $"; {changed}"));
        }

        var info = new WorkbookInfo(
            sheets.Select(sheet => sheet.Name).ToList(),
            sheets.Where(sheet => sheet.IsVisible).Select(sheet => sheet.Name).ToList(),
            modelTables,
            queryNames,
            splitKeys,
            sheetsWithModelTables,
            dependencies,
            outdatedQueries,
            [],
            null);
        return info.WithKeysFromCache(cached, config);
    }

    private static List<string> ReadSplitColumnValues(ModelQuery model, SplitConfig config, IProgressReporter reporter)
    {
        try
        {
            return model.ReadDistinctValues(config.PowerPivot.SplitTable, config.SplitColumn);
        }
        catch (Exception ex)
        {
            reporter.Warning($"nie udało się odczytać wartości {config.PowerPivot.SplitTable}[{config.SplitColumn}]: {ex.Message}");
            return [];
        }
    }
}
