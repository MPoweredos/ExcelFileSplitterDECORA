using ExcelFileSplitter.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelFileSplitter.Interop;

/// <summary>Czyta z raportu to, z czego układa się filtry: tabele, ich zapytania i powiązania w modelu.</summary>
public static class ModelFactsReader
{
    public static ModelFacts Read(Excel.Workbook workbook, string path, IProgressReporter reporter)
    {
        List<ModelTableInfo> modelTables;
        using (var model = new ModelQuery(workbook))
            modelTables = ModelSchema.ReadTables(workbook, model, countRows: true);

        Dictionary<string, string?> formulas = PowerQuery.ReadFormulas(workbook);
        Dictionary<string, QueryOutput> outputs = ReadOutputs(path, reporter);

        List<ReportTable> tables = ReadModelTables(workbook, modelTables, formulas.Keys, outputs);
        tables.AddRange(ReadSheetTables(workbook, formulas.Keys, tables));

        var facts = new ModelFacts(
            tables,
            ReadRelations(workbook, reporter),
            formulas.ToDictionary(
                formula => formula.Key,
                formula => new ReportQuery(
                    formula.Key, formula.Value ?? "",
                    outputs.GetValueOrDefault(formula.Key)?.Columns, outputs.GetValueOrDefault(formula.Key)?.NotText,
                    outputs.GetValueOrDefault(formula.Key)?.Dates),
                StringComparer.OrdinalIgnoreCase));

        Describe(facts, reporter);
        return facts;
    }

    /// <summary>
    /// Zapytanie po nazwie połączenia. Excel nazywa je po swojemu w każdym języku („Query - Klienci”,
    /// „Zapytanie — Klienci”), ale nazwa zapytania zawsze stoi na końcu.
    /// </summary>
    internal static string? QueryOfConnection(string connection, IEnumerable<string> queries) => queries
        .Where(query => connection.Length > query.Length
            ? connection.EndsWith(" " + query, StringComparison.OrdinalIgnoreCase)
            : string.Equals(connection, query, StringComparison.OrdinalIgnoreCase))
        .MaxBy(query => query.Length);

    private static Dictionary<string, QueryOutput> ReadOutputs(string path, IProgressReporter reporter)
    {
        try
        {
            return QueryOutput.Read(path) ?? new Dictionary<string, QueryOutput>(StringComparer.OrdinalIgnoreCase);
        }
        catch (Exception exception) when (exception is not OutOfMemoryException)
        {
            // To tylko dodatkowa wiedza o kolumnach zapytań - bez niej filtry i tak da się ułożyć.
            reporter.Detail($"nie udało się odczytać z pliku kolumn zapytań ({exception.Message.Trim()})");
            return new Dictionary<string, QueryOutput>(StringComparer.OrdinalIgnoreCase);
        }
    }

    private static List<ReportTable> ReadModelTables(
        Excel.Workbook workbook, List<ModelTableInfo> modelTables, ICollection<string> queries,
        Dictionary<string, QueryOutput> outputs)
    {
        var tables = new List<ReportTable>();
        foreach (Excel.ModelTable modelTable in workbook.Model.ModelTables)
        {
            string name = modelTable.Name;
            ModelTableInfo? info = modelTables.FirstOrDefault(table => ModelFacts.Same(table.Name, name));
            if (info is null) continue;

            Excel.WorkbookConnection? connection = Com.Or<Excel.WorkbookConnection?>(() => modelTable.SourceWorkbookConnection, null);
            string? connectionName = connection is null ? null : Com.Or<string?>(() => connection.Name, null);

            List<string> loaded = queries.Where(known => outputs.GetValueOrDefault(known)?.LoadedToModel != false).ToList();
            string? query = connectionName is null ? null : QueryOfConnection(connectionName, loaded);
            query ??= loaded.FirstOrDefault(known => ModelFacts.Same(known, name));

            tables.Add(new ReportTable(name, query, info.Columns, info.RowCount)
            {
                Refreshes = connection is null || Com.Or(() => connection.RefreshWithRefreshAll, true),
            });
        }
        return tables;
    }

    private static List<ReportTable> ReadSheetTables(
        Excel.Workbook workbook, ICollection<string> queries, List<ReportTable> modelTables)
    {
        var tables = new List<ReportTable>();
        foreach (Excel.Worksheet sheet in workbook.Worksheets)
        {
            foreach (Excel.ListObject table in sheet.ListObjects)
            {
                // Zwykła tabela ani tabela czytająca z modelu nie ma zapytania - pytanie o nie skończyłoby się błędem.
                if (Com.Or(() => table.SourceType, Excel.XlListObjectSourceType.xlSrcRange)
                    is not (Excel.XlListObjectSourceType.xlSrcQuery or Excel.XlListObjectSourceType.xlSrcExternal))
                    continue;

                Excel.WorkbookConnection? connection =
                    Com.Or<Excel.WorkbookConnection?>(() => table.QueryTable.WorkbookConnection, null);
                string? connectionName = connection is null ? null : Com.Or<string?>(() => connection.Name, null);
                string? query = connectionName is null ? null : QueryOfConnection(connectionName, queries);

                // Zapytanie wczytane i do modelu, i do arkusza ma jeden filtr dla obu miejsc.
                if (query is null || modelTables.Any(known => ModelFacts.Same(known.Query, query))) continue;

                tables.Add(new ReportTable(table.Name, query, ColumnsOf(table), Com.Or(() => (long)table.ListRows.Count, 0L))
                {
                    InModel = false,
                    Sheet = sheet.Name,
                    Refreshes = Com.Or(() => connection!.RefreshWithRefreshAll, true),
                });
            }
        }
        return tables;
    }

    private static List<ModelColumn> ColumnsOf(Excel.ListObject table)
    {
        var columns = new List<ModelColumn>();
        Com.Try(() =>
        {
            foreach (Excel.ListColumn column in table.ListColumns) columns.Add(new ModelColumn(column.Name, 0, false));
        });
        return columns;
    }

    private static List<ModelRelation>? ReadRelations(Excel.Workbook workbook, IProgressReporter reporter)
    {
        // Połowa powiązań byłaby gorsza niż żadne: brakująca tabela wyglądałaby na niepowiązaną.
        var relations = new List<ModelRelation>();
        bool read = Com.Try(() =>
        {
            foreach (Excel.ModelRelationship relation in workbook.Model.ModelRelationships)
                relations.Add(new ModelRelation(
                    relation.ForeignKeyTable.Name, relation.ForeignKeyColumn.Name,
                    relation.PrimaryKeyTable.Name, relation.PrimaryKeyColumn.Name,
                    Com.Or(() => relation.Active, true)));
        });

        if (read) return relations;

        reporter.Warning("nie udało się odczytać powiązań między tabelami modelu - filtry tabel powiązanych trzeba wybrać ręcznie");
        return null;
    }

    private static void Describe(ModelFacts facts, IProgressReporter reporter)
    {
        foreach (ReportTable table in facts.Tables)
            reporter.Detail($"tabela '{table.Name}' ({(table.InModel ? "model" : $"arkusz {table.Sheet}")}, " +
                            $"{table.Rows.Rows()}) z zapytania {(table.Query is null ? "- brak" : $"'{table.Query}'")}");

        if (facts.Relations is null) return;
        if (facts.Relations.Count == 0) reporter.Detail("model nie ma powiązań między tabelami");
        foreach (ModelRelation relation in facts.Relations)
            reporter.Detail($"powiązanie: {relation.ForeignTable}[{relation.ForeignColumn}] -> " +
                            $"{relation.PrimaryTable}[{relation.PrimaryColumn}]{(relation.IsActive ? "" : " (nieaktywne)")}");
    }
}
