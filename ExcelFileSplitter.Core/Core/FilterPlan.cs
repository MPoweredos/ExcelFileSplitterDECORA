namespace ExcelFileSplitter.Core;

/// <summary>
/// Co z każdej tabeli raportu trafia do odbiorcy. Program układa to z powiązań modelu, użytkownik sprawdza
/// i poprawia, a z wyniku powstaje sekcja Queries. Tabela, której program nie umie zawęzić, nigdy nie przechodzi
/// po cichu: jest na liście <see cref="Whole"/>, którą użytkownik musi potwierdzić.
/// </summary>
public sealed class FilterPlan
{
    private readonly ModelFacts _facts;
    private readonly string _splitTable;
    private readonly bool _fromSettings;
    private readonly string? _splitObstacle;

    /// <summary>Tabele, które według ustawień idą w całości z cache, więc filtr w ich źródle na nie nie działa.</summary>
    private readonly HashSet<string> _wholeFromCache = new(StringComparer.OrdinalIgnoreCase);

    private FilterPlan(
        ModelFacts facts, string splitTable, List<TableFilter> tables, bool fromSettings, string? splitObstacle,
        List<string> unknownQueries)
    {
        _facts = facts;
        _splitTable = splitTable;
        _fromSettings = fromSettings;
        _splitObstacle = splitObstacle;
        Tables = tables;
        UnknownQueries = unknownQueries;
    }

    public IReadOnlyList<TableFilter> Tables { get; }

    /// <summary>Zapytania z ustawień, których nie ma w raporcie.</summary>
    public IReadOnlyList<string> UnknownQueries { get; }

    public List<TableFilter> Whole => Tables.Where(table => table.GoesWhole).ToList();

    /// <summary>
    /// Kalendarze zawężone do dni, w których odbiorca ma dane. Porównania rok do roku i sumy narastające
    /// potrzebują wszystkich dni, a weryfikacja pliku takiego błędu nie wykryje, bo nie jest wyciekiem.
    /// </summary>
    public List<TableFilter> NarrowedCalendars => Tables
        .Where(table => table.Choice is { KeyQuery: not null, Column: { } column }
                        && _facts.IsKnownDate(table.Table, column)
                        && (_facts.Relations ?? []).Any(relation =>
                            ModelFacts.Same(relation.PrimaryTable, table.Name) && ModelFacts.Same(relation.PrimaryColumn, column)))
        .ToList();

    /// <param name="onlyNameInCommon">
    /// Tabele, w których kolumna o nazwie kolumny podziału ma zupełnie inne wartości (np. nazwa produktu, a nie klienta).
    /// </param>
    public static FilterPlan Propose(
        ModelFacts facts, string splitTable, string splitColumn, IReadOnlySet<string>? onlyNameInCommon = null)
    {
        Dictionary<ReportTable, Decision> decisions = Decide(facts, splitTable, splitColumn, onlyNameInCommon);

        List<TableFilter> tables = InOrder(facts, splitTable)
            .Select(table =>
            {
                bool isSplit = IsSplit(facts, splitTable, table);
                (FilterChoice choice, string reason) = decisions[table];
                return new TableFilter(table, OptionsFor(facts, table, splitColumn, isSplit, choice), choice, reason)
                {
                    IsSplitTable = isSplit,
                };
            })
            .ToList();

        return new FilterPlan(facts, splitTable, tables, fromSettings: false, SplitObstacle(facts, splitTable, splitColumn), []);
    }

    /// <summary>Filtry z zapisanych ustawień, uzupełnione o tabele, o których ustawienia nic nie mówią.</summary>
    public static FilterPlan FromSettings(
        ModelFacts facts, SplitConfig config, IReadOnlySet<string>? onlyNameInCommon = null)
    {
        string splitTable = config.PowerPivot.SplitTable, splitColumn = config.SplitColumn;
        Dictionary<ReportTable, Decision> proposals = Decide(facts, splitTable, splitColumn, onlyNameInCommon);
        List<QuerySpec> specs = config.PowerPivot.Queries;

        var tables = new List<TableFilter>();
        foreach (ReportTable table in InOrder(facts, splitTable))
        {
            bool isSplit = IsSplit(facts, splitTable, table);
            QuerySpec? spec = specs.FirstOrDefault(query => ModelFacts.Same(query.Name, table.Query));
            FilterChoice choice = spec is null ? FilterChoice.Whole : FilterChoice.From(spec);
            (FilterChoice proposed, string reason) = proposals[table];

            string why = choice == proposed ? reason
                : spec is null ? $"Nie ma jej w ustawieniach. Program proponuje: {proposed.Label}."
                : $"Tak jest w ustawieniach. Program proponuje: {proposed.Label}.";

            tables.Add(new TableFilter(table, OptionsFor(facts, table, splitColumn, isSplit, choice, proposed), choice, why)
            {
                IsSplitTable = isSplit,
            });
        }

        foreach (QuerySpec helper in specs.Where(spec =>
                     facts.Queries.ContainsKey(spec.Name.Trim()) && !facts.Tables.Any(table => ModelFacts.Same(table.Query, spec.Name))))
        {
            FilterChoice choice = FilterChoice.From(helper);
            tables.Add(new TableFilter(
                new ReportTable(helper.Name, helper.Name, [], 0) { InModel = false },
                new[] { FilterChoice.Whole, choice }.Distinct().ToList(), choice, "Tak jest w ustawieniach.")
            {
                IsHelper = true,
            });
        }

        List<string> unknown = specs
            .Where(spec => !facts.Queries.ContainsKey(spec.Name.Trim()))
            .Select(spec => spec.Name).ToList();

        var plan = new FilterPlan(
            facts, splitTable, tables, fromSettings: true, SplitObstacle(facts, splitTable, splitColumn), unknown);
        plan._wholeFromCache.UnionWith(
            specs.Where(spec => spec.Cache && string.IsNullOrWhiteSpace(spec.FilterColumn)).Select(spec => spec.Name.Trim()));
        return plan;
    }

    /// <summary>Dlaczego z tymi filtrami nie można iść dalej. Null = można.</summary>
    public string? Problem()
    {
        string? prepared = _facts.Queries.Values
            .FirstOrDefault(query => query.Code.Contains("[ExcelFileSplitter", StringComparison.Ordinal))?.Name;
        if (prepared is not null)
            return $"Zapytanie '{prepared}' ma już filtr wstawiony przez ten program, czyli to skoroszyt roboczy, a nie " +
                   "raport. Wróć do kroku „Plik i foldery” i wskaż oryginalny raport.";

        TableFilter? split = Tables.FirstOrDefault(table => table.IsSplitTable);
        if (split is null) return $"W modelu nie ma tabeli '{_splitTable}'.";
        if (split.Choice.IsWhole && !IsNarrowed(split.Table.Query))
            return _splitObstacle ?? $"Tabela '{split.Name}' musi być filtrowana - inaczej każdy dostałby dane wszystkich.";

        foreach (TableFilter table in Tables.Where(table => table.Choice.KeyQuery is not null))
        {
            string source = table.Choice.KeyQuery!;

            if (!IsNarrowed(source))
                return $"'{table.Name}' ma dostać tylko wiersze powiązane z '{source}', ale '{source}' idzie w całości, więc " +
                       "taki filtr niczego by nie odciął. Zawęź też tę drugą tabelę albo wybierz inny filtr.";

            if (DependsOn(_facts, KeySources(Tables), source, table.Table.Query!))
                return $"'{table.Name}' nie może brać kluczy z '{source}', bo '{source}' samo korzysta z '{table.Name}'. " +
                       "Power Query odmówiłby odświeżenia. Wybierz dla jednej z nich inny filtr.";
        }

        return null;
    }

    public List<QuerySpec> ToQueries(PowerPivotOptions current)
    {
        var queries = new List<QuerySpec>();
        foreach (TableFilter table in Tables)
        {
            if (table.Table.Query is not { } query) continue;

            QuerySpec? existing = current.Queries.FirstOrDefault(spec => ModelFacts.Same(spec.Name, query));
            bool cache = existing?.Cache ?? CanCache(table.Table, current);
            FilterChoice choice = table.Choice;

            if (choice.IsWhole)
            {
                // Bez filtra wpis służy tylko do czytania z cache. Do cudzych ustawień go nie dopisujemy.
                bool useful = existing is not null || (!_fromSettings && cache && table.Table.Refreshes);
                if (useful) queries.Add(new QuerySpec { Name = query, Cache = cache });
                continue;
            }

            queries.Add(new QuerySpec
            {
                Name = query,
                FilterColumn = choice.Column,
                KeyFrom = choice.KeyQuery is null ? null : new KeyFrom { Query = choice.KeyQuery, Column = choice.KeyColumn! },
                Cache = cache,
            });
        }
        return queries;
    }

    private sealed record Decision(FilterChoice Choice, string Reason);

    private static Dictionary<ReportTable, Decision> Decide(
        ModelFacts facts, string splitTable, string splitColumn, IReadOnlySet<string>? onlyNameInCommon)
    {
        var decisions = new Dictionary<ReportTable, Decision>(ReferenceEqualityComparer.Instance);
        var obstacles = new Dictionary<ReportTable, string>(ReferenceEqualityComparer.Instance);
        var narrowed = new Queue<ReportTable>();

        ReportTable? split = facts.Table(splitTable);
        if (split is not null)
        {
            string? obstacle = SplitObstacle(facts, splitTable, splitColumn);
            if (obstacle is null) Narrow(split, new FilterChoice(splitColumn), "To po niej dzielimy raport.");
            else decisions[split] = new Decision(FilterChoice.Whole, obstacle);
        }

        FollowRelations();

        // Tabele, do których powiązania nie prowadzą, ale które mają tę samą kolumnę u siebie.
        foreach (ReportTable table in facts.Tables)
        {
            if (narrowed.Count > 0) FollowRelations();
            if (decisions.ContainsKey(table) || Obstacle(table) is not null || !facts.CanFilterBy(table, splitColumn)) continue;
            if (table.InModel && onlyNameInCommon?.Contains(table.Name) == true) continue;

            Narrow(table, new FilterChoice(splitColumn), $"Ma tę samą kolumnę [{splitColumn}].");
        }
        FollowRelations();

        foreach (ReportTable table in facts.Tables)
            if (!decisions.ContainsKey(table))
                decisions[table] = new Decision(FilterChoice.Whole, WhyWhole(table));

        return decisions;

        void Narrow(ReportTable table, FilterChoice choice, string reason)
        {
            decisions[table] = new Decision(choice, reason);
            narrowed.Enqueue(table);
        }

        void FollowRelations()
        {
            while (narrowed.TryDequeue(out ReportTable? source))
            {
                foreach (ModelRelation relation in facts.Relations ?? [])
                {
                    if (!relation.IsActive || !source.InModel || !ModelFacts.Same(relation.PrimaryTable, source.Name)) continue;

                    ReportTable? table = facts.Table(relation.ForeignTable);
                    if (table is null || !table.InModel || decisions.ContainsKey(table)) continue;

                    string? obstacle = KeyObstacle(table, source, relation);
                    if (obstacle is not null)
                    {
                        obstacles.TryAdd(table, $"Łączy się z '{source.Name}', ale {obstacle}.");
                        continue;
                    }

                    Narrow(table, new FilterChoice(relation.ForeignColumn, source.Query, relation.PrimaryColumn),
                        $"Powiązana w modelu z '{source.Name}'.");
                }
            }
        }

        string? KeyObstacle(ReportTable table, ReportTable source, ModelRelation relation)
        {
            if (Obstacle(table) is { } obstacle) return obstacle;
            if (WhyNotColumn(facts, table, relation.ForeignColumn) is { } foreign) return foreign;
            if (WhyNotColumn(facts, source, relation.PrimaryColumn) is { } primary) return primary;

            var keys = decisions
                .Where(decision => decision.Value.Choice.KeyQuery is not null)
                .Select(decision => (decision.Key.Query!, decision.Value.Choice.KeyQuery!))
                .ToList();
            return DependsOn(facts, keys, source.Query!, table.Query!)
                ? $"zapytanie '{source.Query}' samo z niej korzysta, więc nie może wskazać jej wierszy"
                : null;
        }

        string WhyWhole(ReportTable table)
        {
            if (obstacles.TryGetValue(table, out string? related)) return related;
            if (facts.Relations is null && table.InModel) return "Nie udało się odczytać powiązań modelu - zdecyduj, czy ją zawęzić.";
            if (Obstacle(table) is { } obstacle) return Capitalized(obstacle) + ".";
            if (!table.InModel) return $"Tabela w arkuszu bez kolumny [{splitColumn}].";
            if (onlyNameInCommon?.Contains(table.Name) == true)
                return $"Ma kolumnę [{splitColumn}], ale z zupełnie innymi wartościami.";

            string? lookupFor = (facts.Relations ?? [])
                .Where(relation => ModelFacts.Same(relation.PrimaryTable, table.Name))
                .Select(relation => facts.Table(relation.ForeignTable))
                .FirstOrDefault(other => other is not null && decisions.TryGetValue(other, out Decision? made) && !made.Choice.IsWhole)
                ?.Name;
            if (lookupFor is not null) return $"Słownik dla '{lookupFor}', bez kolumny [{splitColumn}].";

            bool onlyInactive = (facts.Relations ?? []).Any(relation =>
                !relation.IsActive && (ModelFacts.Same(relation.ForeignTable, table.Name) || ModelFacts.Same(relation.PrimaryTable, table.Name)));
            return onlyInactive
                ? "W modelu łączy ją tylko nieaktywne powiązanie."
                : $"W modelu nie łączy się z tabelą '{splitTable}'.";
        }
    }

    private static List<FilterChoice> OptionsFor(
        ModelFacts facts, ReportTable table, string splitColumn, bool isSplit, params FilterChoice[] chosen)
    {
        var options = new List<FilterChoice>();

        if (isSplit)
        {
            if (SplitObstacle(facts, table.Name, splitColumn) is null) options.Add(new FilterChoice(splitColumn));
        }
        else
        {
            options.Add(FilterChoice.Whole);

            if (Obstacle(table) is null)
            {
                if (facts.CanFilterBy(table, splitColumn)) options.Add(new FilterChoice(splitColumn));
                if (table.InModel) options.AddRange(KeyOptions(facts, table));
                options.AddRange(facts.FilterableColumns(table).Select(column => new FilterChoice(column)));
            }
        }

        options.AddRange(chosen);
        return options.Distinct().ToList();
    }

    private static IEnumerable<FilterChoice> KeyOptions(ModelFacts facts, ReportTable table)
    {
        foreach (ModelRelation relation in (facts.Relations ?? []).OrderByDescending(relation => relation.IsActive))
        {
            (string ownColumn, string otherName, string otherColumn) =
                ModelFacts.Same(relation.ForeignTable, table.Name)
                    ? (relation.ForeignColumn, relation.PrimaryTable, relation.PrimaryColumn)
                    : ModelFacts.Same(relation.PrimaryTable, table.Name)
                        ? (relation.PrimaryColumn, relation.ForeignTable, relation.ForeignColumn)
                        : ("", "", "");
            if (ownColumn.Length == 0) continue;

            ReportTable? other = facts.Table(otherName);
            if (other is null || !other.InModel || Obstacle(other) is not null) continue;
            if (!facts.CanFilterBy(table, ownColumn) || !facts.CanFilterBy(other, otherColumn)) continue;
            if (DependsOn(facts, [], other.Query!, table.Query!)) continue;

            yield return new FilterChoice(ownColumn, other.Query, otherColumn);
        }
    }

    private static string? SplitObstacle(ModelFacts facts, string splitTable, string splitColumn)
    {
        ReportTable? table = facts.Table(splitTable);
        if (table is null) return $"W modelu nie ma tabeli '{splitTable}'.";
        if (Obstacle(table) is { } obstacle) return $"Po tabeli '{table.Name}' nie da się dzielić: {obstacle}.";
        return WhyNotColumn(facts, table, splitColumn) is { } column ? $"Po tej kolumnie nie da się dzielić: {column}." : null;
    }

    private static string? Obstacle(ReportTable table)
    {
        if (table.Query is null) return "nie pochodzi z Power Query, więc program nie ma gdzie wstawić filtra";
        if (table.InModel && !ModelFacts.Same(table.Query, table.Name))
            return $"jej zapytanie nazywa się inaczej ('{table.Query}') i program nie umiałby sprawdzić gotowego pliku - " +
                   "nadaj tabeli w modelu i zapytaniu tę samą nazwę";
        return table.Refreshes ? null
            : "jej zapytanie ma wyłączone „Odśwież wszystko”, a filtr działa dopiero przy odświeżeniu - włącz je we " +
              "właściwościach zapytania";
    }

    private static string? WhyNotColumn(ModelFacts facts, ReportTable table, string name)
    {
        ModelColumn? column = table.Columns.FirstOrDefault(known => ModelFacts.Same(known.Name, name));
        return column is null ? $"w '{table.Name}' nie ma kolumny [{name}]" : facts.WhyNotFilterable(table, column);
    }

    /// <summary>Czy zapytanie oddaje już tylko dane odbiorcy: samo ma filtr albo czyta z takiego, które go ma.</summary>
    private bool IsNarrowed(string? query)
    {
        if (query is null) return false;
        if (Tables.Any(table => !table.Choice.IsWhole && ModelFacts.Same(table.Table.Query, query))) return true;

        return _fromSettings && !_wholeFromCache.Contains(query)
               && Tables.Any(table => !table.Choice.IsWhole && table.Table.Query is not null
                                      && DependsOn(_facts, [], query, table.Table.Query));
    }

    private static List<(string From, string To)> KeySources(IEnumerable<TableFilter> tables) => tables
        .Where(table => table.Choice.KeyQuery is not null && table.Table.Query is not null)
        .Select(table => (table.Table.Query!, table.Choice.KeyQuery!))
        .ToList();

    /// <summary>Czy zapytanie korzysta z drugiego: wprost, przez inne albo przez klucze z filtrów.</summary>
    private static bool DependsOn(ModelFacts facts, IReadOnlyList<(string From, string To)> keys, string query, string other)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var waiting = new Stack<string>([query]);

        while (waiting.TryPop(out string? current))
        {
            if (!seen.Add(current)) continue;

            IEnumerable<string> next = keys.Where(key => ModelFacts.Same(key.From, current)).Select(key => key.To);
            if (facts.Queries.TryGetValue(current, out ReportQuery? source))
                next = next.Concat(QueryReferences.Find(source.Code, facts.Queries.Keys));

            foreach (string used in next)
            {
                if (ModelFacts.Same(used, other)) return true;
                waiting.Push(used);
            }
        }
        return false;
    }

    /// <summary>Do cache trafiają tylko tabele modelu, a zapytanie szuka tam pliku o swojej nazwie.</summary>
    private static bool CanCache(ReportTable table, PowerPivotOptions options) =>
        table.InModel
        && ModelFacts.Same(table.Query, table.Name)
        && table.Name.IndexOfAny(['<', '>', ':', '"', '/', '\\', '|', '?', '*']) < 0
        && (options.CacheTables.Count == 0 || options.CacheTables.Contains(table.Name, StringComparer.OrdinalIgnoreCase));

    private static bool IsSplit(ModelFacts facts, string splitTable, ReportTable table) =>
        ReferenceEquals(facts.Table(splitTable), table);

    private static IEnumerable<ReportTable> InOrder(ModelFacts facts, string splitTable) =>
        facts.Tables.OrderByDescending(table => IsSplit(facts, splitTable, table));

    private static string Capitalized(string text) => char.ToUpper(text[0]) + text[1..];
}
