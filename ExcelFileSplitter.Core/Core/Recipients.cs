namespace ExcelFileSplitter.Core;

public enum FileKind { Value, Collective, Everything }

public sealed record Recipient(string Name, IReadOnlyList<SplitKey> Keys, IReadOnlyList<string> SheetsToKeep)
{
    /// <summary>Skąd plik się wziął, gdy powstaje z reguły.</summary>
    public FileKind Kind { get; init; } = FileKind.Value;

    public bool IsGroup => Keys.Count != 1 || !string.Equals(Keys[0].Display, Name, StringComparison.Ordinal);

    public IEnumerable<string> KeyLabels => Keys.Select(key => key.Display);
}

public sealed record RecipientPlan(List<Recipient> Files, List<string> Problems, List<string> Warnings)
{
    /// <summary>Wartości, które są w danych, ale nie ma ich w żadnym pliku.</summary>
    public List<SplitKey> Unassigned { get; init; } = [];

    /// <summary>Kogo w plikach zbiorczych nie ma albo jest nie tam, gdzie można by go szukać.</summary>
    public List<string> CollectiveNotes { get; init; } = [];

    /// <summary>Jakie pliki powstaną z reguły; null = żadne.</summary>
    public string? DescribeRuleFiles()
    {
        if (Files.Count == 0) return null;

        var parts = new List<string>();
        int single = Files.Count(file => file.Kind == FileKind.Value);
        if (single > 0) parts.Add($"osobne: {single}");

        List<string> collective = Files.Where(file => file.Kind == FileKind.Collective).Select(Label).ToList();
        if (collective.Count > 0) parts.Add($"zbiorcze: {collective.Count} - {string.Join(", ", collective)}");

        parts.AddRange(Files.Where(file => file.Kind == FileKind.Everything).Select(file => $"ze wszystkim: {Label(file)}"));
        return $"plików będzie {Files.Count} ({string.Join("; ", parts)})";

        static string Label(Recipient file) => $"{file.Name} (wartości: {file.Keys.Count})";
    }

    /// <summary>Zdanie o wartościach poza plikami; null = każda ma swój plik.</summary>
    public static string? DescribeUnassigned(IReadOnlyCollection<SplitKey> unassigned, int all) =>
        unassigned.Count == 0
            ? null
            : $"tych wartości nie ma w żadnym pliku ({unassigned.Count} z {all}): {SplitValueChanges.Names(unassigned)}";
}

public static class Recipients
{
    /// <param name="grouping">Kto należy do którego pliku zbiorczego - potrzebne, gdy reguła łączy według kolumny.</param>
    public static RecipientPlan BuildPlan(
        SplitConfig config, IReadOnlyList<SplitKey> keysInData, KeyGrouping? grouping = null)
    {
        var plan = new RecipientPlan([], [], []);
        Dictionary<SplitKey, SplitKey> spelling = SpellingFromData(keysInData);

        if (config.Rule is not null) AddRuleFiles(config, config.Rule, keysInData, grouping, plan);
        else if (config.Groups.Count > 0) AddGroupFiles(config, spelling, plan);
        else AddKeyFiles(config, keysInData, spelling, plan);

        ReportValuesWithNewLine(plan);
        ReportCollidingFileNames(config, plan);

        plan.Unassigned.AddRange(Unassigned(keysInData, plan.Files.SelectMany(file => file.Keys)));
        return plan;
    }

    public static List<SplitKey> Unassigned(IEnumerable<SplitKey> keysInData, IEnumerable<SplitKey> keysInFiles) =>
        keysInData.Distinct().Except(keysInFiles).ToList();

    private static Dictionary<SplitKey, SplitKey> SpellingFromData(IReadOnlyList<SplitKey> keysInData)
    {
        var spelling = new Dictionary<SplitKey, SplitKey>();
        foreach (SplitKey key in keysInData) spelling.TryAdd(key, key);
        return spelling;
    }

    private static void AddRuleFiles(
        SplitConfig config, FileRule rule, IReadOnlyList<SplitKey> keysInData, KeyGrouping? grouping, RecipientPlan plan)
    {
        List<SplitKey> all = keysInData.Distinct().ToList();
        HashSet<SplitKey> skipped = rule.SkippedKeys().ToHashSet();
        List<SplitKey> kept = all.Where(key => !skipped.Contains(key)).ToList();
        List<string> sheets = MergeSheets(config.SheetsToKeep, []);

        List<SplitKey> skippedNotInData = skipped.Except(all).ToList();
        if (all.Count > 0 && skippedNotInData.Count > 0)
            plan.Warnings.Add($"wartości pomijanych w regule nie ma w danych: {SplitValueChanges.Names(skippedNotInData)}. " +
                              "Jeśli zmieniła się ich nazwa, popraw regułę, bo pod nową nazwą trafią do plików");

        if (kept.Count == 0)
        {
            if (all.Count > 0) plan.Problems.Add("reguła pomija wszystkie wartości z danych - nie powstałby żaden plik");
            return;
        }

        if (rule.PerValue) plan.Files.AddRange(kept.Select(key => new Recipient(key.Display, [key], sheets)));

        if (rule.HasCollective)
        {
            if (grouping is null)
                plan.Problems.Add($"nie da się ustalić plików zbiorczych według kolumny '{rule.CollectiveColumn}' - nie ma jej w " +
                                  "danych, z których powstaje lista odbiorców");
            else
                AddCollectiveFiles(rule, kept, grouping, sheets, plan);
        }

        if (rule.HasEverything)
            plan.Files.Add(new Recipient(rule.EverythingName.Trim(), kept, sheets) { Kind = FileKind.Everything });
    }

    private static void AddCollectiveFiles(
        FileRule rule, List<SplitKey> kept, KeyGrouping source, List<string> sheets, RecipientPlan plan)
    {
        if (JoinProblem(rule, source) is { } problem)
        {
            plan.Problems.Add(problem);
            return;
        }

        List<string> inData = source.AllValues().Select(entry => entry.Value).ToList();
        List<string> notInData = rule.Join.SelectMany(joined => joined.Values)
            .Where(value => !inData.Any(known => JoinedValues.Same(known, value))).ToList();
        if (notInData.Count > 0)
            plan.Warnings.Add($"w kolumnie '{source.Column}' nie ma już wartości, które reguła łączy w jeden plik: " +
                              $"{string.Join(", ", notInData)}. Jeśli zmieniła się ich nazwa, popraw regułę, bo pod nową nazwą dostaną osobny plik");

        KeyGrouping grouping = source.With(rule.Join);
        plan.Files.AddRange(kept
            .Where(key => grouping.MainValueOf(key) is not null)
            .GroupBy(key => grouping.MainValueOf(key)!, StringComparer.OrdinalIgnoreCase)
            .OrderBy(group => group.Key, StringComparer.CurrentCultureIgnoreCase)
            .Select(group => new Recipient(rule.CollectiveNameFor(group.Key), group.ToList(), sheets) { Kind = FileKind.Collective }));

        List<SplitKey> without = kept.Where(key => grouping.MainValueOf(key) is null).ToList();
        if (without.Count > 0)
            plan.CollectiveNotes.Add($"kolumna '{grouping.Column}' jest pusta dla: {SplitValueChanges.Names(without)} - " +
                                     "nie ma ich w żadnym pliku zbiorczym");

        const int shown = 8;
        List<SplitKey> inMany = kept.Where(key => grouping.SharesOf(key).Count > 1).ToList();
        if (inMany.Count > 0)
            plan.CollectiveNotes.Add(
                $"kolumna '{grouping.Column}' ma kilka wartości dla: " +
                string.Join("; ", inMany.Take(shown).Select(key =>
                    $"{key.Display} ({string.Join(", ", grouping.SharesOf(key).Select(share => $"{share.Value}: {share.Rows.Rows()}"))})")) +
                (inMany.Count > shown ? $" i {inMany.Count - shown} inn." : "") +
                ". Wszystkie ich dane są tylko w tym pliku zbiorczym, w którym mają najwięcej wierszy");
    }

    /// <summary>
    /// Nazwa połączenia taka sama jak inna wartość z danych dołożyłaby tę wartość do pliku, choć nikt jej tam nie
    /// wskazał. Wtedy nie powstaje żaden plik zbiorczy.
    /// </summary>
    private static string? JoinProblem(FileRule rule, KeyGrouping grouping)
    {
        if (rule.JoinProblem() is { } problem) return $"reguła {problem}";

        foreach (JoinedValues joined in rule.Join)
            if (!joined.Includes(joined.Name) && grouping.AllValues().Any(entry => JoinedValues.Same(entry.Value, joined.Name)))
                return $"połączone wartości ({string.Join(", ", joined.Values)}) mają się nazywać '{joined.Name}', a to nazwa innej " +
                       $"wartości z kolumny '{grouping.Column}'. Zmień nazwę albo dołącz do nich także tę wartość";
        return null;
    }

    private static void AddGroupFiles(SplitConfig config, Dictionary<SplitKey, SplitKey> spelling, RecipientPlan plan)
    {
        foreach (RecipientGroup group in config.Groups)
        {
            if (string.IsNullOrWhiteSpace(group.Name))
            {
                plan.Problems.Add("grupa bez nazwy (Name) - nazwa trafia do nazwy pliku");
                continue;
            }

            List<SplitKey> requested = group.RequestedKeys();
            if (requested.Count == 0)
            {
                plan.Problems.Add($"grupa '{group.Name}' nie ma żadnych wartości (Values albo Keys)");
                continue;
            }

            plan.Files.Add(Resolve(
                group.Name.Trim(), requested, MergeSheets(config.SheetsToKeep, group.SheetsToKeep), spelling, plan));
        }

        ReportKeysInManyFiles(plan);
    }

    public static List<string> MergeSheets(IReadOnlyList<string> baseSheets, IReadOnlyList<string> extraSheets)
    {
        var merged = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string sheet in baseSheets.Concat(extraSheets))
        {
            string trimmed = sheet.Trim();
            if (trimmed.Length > 0 && seen.Add(trimmed)) merged.Add(trimmed);
        }
        return merged;
    }

    private static void AddKeyFiles(
        SplitConfig config, IReadOnlyList<SplitKey> keysInData, Dictionary<SplitKey, SplitKey> spelling, RecipientPlan plan)
    {
        List<SplitKey> requested = config.RequestedKeys();
        IReadOnlyList<SplitKey> keys = requested.Count > 0 ? requested : keysInData;

        List<string> sheets = MergeSheets(config.SheetsToKeep, []);
        var alreadyAdded = new HashSet<SplitKey>();

        foreach (SplitKey key in keys)
        {
            if (!alreadyAdded.Add(key)) continue;

            Recipient recipient = Resolve(key.Display, [key], sheets, spelling, plan);
            plan.Files.Add(recipient with { Name = recipient.Keys[0].Display });
        }
    }

    private static Recipient Resolve(
        string name, IEnumerable<SplitKey> requestedKeys, IReadOnlyList<string> sheetsToKeep,
        Dictionary<SplitKey, SplitKey> spelling, RecipientPlan plan)
    {
        var resolved = new List<SplitKey>();
        var notInData = new List<string>();

        foreach (SplitKey requested in requestedKeys)
        {
            if (spelling.TryGetValue(requested, out SplitKey? fromData))
            {
                if (!resolved.Contains(fromData)) resolved.Add(fromData);
            }
            else
            {
                notInData.Add(requested.Display);
                if (!resolved.Contains(requested)) resolved.Add(requested);
            }
        }

        if (notInData.Count == resolved.Count)
            plan.Problems.Add($"'{name}': żadna z wartości nie występuje w danych ({string.Join(", ", notInData)}) - plik byłby pusty");
        else if (notInData.Count > 0)
            plan.Warnings.Add($"'{name}': tych wartości nie ma w danych, plik powstanie bez nich: {string.Join(", ", notInData)}");

        return new Recipient(name, resolved, sheetsToKeep);
    }

    private static void ReportKeysInManyFiles(RecipientPlan plan)
    {
        var shared = plan.Files
            .SelectMany(recipient => recipient.Keys.Select(key => (Key: key, recipient.Name)))
            .GroupBy(entry => entry.Key)
            .Where(entries => entries.Count() > 1);

        foreach (var entries in shared)
            plan.Warnings.Add($"'{entries.Key.Display}' trafi do kilku plików: {string.Join(", ", entries.Select(entry => entry.Name))}");
    }

    private static void ReportValuesWithNewLine(RecipientPlan plan)
    {
        foreach (Recipient recipient in plan.Files)
            foreach (SplitKey key in recipient.Keys)
                foreach (string value in key.Values)
                    if (value.Contains('\n') || value.Contains('\r'))
                        plan.Problems.Add($"wartość '{value}' zawiera znak nowej linii - nie da się jej przekazać do filtra");
    }

    private static void ReportCollidingFileNames(SplitConfig config, RecipientPlan plan)
    {
        if (string.IsNullOrWhiteSpace(config.OutputFolder)) return;

        var collisions = plan.Files
            .GroupBy(recipient => config.OutputPathFor(recipient.Name), StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Count() > 1);

        foreach (var collision in collisions)
            plan.Problems.Add($"kilku odbiorców dostałoby ten sam plik {Path.GetFileName(collision.Key)}: " +
                              string.Join(", ", collision.Select(recipient => recipient.Name)));

        ReportFilesOverwritingInput(config, plan);
    }

    private static void ReportFilesOverwritingInput(SplitConfig config, RecipientPlan plan)
    {
        foreach ((string path, string what) in InputWorkbooks(config))
        {
            List<string> clashing = plan.Files
                .Where(recipient => string.Equals(
                    config.OutputPathFor(recipient.Name), path, StringComparison.OrdinalIgnoreCase))
                .Select(recipient => recipient.Name)
                .ToList();

            if (clashing.Count == 0) continue;

            plan.Problems.Add(
                $"plik odbiorcy {string.Join(", ", clashing)} nadpisałby {what} ({path}) - " +
                "zmień OutputFolder albo FileNameTemplate, żeby pliki odbiorców powstawały gdzie indziej");
        }
    }

    private static IEnumerable<(string Path, string What)> InputWorkbooks(SplitConfig config)
    {
        string? source = FullPathOrNull(() => config.SourceWorkbook);
        if (source is not null) yield return (source, "skoroszyt źródłowy");

        if (config.Mode == SplitMode.Worksheet) yield break;

        string? prepared = FullPathOrNull(config.PreparedWorkbookPath);
        if (prepared is not null) yield return (prepared, "skoroszyt przygotowany przez `prepare`");
    }

    private static string? FullPathOrNull(Func<string> path)
    {
        try
        {
            string value = path();
            return string.IsNullOrWhiteSpace(value) ? null : Path.GetFullPath(value);
        }
        catch (Exception exception) when (exception is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return null;
        }
    }
}
