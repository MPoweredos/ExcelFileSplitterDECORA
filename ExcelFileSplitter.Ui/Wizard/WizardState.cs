using System.IO;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

public sealed record KeyChoice(SplitKey Key, string Note, bool IsSelected);

public sealed class PassDraft
{
    public SplitPass Pass { get; init; } = new();

    private List<SplitKeyCount> _keysInReport = [];

    /// <summary>
    /// Wartości kolumny podziału. Wpisane tutaj są z raportu; gdy podział czyta z cache, ich miejsce zajmują te z cache,
    /// bo to z nich powstaną pliki.
    /// </summary>
    public List<SplitKeyCount> Keys
    {
        get => Cached?.Keys ?? _keysInReport;
        set
        {
            _keysInReport = value;
            Cached = null;
        }
    }

    private CachedSplitColumn? _cached;

    public CachedSplitColumn? Cached
    {
        get => _cached;
        set
        {
            _cached = value;
            Groupings = null;
        }
    }

    /// <summary>Kolumny, według których da się łączyć odbiorców; null = jeszcze nie sprawdzone w tych danych.</summary>
    public List<KeyGrouping>? Groupings { get; set; }

    public KeyGrouping? GroupingBy(string column) => Groupings?.FirstOrDefault(
        grouping => string.Equals(grouping.Column, column.Trim(), StringComparison.OrdinalIgnoreCase));

    /// <summary>Jakie pliki powstałyby z reguły - liczone tak samo jak przy podziale.</summary>
    public RecipientPlan Preview(SplitConfig config, FileRule rule) => Recipients.BuildPlan(
        config.ForPass(new SplitPass
        {
            Name = Pass.Name,
            SplitColumn = Pass.SplitColumn,
            SplitColumns = Pass.SplitColumns,
            FileNameTemplate = Pass.FileNameTemplate,
            OutputFolder = Pass.OutputFolder,
            Rule = rule,
        }),
        Keys.Select(entry => entry.Key).ToList(),
        GroupingBy(rule.CollectiveColumn));

    /// <summary>Jakie pliki powstałyby z obecnych ustawień tego podziału.</summary>
    public RecipientPlan Plan(SplitConfig config) => Recipients.BuildPlan(
        config.ForPass(Pass), Keys.Select(entry => entry.Key).ToList(), GroupingOfRule);

    /// <summary>Kto należy do którego pliku zbiorczego; null = reguła nie łączy albo trzeba to dopiero policzyć.</summary>
    public KeyGrouping? GroupingOfRule => Pass.Rule is not { HasCollective: true } rule
        ? null
        : GroupingBy(rule.CollectiveColumn) ?? (Cached?.Grouping is { } read
                                                && string.Equals(read.Column, rule.CollectiveColumn.Trim(), StringComparison.OrdinalIgnoreCase)
            ? read
            : null);

    public SplitValueChanges Changes =>
        SplitValueChanges.Between(_keysInReport.Select(entry => entry.Key), Keys.Select(entry => entry.Key));

    /// <summary>
    /// Wartości do zaznaczenia. Wybrane wcześniej, których nie ma już w danych, zostają na końcu listy: użytkownik ma je
    /// zobaczyć i sam odznaczyć, a nie stracić bez słowa.
    /// </summary>
    public List<KeyChoice> Choices(IEnumerable<SplitKey> selected)
    {
        List<SplitKey> chosen = selected.Distinct().ToList();
        var ticked = chosen.ToHashSet();
        var added = Changes.Added.ToHashSet();
        var known = Keys.Select(entry => entry.Key).ToHashSet();

        return Keys
            .Select(entry => new KeyChoice(
                entry.Key,
                string.Join(", ", new[] { entry.RowCountLabel, added.Contains(entry.Key) ? "nowa, nie ma jej jeszcze w raporcie" : "" }
                    .Where(note => note.Length > 0)),
                ticked.Contains(entry.Key)))
            .Concat(chosen
                .Where(key => !known.Contains(key))
                .Select(key => new KeyChoice(key, known.Count == 0 ? "" : "nie ma jej już w danych", true)))
            .ToList();
    }

    /// <summary>Zdanie o wartościach, których nie ma w żadnym pliku; null = każda ma swój plik.</summary>
    public string? DescribeUnassigned(IEnumerable<SplitKey> inFiles)
    {
        List<SplitKey> all = Keys.Select(entry => entry.Key).Distinct().ToList();
        return RecipientPlan.DescribeUnassigned(Recipients.Unassigned(all, inFiles), all.Count);
    }

    public string Label
    {
        get
        {
            string described = Pass.Describe();
            return described.Length > 0 ? described : "(nowy podział)";
        }
    }
}

public sealed class WizardState
{
    public SplitConfig Config { get; set; } = new()
    {
        Mode = SplitMode.Worksheet,
        FileNameTemplate = "Raport_{value}.xlsx",
    };

    public WorkbookOutline? Outline { get; set; }

    public DataCandidate? Data { get; set; }

    public List<PassDraft> Drafts { get; private set; } = [new PassDraft()];

    public int Current { get; set; }

    public PassDraft CurrentDraft => Drafts[Math.Clamp(Current, 0, Drafts.Count - 1)];

    public SplitPass CurrentPass => CurrentDraft.Pass;

    public bool ManyPasses => Drafts.Count > 1;

    public List<SplitKeyCount> Keys
    {
        get => CurrentDraft.Keys;
        set => CurrentDraft.Keys = value;
    }

    public int AddPass()
    {
        Drafts.Add(new PassDraft());
        Current = Drafts.Count - 1;
        EnsurePassMarkerInTemplate();
        return Current;
    }

    private void EnsurePassMarkerInTemplate()
    {
        if (Drafts.Count < 2) return;

        string template = Config.FileNameTemplate;
        if (template.Contains("{podzial}") || template.Contains("{pass}")) return;

        if (template.Contains("{value}")) Config.FileNameTemplate = template.Replace("{value}", "{podzial}_{value}");
        else if (template.Contains("{name}")) Config.FileNameTemplate = template.Replace("{name}", "{podzial}_{name}");
    }

    /// <summary>Kolumna podziału w trybie modelu. Inna kolumna ma inne wartości, więc wybór plików zaczyna się od nowa.</summary>
    public void UseSplitColumn(string table, string column)
    {
        SplitPass pass = CurrentPass;
        bool same = string.Equals(Config.PowerPivot.SplitTable, table, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(pass.SplitColumn, column, StringComparison.OrdinalIgnoreCase);

        Config.PowerPivot.SplitTable = table;
        pass.SplitColumn = column;
        pass.SplitColumns = [];

        if (!same)
        {
            pass.Values = [];
            pass.Keys = [];
            pass.Groups = [];
            pass.Rule = null;
        }

        ApplyToConfig();
    }

    public void ForgetKeys()
    {
        foreach (PassDraft draft in Drafts) draft.Keys = [];
    }

    public void KeepOnlyFirstPass()
    {
        if (Drafts.Count <= 1) return;

        Drafts = [Drafts[0]];
        Current = 0;
        ApplyToConfig();
    }

    public bool RemovePass(int index)
    {
        if (Drafts.Count <= 1 || index < 0 || index >= Drafts.Count) return false;

        Drafts.RemoveAt(index);
        Current = Math.Clamp(Current, 0, Drafts.Count - 1);
        return true;
    }

    public void ApplyToConfig()
    {
        if (Drafts.Count == 1)
        {
            SplitPass only = Drafts[0].Pass;

            Config.Passes = [];
            Config.SplitColumn = only.SplitColumn;
            Config.SplitColumns = only.SplitColumns;
            Config.Values = only.Values;
            Config.Keys = only.Keys;
            Config.Groups = only.Groups;
            Config.Rule = only.Rule;
            Config.SheetsToKeep = only.SheetsToKeep;
            return;
        }

        Config.SplitColumn = "";
        Config.SplitColumns = [];
        Config.Values = [];
        Config.Keys = [];
        Config.Groups = [];
        Config.Rule = null;

        Config.SheetsToKeep = [];
        Config.Passes = Drafts.Select(draft => draft.Pass).ToList();
    }

    private void RebuildDrafts()
    {
        var passes = Config.SplitPasses().ToList();

        if (Config.Passes.Count == 0 && passes.Count == 1)
            passes[0].SheetsToKeep = [.. Config.SheetsToKeep];

        Drafts = passes.Select(pass => new PassDraft { Pass = pass }).ToList();
        if (Drafts.Count == 0) Drafts = [new PassDraft()];
        Current = 0;
    }

    /// <summary>Pliki, które powstaną, w postaci listy do wpisania adresów. Samych plików jeszcze nie ma.</summary>
    public List<MailFile> PlannedMailFiles() => Drafts
        .SelectMany(draft =>
        {
            SplitConfig config = Config.ForPass(draft.Pass);
            return draft.Plan(Config).Files.Select(file => new MailFile(
                file.Name, config.OutputFileNameFor(file.Name), file.Keys.Count, Bytes: 0, WrittenUtc: default, Doubts: []));
        })
        .ToList();

    public string? ConfigPath { get; set; }

    public bool SkipFileReview { get; set; }

    public bool SkipReadinessCheck { get; set; }

    public void Load(SplitConfig config, string? path)
    {
        Config = config;
        ConfigPath = path;
        Outline = null;
        Data = null;
        SkipFileReview = false;
        SkipReadinessCheck = false;
        RebuildDrafts();
    }

    public List<string> SheetNames => Outline?.Sheets.Select(sheet => sheet.Name).ToList() ?? [];

    public bool OutlineMatchesSource =>
        Outline is not null &&
        Config.SourceWorkbook.Length > 0 &&
        string.Equals(Outline.Path, Path.GetFullPath(Config.SourceWorkbook), StringComparison.OrdinalIgnoreCase);

}
