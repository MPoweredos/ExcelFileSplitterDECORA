using System.Threading.Tasks;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Engine;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>Dane, z których kroki kreatora układają listę plików: odbiorcy i kolumny, które ich łączą.</summary>
internal static class DraftData
{
    /// <summary>Lista z cache jest czytana od nowa, gdy cache został w międzyczasie przebudowany albo zmieniła się kolumna.</summary>
    public static async Task ReadKeysAsync(IWizardHost host, PassDraft draft)
    {
        SplitConfig config = host.State.Config;
        if (config.Mode == SplitMode.PowerPivot)
        {
            if (draft.Cached is { } known && CacheValues.IsCurrent(config, known)) return;
            draft.Cached = CacheValues.PathOf(config) is null
                ? null
                : await host.RunAsync("Czytam odbiorców z cache", (_, reporter) => CacheValues.Read(config, reporter));
            return;
        }

        // Po wczytaniu ustawień znane są tylko wartości pierwszego podziału.
        IReadOnlyList<string> columns = draft.Pass.SplitColumnNames;
        if (draft.Keys.Count > 0 || columns.Count == 0) return;
        try
        {
            draft.Keys = await host.RunAsync(
                "Czytam odbiorców z raportu", (workspace, _) => workspace.ReadSplitKeys(config.Worksheet, columns));
        }
        catch (Exception exception)
        {
            host.Log(new ProgressLine(ProgressKind.Warning, $"nie udało się odczytać odbiorców z raportu: {exception.Message.Trim()}"));
        }
    }

    public static bool CanFindGroupings(IWizardHost host, PassDraft draft) =>
        host.State.Config.Mode == SplitMode.Worksheet || draft.Cached is not null;

    /// <summary>Szuka kolumn, według których da się łączyć odbiorców. Raz dla tych samych danych.</summary>
    public static async Task FindGroupingsAsync(IWizardHost host, PassDraft draft)
    {
        if (draft.Groupings is not null || !CanFindGroupings(host, draft)) return;

        SplitConfig config = host.State.Config;
        IReadOnlyList<string> columns = draft.Pass.SplitColumnNames;
        try
        {
            draft.Groupings = await host.RunAsync(
                "Szukam kolumn, według których można łączyć odbiorców",
                (workspace, _) => config.Mode == SplitMode.Worksheet
                    ? workspace.ReadGroupings(config.Worksheet, columns)
                    : CacheValues.ReadGroupings(config));
        }
        catch (Exception exception)
        {
            host.Log(new ProgressLine(ProgressKind.Warning,
                $"nie udało się sprawdzić kolumn do plików zbiorczych: {exception.Message.Trim()}"));
        }
    }
}
