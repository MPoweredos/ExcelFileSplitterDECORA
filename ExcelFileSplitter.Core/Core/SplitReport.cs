using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelFileSplitter.Core;

/// <summary>Jeden plik w raporcie z podziału.</summary>
public sealed record ReportedFile(
    string File, string Recipient, List<string> Values, bool Ok, long? Rows, long? Bytes, double Seconds, string Result,
    List<string> Doubts);

/// <summary>Dane raportu z podziału. Leżą też w samym raporcie, żeby następny mógł pokazać, co się zmieniło.</summary>
/// <param name="Complete">Czy powstały wszystkie pliki z planu. Tylko z takim raportem da się porównać następny.</param>
public sealed record ReportedRun(
    string Report, string SplitBy, DateTime MadeAt, DateTime? DataFrom, bool Complete, List<ReportedFile> Files);

/// <summary>
/// Strona HTML z podsumowaniem podziału: kto co dostał, ile wierszy, co zgłosiła kontrola, co się zmieniło od
/// poprzedniego razu i cały log. Wymienia wszystkich odbiorców, więc leży w podfolderze, którego nazwa każe go nie wysyłać.
/// </summary>
public static partial class SplitReport
{
    public const string FolderName = "Raporty_NIE_WYSYŁAĆ";

    private const string FilePrefix = "Podział ";

    public static ReportedRun Describe(
        SplitConfig config, IReadOnlyList<PassRun> runs, IReadOnlyList<SplitOutcome> outcomes, DateTime now)
    {
        List<ReportedFile> files = outcomes.Select(outcome => new ReportedFile(
            outcome.Path.Length > 0 ? Path.GetFileName(outcome.Path) : "(nie powstał)",
            outcome.Recipient.Name,
            outcome.Recipient.KeyLabels.ToList(),
            outcome.Ok,
            outcome.Verification?.RowCount,
            SizeOf(outcome.Path),
            outcome.Duration.TotalSeconds,
            outcome.Error ?? outcome.Verification?.Summary() ?? "bez weryfikacji",
            [.. outcome.Doubts])).ToList();

        return new ReportedRun(
            Path.GetFileName(config.SourceWorkbook), new SavedSettings("", now, config).SplitBy, now,
            CacheValues.PathOf(config) is { } cache ? File.GetLastWriteTime(cache) : null,
            outcomes.Count == SplitRun.FileCount(runs), files);
    }

    /// <summary>Zapisuje raport i zwraca jego ścieżkę.</summary>
    public static string Save(
        SplitConfig config, IReadOnlyList<PassRun> runs, IReadOnlyList<SplitOutcome> outcomes, IReadOnlyList<RecordedLine> log,
        DateTime now)
    {
        string folder = Path.Combine(Path.GetFullPath(runs[0].Config.OutputFolder), FolderName);
        Directory.CreateDirectory(folder);

        ReportedRun run = Describe(config, runs, outcomes, now);
        string html = Html(run, FindPrevious(folder, run), SplitRun.LeftOut(runs), log);

        string name = $"{FilePrefix}{SplitConfig.SafeFileNamePart(Path.GetFileNameWithoutExtension(config.SourceWorkbook))} {now:yyyy-MM-dd HH-mm-ss}.html";
        string path = Path.Combine(folder, name);
        File.WriteAllText(path, html, new UTF8Encoding(true));
        return path;
    }

    /// <summary>Raport jest dodatkiem, więc kłopot z jego zapisem kończy się wpisem w logu.</summary>
    public static string? TrySave(
        SplitConfig config, IReadOnlyList<PassRun> runs, IReadOnlyList<SplitOutcome> outcomes, RecordingReporter reporter)
    {
        try
        {
            string path = Save(config, runs, outcomes, reporter.Lines, DateTime.Now);
            reporter.Detail($"raport z podziału: {path}");
            return path;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            reporter.Warning($"nie udało się zapisać raportu z podziału: {exception.Message.Trim()}");
            return null;
        }
    }

    /// <summary>Ostatni pełny podział tego samego raportu po tej samej kolumnie.</summary>
    internal static ReportedRun? FindPrevious(string folder, ReportedRun now) =>
        Directory.EnumerateFiles(folder, FilePrefix + "*.html")
            .OrderByDescending(path => File.GetLastWriteTimeUtc(path))
            .Select(ReadBack)
            .FirstOrDefault(run => run is { Complete: true } && run.MadeAt < now.MadeAt
                                   && string.Equals(run.Report, now.Report, StringComparison.OrdinalIgnoreCase)
                                   && string.Equals(run.SplitBy, now.SplitBy, StringComparison.OrdinalIgnoreCase));

    internal static ReportedRun? ReadBack(string path)
    {
        try
        {
            Match data = EmbeddedData().Match(File.ReadAllText(path));
            return data.Success ? JsonSerializer.Deserialize<ReportedRun>(data.Groups[1].Value) : null;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or JsonException)
        {
            return null;
        }
    }

    [GeneratedRegex("<script type=\"application/json\" id=\"dane\">(.*?)</script>", RegexOptions.Singleline)]
    private static partial Regex EmbeddedData();

    /// <summary>Co się zmieniło od poprzedniego podziału. Pusto = nic albo nie ma z czym porównać.</summary>
    internal static List<string> Changes(ReportedRun now, ReportedRun? before)
    {
        if (before is null) return [];

        var changes = new List<string>();
        Dictionary<string, ReportedFile> earlier = ByRecipient(before), current = ByRecipient(now);

        List<string> added = current.Keys.Where(name => !earlier.ContainsKey(name)).ToList();
        if (added.Count > 0) changes.Add($"Nowe pliki ({added.Count}): {string.Join(", ", added)}");

        List<string> gone = earlier.Keys.Where(name => !current.ContainsKey(name)).ToList();
        if (gone.Count > 0 && now.Complete) changes.Add($"Nie ma już plików ({gone.Count}): {string.Join(", ", gone)}");

        List<string> smaller = current
            .Where(entry => entry.Value.Rows is long rows && earlier.GetValueOrDefault(entry.Key)?.Rows is long old && rows < old)
            .Select(entry => $"{entry.Key} (było {earlier[entry.Key].Rows:N0}, jest {entry.Value.Rows:N0})")
            .ToList();
        if (smaller.Count > 0) changes.Add($"Mniej wierszy niż poprzednio ({smaller.Count}): {string.Join(", ", smaller)}");

        return changes;

        static Dictionary<string, ReportedFile> ByRecipient(ReportedRun run) => run.Files
            .DistinctBy(file => file.Recipient, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(file => file.Recipient, StringComparer.OrdinalIgnoreCase);
    }

    internal static string Html(
        ReportedRun run, ReportedRun? before, IReadOnlyList<string> leftOut, IReadOnlyList<RecordedLine> log)
    {
        int rejected = run.Files.Count(file => !file.Ok), doubtful = run.Files.Count(file => file.Ok && file.Doubts.Count > 0);
        var earlier = (before?.Files ?? []).DistinctBy(file => file.Recipient, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(file => file.Recipient, file => file.Rows, StringComparer.OrdinalIgnoreCase);

        var html = new StringBuilder();
        html.Append("""
            <!DOCTYPE html>
            <html lang="pl">
            <head>
            <meta charset="utf-8">
            <meta name="viewport" content="width=device-width, initial-scale=1">
            <title>Raport z podziału</title>
            <style>
            body { font: 14px/1.5 "Segoe UI", Arial, sans-serif; color: #222; margin: 32px auto; max-width: 1200px; padding: 0 20px; }
            h1 { font-size: 22px; margin: 0 0 4px; }
            h2 { font-size: 16px; margin: 28px 0 8px; }
            .opis { color: #555; margin: 0 0 16px; }
            .uwaga { background: #FFF4E0; border: 1px solid #E8C98A; padding: 10px 14px; margin: 0 0 16px; }
            .tabela { overflow-x: auto; }
            table { border-collapse: collapse; width: 100%; }
            th, td { text-align: left; vertical-align: top; padding: 6px 10px; border-bottom: 1px solid #DDD; }
            th { border-bottom: 2px solid #999; }
            .liczba { text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }
            .zle { color: #B00020; font-weight: 600; }
            .watpliwe { color: #8A5300; font-weight: 600; }
            .dobre { color: #1B6E2C; }
            pre { background: #F7F7F7; border: 1px solid #DDD; padding: 12px; overflow-x: auto; font: 12px/1.5 Consolas, monospace; }
            .W { color: #8A5300; }
            .S { font-weight: 600; }
            </style>
            </head>
            <body>

            """);

        html.Append($"<h1>{Encode(run.Report)}</h1>\n<p class=\"opis\">Podział według: {Encode(run.SplitBy)}. " +
                    $"Zakończony {run.MadeAt:dd.MM.yyyy HH\\:mm}" +
                    (run.DataFrom is { } from ? $", dane ze źródeł z {from:dd.MM.yyyy HH\\:mm}" : "") + ".</p>\n");
        html.Append("<p class=\"uwaga\">Ten raport wymienia wszystkich odbiorców. Nie wysyłaj go razem z plikami.</p>\n");

        html.Append($"<p>Gotowe pliki: <b>{run.Files.Count - rejected}</b>." +
                    (rejected > 0 ? $" <span class=\"zle\">Odrzucone: {rejected}.</span>" : "") +
                    (doubtful > 0 ? $" <span class=\"watpliwe\">Do sprawdzenia: {doubtful}.</span>" : "") +
                    (run.Complete ? "" : " Nie powstały wszystkie pliki z planu, bo wybrano tylko część albo podział przerwano.") + "</p>\n");

        html.Append("<h2>Zmiany od poprzedniego podziału</h2>\n");
        List<string> changes = Changes(run, before);
        if (before is null) html.Append("<p>Nie ma wcześniejszego raportu, z którym można porównać.</p>\n");
        else if (changes.Count == 0) html.Append($"<p>Te same pliki co {before.MadeAt:dd.MM.yyyy HH\\:mm} i w żadnym nie ubyło wierszy.</p>\n");
        else AppendList(html, changes);

        if (leftOut.Count > 0)
        {
            html.Append("<h2>Dane bez odbiorcy i uwagi do planu</h2>\n");
            AppendList(html, leftOut);
        }

        html.Append("<h2>Pliki</h2>\n<div class=\"tabela\"><table>\n<tr><th>Plik</th><th>Czyje dane</th><th class=\"liczba\">Wiersze</th>" +
                    (before is null ? "" : "<th class=\"liczba\">Poprzednio</th>") +
                    "<th class=\"liczba\">MB</th><th class=\"liczba\">Czas</th><th>Wynik kontroli</th></tr>\n");
        foreach (ReportedFile file in run.Files.OrderBy(file => file.Ok).ThenByDescending(file => file.Doubts.Count > 0))
        {
            string kind = !file.Ok ? "zle" : file.Doubts.Count > 0 ? "watpliwe" : "dobre";
            string result = file.Doubts.Count > 0 ? $"Możliwe braki: {string.Join("; ", file.Doubts)}. {file.Result}" : file.Result;
            html.Append($"<tr><td>{Encode(file.File)}</td><td>{Encode(string.Join(", ", file.Values))}</td>" +
                        $"<td class=\"liczba\">{Number(file.Rows)}</td>" +
                        (before is null ? "" : $"<td class=\"liczba\">{Number(earlier.GetValueOrDefault(file.Recipient))}</td>") +
                        $"<td class=\"liczba\">{(file.Bytes is long bytes ? $"{bytes / 1048576.0:0.0}" : "")}</td>" +
                        $"<td class=\"liczba\">{TimeSpan.FromSeconds(file.Seconds):mm\\:ss}</td><td class=\"{kind}\">{Encode(result)}</td></tr>\n");
        }
        html.Append("</table></div>\n");

        html.Append("<h2>Log</h2>\n<pre>");
        foreach (RecordedLine line in log)
            html.Append($"<span class=\"{line.Kind}\">{line.At:HH\\:mm\\:ss}  {(line.Kind == 'S' ? "" : "    ")}{Encode(line.Text)}</span>\n");
        html.Append("</pre>\n");

        // Domyślny zapis JSON zamienia znaki < i > na kody, więc żadna nazwa nie zamknie tego znacznika.
        html.Append($"<script type=\"application/json\" id=\"dane\">{JsonSerializer.Serialize(run)}</script>\n</body>\n</html>\n");
        return html.ToString();
    }

    private static void AppendList(StringBuilder html, IEnumerable<string> items)
    {
        html.Append("<ul>\n");
        foreach (string item in items) html.Append($"<li>{Encode(item)}</li>\n");
        html.Append("</ul>\n");
    }

    private static string Number(long? value) => value is long number ? $"{number:N0}" : "";

    private static string Encode(string text) =>
        text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    private static long? SizeOf(string path)
    {
        try
        {
            return path.Length > 0 && File.Exists(path) ? new FileInfo(path).Length : null;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }
}
