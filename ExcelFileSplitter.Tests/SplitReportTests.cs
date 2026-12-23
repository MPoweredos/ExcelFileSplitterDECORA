using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class SplitReportTests : IDisposable
{
    private static readonly DateTime Now = new(2026, 12, 23, 14, 5, 0);

    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-raport-{Guid.NewGuid():N}");

    public SplitReportTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private SplitConfig Config() => new()
    {
        Mode = SplitMode.Worksheet,
        SourceWorkbook = Path.Combine(_folder, "Sprzedaż.xlsx"),
        OutputFolder = _folder,
        SplitColumn = "Opiekun",
        SheetsToKeep = ["Raport"],
    };

    private static List<PassRun> Runs(SplitConfig config, params string[] people)
    {
        List<SplitKey> keys = people.Select(name => SplitKey.Of(name)).ToList();
        var info = new WorkbookInfo([], [], [], [], keys, new Dictionary<string, string>(), [], [], [], null);
        return [new PassRun(config.SplitPasses()[0], config, info, Recipients.BuildPlan(config, keys))];
    }

    private sealed record Checked(bool Ok, long? RowCount, Completeness? Completeness = null) : IVerificationResult
    {
        public string Summary() => Ok ? "OK: tylko swoje dane" : "WYCIEK w paczce";
    }

    private static List<SplitOutcome> Outcomes(List<PassRun> runs, Func<Recipient, Checked> check) =>
        runs[0].Plan.Files.Select(file => new SplitOutcome(
            file, runs[0].Config.OutputPathFor(file.Name), TimeSpan.FromSeconds(65), check(file), null)).ToList();

    private string Save(DateTime at, Func<Recipient, Checked> check, params string[] people)
    {
        SplitConfig config = Config();
        List<PassRun> runs = Runs(config, people);
        return SplitReport.Save(config, runs, Outcomes(runs, check), [new RecordedLine(at, 'W', "uwaga <ważna>")], at);
    }

    [Fact]
    public void Raport_lezy_w_podfolderze_ktory_kaze_go_nie_wysylac()
    {
        string path = Save(Now, _ => new Checked(true, 1200), "Anna", "Piotr");

        Assert.Equal(Path.Combine(_folder, "Raporty_NIE_WYSYŁAĆ"), Path.GetDirectoryName(path));
        string html = File.ReadAllText(path);
        Assert.Contains("Raport_Anna.xlsx", html);
        Assert.Contains("01:05", html);
        Assert.Contains("uwaga &lt;ważna&gt;", html);
        Assert.Contains("Nie ma wcześniejszego raportu", html);

        // Raporty nie mogą trafić na listę plików, które zostały w folderze z poprzedniego podziału.
        Assert.Empty(SplitRun.StaleOutputFiles(Runs(Config(), "Anna", "Piotr")));
    }

    [Fact]
    public void Nastepny_raport_mowi_kto_doszedl_kto_zniknal_i_komu_ubylo_wierszy()
    {
        Save(Now, file => new Checked(true, file.Name == "Anna" ? 100 : 50), "Anna", "Piotr");

        string html = File.ReadAllText(Save(Now.AddDays(1), _ => new Checked(true, 60), "Anna", "Zofia"));

        Assert.Contains("Nowe pliki (1): Zofia", html);
        Assert.Contains("Nie ma już plików (1): Piotr", html);
        Assert.Contains("Mniej wierszy niż poprzednio (1): Anna (było 100, jest 60)", html);
    }

    [Fact]
    public void Podzial_tylko_czesci_plikow_nie_jest_wzorem_do_porownania()
    {
        SplitConfig config = Config();
        List<PassRun> runs = Runs(config, "Anna", "Piotr");
        List<SplitOutcome> all = Outcomes(runs, _ => new Checked(true, 10));
        SplitReport.Save(config, runs, all, [], Now);

        string partial = File.ReadAllText(SplitReport.Save(config, runs, all.Take(1).ToList(), [], Now.AddHours(1)));
        Assert.Contains("wybrano tylko część", partial);
        Assert.DoesNotContain("Nie ma już plików", partial);

        string next = File.ReadAllText(SplitReport.Save(config, runs, all, [], Now.AddHours(2)));
        Assert.Contains("Te same pliki co 23.12.2026 14:05", next);
    }

    [Fact]
    public void Odrzucone_i_watpliwe_pliki_sa_na_gorze_tabeli()
    {
        var doubt = new Completeness { Doubts = ["fact ma 48 wierszy"] };
        string html = File.ReadAllText(Save(Now, file => file.Name switch
        {
            "Zofia" => new Checked(false, 5),
            "Piotr" => new Checked(true, 5, doubt),
            _ => new Checked(true, 5),
        }, "Anna", "Piotr", "Zofia"));

        Assert.Contains("Odrzucone: 1.", html);
        Assert.Contains("Do sprawdzenia: 1.", html);
        string table = html[html.IndexOf("<table>", StringComparison.Ordinal)..];
        Assert.True(table.IndexOf("Raport_Zofia", StringComparison.Ordinal) < table.IndexOf("Raport_Piotr", StringComparison.Ordinal));
        Assert.True(table.IndexOf("Raport_Piotr", StringComparison.Ordinal) < table.IndexOf("Raport_Anna", StringComparison.Ordinal));
        Assert.Contains("Możliwe braki: fact ma 48 wierszy", html);
    }

    [Fact]
    public void Nazwa_ze_znacznikami_html_nie_psuje_raportu()
    {
        const string name = "</script><b>Firma & Syn</b>";
        string path = Save(Now, _ => new Checked(true, 1), name);

        Assert.DoesNotContain("<b>Firma", File.ReadAllText(path));
        Assert.Equal(name, Assert.Single(SplitReport.ReadBack(path)!.Files).Recipient);
    }

    [Fact]
    public void Klopot_z_zapisem_raportu_nie_psuje_podzialu()
    {
        SplitConfig config = Config();
        File.WriteAllText(Path.Combine(_folder, SplitReport.FolderName), "to nie folder");
        List<PassRun> runs = Runs(config, "Anna");

        Assert.Null(SplitReport.TrySave(config, runs, Outcomes(runs, _ => new Checked(true, 1)), new RecordingReporter(new ConsoleProgressReporter("test"))));
    }
}
