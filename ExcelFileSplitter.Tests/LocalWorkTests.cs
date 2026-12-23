using ExcelFileSplitter.Core;
using ExcelFileSplitter.Interop;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class LocalWorkTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-lokalnie-{Guid.NewGuid():N}");
    private readonly string _network;
    private readonly string _disk;
    private readonly Recorder _log = new();

    public LocalWorkTests()
    {
        _network = Path.Combine(_folder, "siec");
        _disk = Path.Combine(_folder, "dysk");
        Directory.CreateDirectory(_network);
        Directory.CreateDirectory(_disk);
    }

    public void Dispose()
    {
        try { Directory.Delete(_folder, recursive: true); } catch (IOException) { }
    }

    private sealed class Recorder : IProgressReporter
    {
        public List<string> Lines { get; } = [];
        public void Step(string message) => Lines.Add("S:" + message);
        public void Detail(string message) => Lines.Add("D:" + message);
        public void Warning(string message) => Lines.Add("W:" + message);
    }

    private LocalWork Local(long? free = null) =>
        new(_disk, path => path.StartsWith(_network, StringComparison.Ordinal), _ => free);

    private string NetworkFile(string name = "Raport.xlsm", int megabytes = 2)
    {
        string path = Path.Combine(_network, name);
        File.WriteAllBytes(path, new byte[megabytes * 1024 * 1024]);
        return path;
    }

    private List<string> OnDisk() => Directory.EnumerateFiles(_disk, "*", SearchOption.AllDirectories).ToList();

    [Theory]
    [InlineData(@"\\serwer\raporty\a.xlsm", true)]
    [InlineData(@"\\?\UNC\serwer\raporty\a.xlsm", true)]
    [InlineData(@"S:\raporty\a.xlsm", true)]
    [InlineData(@"C:\raporty\a.xlsm", false)]
    [InlineData(@"\\?\C:\raporty\a.xlsm", false)]
    [InlineData(@"raporty\a.xlsm", false)]
    public void Dysk_sieciowy_jest_rozpoznawany_po_sciezce_i_po_literze(string path, bool expected) =>
        Assert.Equal(expected, LocalWork.IsOnNetwork(path, root => root == @"S:\" ? DriveType.Network : DriveType.Fixed));

    [Fact]
    public void Duzy_plik_z_sieci_dostaje_kopie_i_jest_kopiowany_tylko_raz()
    {
        string path = NetworkFile();
        LocalWork local = Local();

        string copy = local.CopyOf(path, 1, _log);
        string again = local.CopyOf(path, 1, _log);

        Assert.StartsWith(_disk, copy);
        Assert.Equal("Raport.xlsm", Path.GetFileName(copy));
        Assert.Equal(copy, again);
        Assert.Single(_log.Lines);
    }

    [Fact]
    public void Kopia_jest_odnawiana_gdy_raport_w_sieci_sie_zmieni()
    {
        string path = NetworkFile();
        LocalWork local = Local();
        string copy = local.CopyOf(path, 1, _log);

        File.AppendAllText(path, "nowe dane");
        local.CopyOf(path, 1, _log);
        Assert.Equal(new FileInfo(path).Length, new FileInfo(copy).Length);

        // Ta sama długość, ale inna data zapisu: to też jest inny plik.
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(5));
        local.CopyOf(path, 1, _log);
        Assert.Equal(File.GetLastWriteTimeUtc(path), File.GetLastWriteTimeUtc(copy));
        Assert.Equal(3, _log.Lines.Count);
    }

    [Fact]
    public void Maly_plik_plik_lokalny_i_wylaczone_ustawienie_nie_robia_kopii()
    {
        string path = NetworkFile();
        string onDisk = Path.Combine(_folder, "lokalny.xlsm");
        File.Copy(path, onDisk);

        Assert.Equal(path, Local().CopyOf(path, 3, _log));
        Assert.Equal(path, Local().CopyOf(path, 0, _log));
        Assert.Equal(onDisk, Local().CopyOf(onDisk, 1, _log));
        Assert.Empty(OnDisk());
        Assert.Empty(_log.Lines);
    }

    [Fact]
    public void Bez_miejsca_na_dysku_lokalnym_praca_zostaje_w_sieci()
    {
        string path = NetworkFile();
        LocalWork local = Local(free: 100 * 1024 * 1024);

        Assert.Equal(path, local.CopyOf(path, 1, _log));
        Assert.Null(local.PlaceFor(path, path, 1, _log));
        Assert.Null(local.OutputsFor(_network, path, 1, 2, _log));
        Assert.All(_log.Lines, line => Assert.Contains("za mało miejsca", line));
    }

    [Fact]
    public void Skoroszyt_roboczy_przeniesiony_do_sieci_nie_jest_sciagany_z_powrotem()
    {
        string source = NetworkFile();
        string prepared = Path.Combine(_network, "Raport.prepared.xlsm");
        LocalWork local = Local();

        string place = local.PlaceFor(prepared, source, 1, _log)!;
        File.Copy(source, place, overwrite: true);
        LocalWork.Deliver(place, prepared);

        Assert.True(File.Exists(prepared));
        Assert.Equal(place, local.CopyOf(prepared, 1, _log));
        Assert.Empty(_log.Lines);
    }

    [Fact]
    public void Przeniesienie_ponawia_proby_i_nie_zostawia_niepelnego_pliku()
    {
        string made = Path.Combine(_disk, "gotowy.xlsx");
        File.WriteAllText(made, "dane");
        string target = Path.Combine(_network, "gotowy.xlsx");
        Directory.CreateDirectory(target);
        var waits = new List<TimeSpan>();

        Assert.ThrowsAny<Exception>(() => LocalWork.Deliver(made, target, attempts: 3, waits.Add));

        Assert.Equal(2, waits.Count);
        Assert.Empty(Directory.EnumerateFiles(_network));
    }

    [Fact]
    public void Program_kasuje_swoje_kopie_i_te_po_uruchomieniach_ktorych_juz_nie_ma()
    {
        LocalWork local = Local();
        local.CopyOf(NetworkFile(), 1, null);
        string dead = Directory.CreateDirectory(Path.Combine(_disk, "2147483000-5")).FullName;
        string foreign = Directory.CreateDirectory(Path.Combine(_disk, "cudzy")).FullName;

        Assert.Equal(0, local.DeleteLeftByEarlierRuns());
        Assert.False(Directory.Exists(dead));
        Assert.True(Directory.Exists(foreign));
        Assert.Single(OnDisk());

        local.DeleteOwn();
        Assert.Empty(OnDisk());
    }

    [Fact]
    public void Folder_dzialajacego_programu_zostaje_a_po_innym_procesie_o_tym_numerze_nie()
    {
        Func<int, RunningProcess?> lookup = _ => new RunningProcess("PodzialPlikow", 100);

        Assert.False(LocalWork.OwnerIsGone("12-100", lookup));
        Assert.True(LocalWork.OwnerIsGone("12-99", lookup));
        Assert.False(LocalWork.OwnerIsGone("nie-numer", lookup));
    }

    private sealed class Strategy(bool ok, string? fails = null) : ISplitStrategy
    {
        public List<string> MadeAt { get; } = [];

        public void PrepareOnce(IProgressReporter reporter) { }

        public SplitEvidence? CreateRecipientWorkbook(Recipient recipient, string outputPath, IProgressReporter reporter)
        {
            MadeAt.Add(outputPath);
            if (fails is not null) throw new InvalidOperationException(fails);
            File.WriteAllText(outputPath, "nowe dane");
            return null;
        }

        public IVerificationResult Verify(
            string outputPath, Recipient recipient, SplitEvidence? evidence, IProgressReporter reporter) => new Result(ok);

        public void Dispose() { }
    }

    private sealed record Result(bool Ok) : IVerificationResult
    {
        public string Summary() => Ok ? "ok" : "kontrola nie przeszła";
    }

    private SplitConfig Config() => new()
    {
        Mode = SplitMode.Worksheet,
        SourceWorkbook = NetworkFile("Zrodlo.xlsx"),
        OutputFolder = Path.Combine(_network, "out"),
        LocalCopyOverMegabytes = 1,
        Local = Local(),
    };

    private static readonly Recipient Anna = new("Anna", [SplitKey.Of("Anna")], ["Dashboard"]);

    [Fact]
    public void Plik_odbiorcy_powstaje_lokalnie_a_do_sieci_trafia_gotowy()
    {
        SplitConfig config = Config();
        var strategy = new Strategy(ok: true);

        SplitOutcome outcome = Assert.Single(SplitExecutor.CreateRecipientFiles(config, [Anna], strategy, _log));

        Assert.True(outcome.Ok);
        Assert.StartsWith(_disk, Assert.Single(strategy.MadeAt));
        Assert.Equal(config.OutputPathFor("Anna"), outcome.Path);
        Assert.Equal("nowe dane", File.ReadAllText(outcome.Path));
        Assert.Single(Directory.EnumerateFiles(config.OutputFolder));
        Assert.Empty(OnDisk());
    }

    [Fact]
    public void Odrzucony_plik_trafia_do_sieci_tylko_z_NIE_WYSYLAC_a_stary_znika()
    {
        SplitConfig config = Config();
        Directory.CreateDirectory(config.OutputFolder);
        File.WriteAllText(config.OutputPathFor("Anna"), "z zeszłego miesiąca");

        SplitOutcome outcome = Assert.Single(SplitExecutor.CreateRecipientFiles(config, [Anna], new Strategy(ok: false), _log));

        Assert.False(outcome.Ok);
        Assert.Equal(SplitExecutor.RejectedPathFor(config.OutputPathFor("Anna")), outcome.Path);
        Assert.Equal([outcome.Path], Directory.EnumerateFiles(config.OutputFolder));
        Assert.Empty(OnDisk());
    }

    [Fact]
    public void Gdy_plik_nie_powstal_w_folderze_wynikowym_nie_zostaje_nic_co_mozna_by_wyslac()
    {
        SplitConfig config = Config();
        Directory.CreateDirectory(config.OutputFolder);
        File.WriteAllText(config.OutputPathFor("Anna"), "z zeszłego miesiąca");

        SplitOutcome outcome = Assert.Single(
            SplitExecutor.CreateRecipientFiles(config, [Anna], new Strategy(ok: true, fails: "Excel przestał odpowiadać"), _log));

        Assert.Equal("Excel przestał odpowiadać", outcome.Error);
        Assert.Equal("", outcome.Path);
        Assert.Empty(Directory.EnumerateFiles(config.OutputFolder));
    }

    [Fact]
    public void Dobry_plik_ktorego_nie_da_sie_zapisac_w_sieci_nie_uchodzi_za_gotowy()
    {
        SplitConfig config = Config();
        Directory.CreateDirectory(config.OutputFolder);
        using var local = new LocalOutputs(_disk) { Deliver = (_, _) => throw new IOException("sieć zniknęła") };

        SplitOutcome outcome = Assert.Single(SplitExecutor.CreateRecipientFiles(
            config, [Anna], new Strategy(ok: true), local, _log, CancellationToken.None));

        Assert.False(outcome.Ok);
        Assert.Contains("sieć zniknęła", outcome.Error);
        Assert.Contains("przeszedł kontrolę", outcome.Error);
        Assert.Equal("", outcome.Path);
        Assert.Empty(OnDisk());
    }

    [Fact]
    public void Cache_z_sieci_jest_kopiowany_w_calosci_albo_wcale()
    {
        NetworkFile("dim.csv");
        NetworkFile("dim.types.csv", megabytes: 1);

        string? copy = Local().CopyOfFolder(_network, ["dim.csv", "dim.types.csv"], 1, _log);
        Assert.Equal(2, Directory.EnumerateFiles(copy!).Count());

        Assert.Null(Local().CopyOfFolder(_network, ["dim.csv", "brak.csv"], 1, _log));
        Assert.Null(Local().CopyOfFolder(_folder, ["dim.csv"], 1, _log));
    }
}
