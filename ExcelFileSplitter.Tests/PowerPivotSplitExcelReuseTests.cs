using System.Collections.Concurrent;
using System.IO.Compression;
using System.Runtime.InteropServices;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Interop;
using Xunit;

namespace ExcelFileSplitter.Tests;

/// <summary>
/// Cały przebieg podziału z udawanym Excelem: kiedy Excel zostaje na następny plik, kiedy ustępuje nowemu i co się
/// dzieje z plikiem, który się w nim nie udał.
/// </summary>
public class PowerPivotSplitExcelReuseTests : IDisposable
{
    private const long Gigabyte = 1L << 30;
    private const int Refused = unchecked((int)0x800A03EC);
    private const int Dead = unchecked((int)0x800706BA);

    private readonly string _folder;
    private readonly Recorder _log = new();
    private readonly ConcurrentQueue<FakeExcel> _started = new();

    public PowerPivotSplitExcelReuseTests()
    {
        _folder = Path.Combine(Path.GetTempPath(), $"efs-excele-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_folder);
    }

    public void Dispose()
    {
        if (Directory.Exists(_folder)) Directory.Delete(_folder, recursive: true);
    }

    private sealed class Recorder : IProgressReporter
    {
        private readonly ConcurrentQueue<string> _lines = new();

        public List<string> Lines => [.. _lines];

        public void Step(string message) => _lines.Enqueue("S:" + message);
        public void Detail(string message) => _lines.Enqueue("D:" + message);
        public void Warning(string message) => _lines.Enqueue("W:" + message);
    }

    private sealed class FakeExcel(int number) : IExcelProcess
    {
        private readonly int _thread = Environment.CurrentManagedThreadId;

        public int Number { get; } = number;
        public List<string> Files { get; } = [];
        public bool Closed { get; private set; }
        public long Memory { get; set; } = Gigabyte;
        public string? Problem { get; set; }

        public TimeSpan Startup => TimeSpan.FromSeconds(3);
        public bool Crashed => false;
        public long MemoryBytes() => Memory;
        public string? WhyNotReadyForNextFile() => Problem;
        public string ExitCodeText() => "0";
        public string DescribeShutdown() => "udawany";

        public void Use()
        {
            Assert.False(Closed, "użyty Excel był już zamknięty");
            Assert.Equal(_thread, Environment.CurrentManagedThreadId);
        }

        public void Dispose() => Closed = true;
    }

    private SplitConfig Config(int filesPerExcel, int filesAtOnce = 1, bool verify = true)
    {
        string source = Path.Combine(_folder, "Zrodlo.xlsx");
        if (!File.Exists(source))
        {
            using ZipArchive package = ZipFile.Open(source, ZipArchiveMode.Create);
            using var writer = new StreamWriter(package.CreateEntry("xl/workbook.xml").Open());
            writer.Write("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>");
        }

        return new SplitConfig
        {
            Mode = SplitMode.PowerPivot,
            SourceWorkbook = source,
            OutputFolder = Path.Combine(_folder, "out"),
            FileNameTemplate = "Raport_{value}.xlsx",
            Verify = verify,
            PowerPivot = new PowerPivotOptions
            {
                SplitTable = "dim_Klienci", FilesPerExcel = filesPerExcel, ParallelFiles = filesAtOnce,
            },
        };
    }

    private static List<Recipient> Recipients(int count) =>
        Enumerable.Range(1, count).Select(number => $"P{number}")
            .Select(name => new Recipient(name, [SplitKey.Of(name)], ["Dashboard"])).ToList();

    private static VerificationResult Verified(string path, Recipient recipient, string? foreign = null, string? error = null)
    {
        List<string> expected = recipient.Keys.Select(key => key.Values[0]).ToList();
        List<string> found = foreign is null ? expected : [.. expected, foreign];
        return new VerificationResult(path, expected, found, [], [], [], [], [], 1, error);
    }

    /// <param name="process">Co robi z plikiem Excel o tym numerze; wyjątek = plik się nie udał.</param>
    /// <param name="verify">Wynik sprawdzenia; null = plik dobry.</param>
    private List<SplitOutcome> Run(
        SplitConfig config, int files, Action<FakeExcel, string>? process = null,
        Func<FakeExcel, string, string, Recipient, VerificationResult?>? verify = null, Func<MachineMemory>? machine = null,
        List<ModelTableInfo>? model = null)
    {
        int number = 0;
        var strategy = new PowerPivotSplit(config, Recipients(files).Select(recipient => recipient.Keys[0]).ToList(), model ?? [])
        {
            StartExcel = () =>
            {
                var excel = new FakeExcel(Interlocked.Increment(ref number));
                _started.Enqueue(excel);
                return excel;
            },
            ProcessFile = (excel, recipient, _, _, _, _, _) =>
            {
                var fake = (FakeExcel)excel;
                fake.Use();
                fake.Files.Add(recipient.Name);
                process?.Invoke(fake, recipient.Name);
                return DateTime.Now;
            },
            VerifyFile = (excel, path, recipient, _) =>
            {
                var fake = (FakeExcel)excel;
                fake.Use();
                Assert.True(File.Exists(path));
                return verify?.Invoke(fake, recipient.Name, path, recipient) ?? Verified(path, recipient);
            },
            ReadMachineMemory = machine ?? (() => new MachineMemory(14 * Gigabyte, RunningLow: false)),
        };

        using (strategy)
        {
            List<SplitOutcome> outcomes = SplitExecutor.CreateRecipientFiles(config, Recipients(files), strategy, _log);
            Assert.All(_started, excel => Assert.True(excel.Closed, $"Excel {excel.Number} został otwarty po przebiegu"));
            return outcomes;
        }
    }

    private List<string> FilesByExcel() => _started.Select(excel => string.Join(",", excel.Files)).ToList();

    private void AssertLogged(string text) => Assert.Contains(_log.Lines, line => line.Contains(text));

    private void AssertNotLogged(string text) => Assert.DoesNotContain(_log.Lines, line => line.Contains(text));

    [Fact]
    public void Domyslnie_kazdy_plik_ma_wlasnego_Excela()
    {
        SplitConfig config = Config(new PowerPivotOptions().FilesPerExcel);

        List<SplitOutcome> outcomes = Run(config, files: 3);

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1", "P2", "P3"], FilesByExcel());
        AssertNotLogged("Excel z poprzedniego pliku");
        AssertNotLogged("startów Excela");
    }

    [Fact]
    public void Plik_bez_wszystkich_wierszy_odbiorcy_powstaje_od_nowa_a_potem_jest_odrzucany()
    {
        SplitConfig config = Config(filesPerExcel: 3);
        config.CheckCompleteness = true;
        config.SplitColumn = "Opiekun";
        config.PowerPivot.UseCache = true;
        config.PowerPivot.CacheFolder = _folder;
        config.PowerPivot.Queries = [new QuerySpec { Name = "dim_Klienci", FilterColumn = "Opiekun", Cache = true }];
        File.WriteAllText(Path.Combine(_folder, "dim_Klienci.csv"), "Id;Opiekun\r\n1;P1\r\n2;P2\r\n3;P2\r\n");
        File.WriteAllText(Path.Combine(_folder, "dim_Klienci.types.csv"), "");

        // Udawana weryfikacja zawsze widzi w modelu jeden wiersz, a w cache P2 ma dwa.
        List<SplitOutcome> outcomes = Run(config, files: 2, model:
            [new ModelTableInfo("dim_Klienci", [new ModelColumn("Opiekun", 0, false)], 3)]);

        Assert.True(outcomes[0].Ok);
        Assert.False(outcomes[1].Ok);
        Assert.EndsWith("_NIE_WYSYŁAĆ.xlsx", outcomes[1].Path);
        Assert.Contains("a w cache odbiorca ma ich 2", outcomes[1].Verification!.Summary());
        AssertLogged("kompletność: zgadza się: dim_Klienci 1");
        AssertLogged("tworzę go jeszcze raz od początku, na nowym Excelu");
    }

    [Fact]
    public void Excel_robi_ustawiona_liczbe_plikow_i_ustepuje_nowemu()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 3), files: 7);

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1,P2,P3", "P4,P5,P6", "P7"], FilesByExcel());
        AssertLogged("robi 3. plik z najwyżej 3");
        AssertLogged("zrobił 3 plik(ów), następny plik dostanie nowego");
        AssertLogged("sprawdzonych plików w tym wątku: 7, startów Excela: 3");
    }

    [Fact]
    public void Excel_ktory_nie_oddaje_pamieci_jest_wymieniany_przed_limitem()
    {
        Run(Config(filesPerExcel: 10), files: 4, process: (excel, file) =>
        {
            if (file == "P2") excel.Memory = 6 * Gigabyte;
        });

        Assert.Equal(["P1,P2", "P3,P4"], FilesByExcel());
        AssertLogged("nadal zajmował 6.0 GB".Replace(".", System.Globalization.CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator));
    }

    [Fact]
    public void Gdy_konczy_sie_pamiec_komputera_nie_zostaje_tylko_Excel_ktory_trzyma_jej_duzo()
    {
        Run(Config(filesPerExcel: 10), files: 4, machine: () => new MachineMemory(14 * Gigabyte, RunningLow: true),
            process: (excel, file) => excel.Memory = file == "P2" ? 2 * Gigabyte : Gigabyte / 3);

        Assert.Equal(["P1,P2", "P3,P4"], FilesByExcel());
        AssertLogged("zamknij programy, których teraz nie potrzebujesz");
    }

    [Fact]
    public void Excel_ktory_nie_jest_gotowy_na_nastepny_plik_jest_wymieniany()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 10), files: 3, process: (excel, file) =>
        {
            if (file == "P1") excel.Problem = "ma jeszcze otwarte skoroszyty (1)";
        });

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1", "P2,P3"], FilesByExcel());
        AssertLogged("nie nadawał się na następny plik: ma jeszcze otwarte skoroszyty (1)");
    }

    [Theory]
    [InlineData(Refused)]
    [InlineData(Dead)]
    public void Plik_nieudany_w_uzywanym_Excelu_powstaje_od_nowa_na_nowym(int hresult)
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 5), files: 3, process: (excel, file) =>
        {
            if (file == "P2" && excel.Number == 1) throw new COMException("odmowa", hresult);
        });

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1,P2", "P2,P3"], FilesByExcel());
        AssertLogged("skasowano nieprzetworzoną kopię Raport_P2.xlsx");
        AssertLogged("w Excelu, który robił już inne pliki (odmowa)");
    }

    [Fact]
    public void Odmowa_na_nowym_Excelu_konczy_plik_jak_dotad_a_kopia_znika()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 5), files: 3, process: (_, file) =>
        {
            if (file == "P2") throw new COMException("odmowa", Refused);
        });

        SplitOutcome failed = Assert.Single(outcomes, outcome => !outcome.Ok);
        Assert.Equal("P2", failed.Recipient.Name);
        Assert.Equal(["P1,P2", "P2", "P3"], FilesByExcel());
        Assert.Equal(["Raport_P1.xlsx", "Raport_P3.xlsx"],
            Directory.GetFiles(Path.Combine(_folder, "out")).Select(Path.GetFileName).Order());
    }

    [Fact]
    public void Blad_ustawien_nie_jest_powtarzany_na_nowym_Excelu()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 5), files: 3, process: (_, file) =>
        {
            if (file == "P2") throw new InvalidOperationException("nie ma arkusza");
        });

        Assert.Equal("nie ma arkusza", Assert.Single(outcomes, outcome => !outcome.Ok).Error);
        Assert.Equal(["P1,P2", "P3"], FilesByExcel());
    }

    [Theory]
    [InlineData(1, 2)]
    [InlineData(5, 3)]
    public void Niepotwierdzone_odswiezenie_ma_zawsze_dwie_proby_na_nowym_Excelu(int filesPerExcel, int attempts)
    {
        int tried = 0;
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel), files: 2, process: (_, file) =>
        {
            if (file != "P2") return;
            tried++;
            throw new RefreshNotConfirmedException("nie odświeżyło się", "nie odświeżyło się");
        });

        Assert.Equal(attempts, tried);
        Assert.False(outcomes[1].Ok);
        Assert.False(File.Exists(Path.Combine(_folder, "out", "Raport_P2.xlsx")));
    }

    [Fact]
    public void Obce_dane_w_pliku_z_uzywanego_Excela_plik_od_nowa_i_koniec_uzywania()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 5), files: 5, verify: (excel, file, path, recipient) =>
            file == "P2" && excel.Number == 1 ? Verified(path, recipient, foreign: "P1") : null);

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1,P2", "P2", "P3", "P4", "P5"], FilesByExcel());
        AssertLogged("do końca przebiegu każdy plik dostanie własnego Excela");
    }

    [Fact]
    public void Obce_dane_takze_na_nowym_Excelu_plik_dostaje_NIE_WYSYLAC()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 5), files: 4, verify: (_, file, path, recipient) =>
            file == "P2" ? Verified(path, recipient, foreign: "P1") : null);

        SplitOutcome failed = Assert.Single(outcomes, outcome => !outcome.Ok);
        Assert.Equal("Raport_P2_NIE_WYSYŁAĆ.xlsx", failed.FileName);
        Assert.False(File.Exists(Path.Combine(_folder, "out", "Raport_P2.xlsx")));

        Assert.Equal(["P1,P2", "P2", "P3,P4"], FilesByExcel());
        AssertNotLogged("do końca przebiegu");
    }

    [Fact]
    public void Obce_dane_w_pliku_z_wlasnego_Excela_nie_uruchamiaja_powtorki()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 1), files: 2, verify: (_, file, path, recipient) =>
            file == "P2" ? Verified(path, recipient, foreign: "P1") : null);

        Assert.Equal("Raport_P2_NIE_WYSYŁAĆ.xlsx", Assert.Single(outcomes, outcome => !outcome.Ok).FileName);
        Assert.Equal(["P1", "P2"], FilesByExcel());
    }

    [Fact]
    public void Blad_weryfikacji_w_uzywanym_Excelu_powtarza_sama_weryfikacje()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 5), files: 3, verify: (excel, file, path, recipient) =>
            file == "P2" && excel.Number == 1 ? Verified(path, recipient, error: "model nie odpowiada") : null);

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1,P2", "", "P3"], FilesByExcel());
    }

    [Fact]
    public void Po_dwoch_nieudanych_plikach_kazdy_nastepny_ma_wlasnego_Excela()
    {
        List<SplitOutcome> outcomes = Run(Config(filesPerExcel: 10), files: 6, process: (excel, _) =>
        {
            if (excel.Files.Count > 1) throw new COMException("odmowa", Refused);
        });

        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Equal(["P1,P2", "P2,P3", "P3", "P4", "P5", "P6"], FilesByExcel());
        AssertLogged("to już 2. plik");
    }

    [Fact]
    public void Bez_weryfikacji_kazdy_plik_ma_wlasnego_Excela_i_log_to_mowi()
    {
        Run(Config(filesPerExcel: 5, verify: false), files: 3);

        Assert.Equal(["P1", "P2", "P3"], FilesByExcel());
        AssertLogged("FilesPerExcel = 5 działa tylko z weryfikacją");
        AssertNotLogged("jeden Excel robi po kolei");
    }

    [Theory]
    [InlineData("Handlowiec", 1)]
    [InlineData("Inna", 3)]
    public void Excel_zostaje_tylko_gdy_weryfikacja_widzi_kazda_filtrowana_tabele(string columnInModel, int excels)
    {
        SplitConfig config = Config(filesPerExcel: 5);
        config.PowerPivot.Queries.Add(new QuerySpec { Name = "fact_Cele", FilterColumn = "Handlowiec" });

        Run(config, files: 3, model: [new ModelTableInfo("fact_Cele", [new ModelColumn(columnInModel, 8, false)], 10)]);

        Assert.Equal(excels, _started.Count);
        Assert.Equal(excels > 1, _log.Lines.Any(line => line.Contains("nie sprawdzi filtrowanych zapytań: fact_Cele")));
    }

    [Fact]
    public void Przy_kilku_plikach_naraz_Excel_nie_przechodzi_miedzy_watkami()
    {
        List<SplitOutcome> outcomes = Run(
            Config(filesPerExcel: 3, filesAtOnce: 3), files: 20, process: (_, _) => Thread.Sleep(3));

        Assert.Equal(Recipients(20).Select(recipient => recipient.Name), outcomes.Select(outcome => outcome.Recipient.Name));
        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.All(_started, excel => Assert.InRange(excel.Files.Count, 1, 3));
        Assert.Equal(20, _started.Sum(excel => excel.Files.Count));
        Assert.InRange(_started.Count, 7, 9);
    }
}
