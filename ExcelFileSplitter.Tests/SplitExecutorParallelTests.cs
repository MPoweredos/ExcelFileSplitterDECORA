using System.Collections.Concurrent;
using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class SplitExecutorParallelTests : IDisposable
{
    private static readonly string[] Names = ["Anna", "Bartek", "Celina", "Dawid", "Ewa"];

    private readonly string _folder;

    public SplitExecutorParallelTests()
    {
        _folder = Path.Combine(Path.GetTempPath(), $"efs-rownolegle-{Guid.NewGuid():N}");
        Directory.CreateDirectory(_folder);
    }

    public void Dispose()
    {
        if (Directory.Exists(_folder)) Directory.Delete(_folder, recursive: true);
    }

    private SplitConfig Config()
    {
        string source = Path.Combine(_folder, "Zrodlo.xlsx");
        File.WriteAllText(source, "");
        return new SplitConfig
        {
            Mode = SplitMode.PowerPivot,
            SourceWorkbook = source,
            OutputFolder = Path.Combine(_folder, "out"),
            FileNameTemplate = "Raport_{value}.xlsx",
            Verify = true,
        };
    }

    private static List<Recipient> Recipients(int count) =>
        Names.Take(count).Select(name => new Recipient(name, [SplitKey.Of(name)], ["Dashboard"])).ToList();

    private sealed class Recorder : IProgressReporter
    {
        private readonly ConcurrentQueue<string> _lines = new();

        public List<string> Lines => [.. _lines];

        public void Step(string message) => _lines.Enqueue("S:" + message);
        public void Detail(string message) => _lines.Enqueue("D:" + message);
        public void Warning(string message) => _lines.Enqueue("W:" + message);
    }

    private sealed record Verification(bool Ok) : IVerificationResult
    {
        public string Summary() => Ok ? "ok" : "nie";
    }

    /// <summary>
    /// Udaje strategię modelu danych. Pierwszy plik każdego wątku czeka, aż ruszą wszystkie wątki, żeby
    /// współbieżność dało się zobaczyć bez zgadywania czasów.
    /// </summary>
    private sealed class FakeParallelStrategy(int filesAtOnce, int overlap) : IParallelSplitStrategy
    {
        private readonly CountdownEvent _allStarted = new(overlap);
        private readonly ThreadLocal<bool> _started = new();
        private int _inside;
        private int _maxInside;

        public ConcurrentDictionary<string, int> CreatedOn { get; } = new();
        public ConcurrentDictionary<string, int> VerifiedOn { get; } = new();
        public ConcurrentBag<int> EndedOn { get; } = [];

        public Func<Recipient, bool> Fails { get; init; } = _ => false;
        public Action<Recipient> AfterCreate { get; init; } = _ => { };

        public int MaxInside => Volatile.Read(ref _maxInside);

        public int FilesAtOnce => filesAtOnce;

        public void PrepareOnce(IProgressReporter reporter) => reporter.Detail("przygotowanie");

        public SplitEvidence? CreateRecipientWorkbook(Recipient recipient, string outputPath, IProgressReporter reporter)
        {
            int inside = Interlocked.Increment(ref _inside);
            try
            {
                if (!_started.Value)
                {
                    _started.Value = true;
                    _allStarted.Signal();
                    _allStarted.Wait(TimeSpan.FromSeconds(5));
                }

                RecordMax(Math.Max(inside, Volatile.Read(ref _inside)));
                reporter.Detail($"tworzę {recipient.Name}");
                Thread.Sleep(5);
                reporter.Detail($"zapisuję {recipient.Name}");
                CreatedOn[recipient.Name] = Environment.CurrentManagedThreadId;

                if (Fails(recipient)) throw new InvalidOperationException($"błąd {recipient.Name}");

                File.WriteAllText(outputPath, recipient.Name);
                AfterCreate(recipient);
                return null;
            }
            finally
            {
                Interlocked.Decrement(ref _inside);
            }
        }

        public IVerificationResult Verify(
            string outputPath, Recipient recipient, SplitEvidence? evidence, IProgressReporter reporter)
        {
            VerifiedOn[recipient.Name] = Environment.CurrentManagedThreadId;
            reporter.Detail($"sprawdzam {recipient.Name}");
            return new Verification(true);
        }

        public void EndWorker(IProgressReporter reporter) => EndedOn.Add(Environment.CurrentManagedThreadId);

        public void Dispose()
        {
            _allStarted.Dispose();
            _started.Dispose();
        }

        private void RecordMax(int value)
        {
            int seen;
            while (value > (seen = Volatile.Read(ref _maxInside)))
                if (Interlocked.CompareExchange(ref _maxInside, value, seen) == seen) return;
        }
    }

    [Fact]
    public void Kilka_plikow_naraz_powstaje_kazdy_raz_a_wyniki_sa_w_kolejnosci_odbiorcow()
    {
        List<Recipient> recipients = Recipients(5);
        using var strategy = new FakeParallelStrategy(filesAtOnce: 2, overlap: 2);

        List<SplitOutcome> outcomes = SplitExecutor.CreateRecipientFiles(
            Config(), recipients, strategy, NullProgressReporter.Instance);

        Assert.Equal(Names, outcomes.Select(outcome => outcome.Recipient.Name));
        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.All(outcomes, outcome => Assert.True(File.Exists(outcome.Path)));
        Assert.Equal(2, strategy.MaxInside);
    }

    [Fact]
    public void Plik_powstaje_i_jest_sprawdzany_na_tym_samym_watku_a_kazdy_watek_sprzata_po_sobie()
    {
        using var strategy = new FakeParallelStrategy(filesAtOnce: 2, overlap: 2);

        SplitExecutor.CreateRecipientFiles(Config(), Recipients(5), strategy, NullProgressReporter.Instance);

        foreach (string name in Names) Assert.Equal(strategy.CreatedOn[name], strategy.VerifiedOn[name]);

        HashSet<int> workers = strategy.CreatedOn.Values.ToHashSet();
        Assert.Equal(2, workers.Count);
        Assert.DoesNotContain(Environment.CurrentManagedThreadId, workers);
        Assert.Equal(workers.OrderBy(id => id), strategy.EndedOn.OrderBy(id => id));
    }

    [Fact]
    public void Log_kazdego_pliku_trafia_w_jednym_kawalku()
    {
        var recorder = new Recorder();
        using var strategy = new FakeParallelStrategy(filesAtOnce: 3, overlap: 3);

        SplitExecutor.CreateRecipientFiles(Config(), Recipients(5), strategy, recorder);

        string? current = null;
        foreach (string line in recorder.Lines)
        {
            string? step = Names.FirstOrDefault(name => line.StartsWith("S:(") && line.EndsWith(") " + name));
            if (step is not null)
            {
                current = step;
                continue;
            }

            foreach (string name in Names.Where(name => line.Contains(name)))
                Assert.True(name == current, $"wpis '{line}' trafił do bloku pliku '{current}'");
        }

        Assert.Equal(5, recorder.Lines.Count(line => line.StartsWith("S:(")));
        Assert.Contains(recorder.Lines, line => line.Contains("po 3 naraz"));
    }

    [Fact]
    public void Blad_jednego_pliku_nie_zatrzymuje_pozostalych()
    {
        using var strategy = new FakeParallelStrategy(filesAtOnce: 2, overlap: 2)
        {
            Fails = recipient => recipient.Name == "Celina",
        };

        List<SplitOutcome> outcomes = SplitExecutor.CreateRecipientFiles(
            Config(), Recipients(5), strategy, NullProgressReporter.Instance);

        Assert.Equal(5, outcomes.Count);
        SplitOutcome failed = Assert.Single(outcomes, outcome => !outcome.Ok);
        Assert.Equal("Celina", failed.Recipient.Name);
        Assert.Contains("błąd Celina", failed.Error);
    }

    [Fact]
    public void Przerwanie_konczy_pliki_w_toku_i_nie_zaczyna_nowych()
    {
        using var cancellation = new CancellationTokenSource();
        var recorder = new Recorder();
        using var strategy = new FakeParallelStrategy(filesAtOnce: 2, overlap: 2)
        {
            AfterCreate = _ => cancellation.Cancel(),
        };

        List<SplitOutcome> outcomes = SplitExecutor.CreateRecipientFiles(
            Config(), Recipients(5), strategy, recorder, cancellation.Token);

        Assert.InRange(outcomes.Count, 1, 2);
        Assert.All(outcomes, outcome => Assert.True(outcome.Ok));
        Assert.Contains(recorder.Lines, line => line.StartsWith("W:przerwano"));
        Assert.Equal(2, strategy.EndedOn.Count);
    }

    [Fact]
    public void Przy_jednym_pliku_naraz_wszystko_idzie_na_watku_wywolujacym()
    {
        using var strategy = new FakeParallelStrategy(filesAtOnce: 1, overlap: 1);

        List<SplitOutcome> outcomes = SplitExecutor.CreateRecipientFiles(
            Config(), Recipients(3), strategy, NullProgressReporter.Instance);

        Assert.Equal(3, outcomes.Count);
        Assert.All(strategy.CreatedOn.Values, id => Assert.Equal(Environment.CurrentManagedThreadId, id));
        Assert.Equal([Environment.CurrentManagedThreadId], strategy.EndedOn);
    }

    [Fact]
    public void Watkow_nie_ma_wiecej_niz_plikow()
    {
        using var strategy = new FakeParallelStrategy(filesAtOnce: 4, overlap: 2);

        List<SplitOutcome> outcomes = SplitExecutor.CreateRecipientFiles(
            Config(), Recipients(2), strategy, NullProgressReporter.Instance);

        Assert.Equal(2, outcomes.Count);
        Assert.Equal(2, strategy.EndedOn.Count);
    }

    [Fact]
    public void Pliki_z_najwieksza_liczba_wartosci_zaczynaja_sie_pierwsze()
    {
        List<Recipient> recipients =
        [
            new("Anna", [SplitKey.Of("Anna")], ["Dashboard"]),
            new("TOTAL", [SplitKey.Of("Anna"), SplitKey.Of("Bartek"), SplitKey.Of("Celina")], ["Dashboard"]),
            new("Bartek", [SplitKey.Of("Bartek")], ["Dashboard"]),
            new("PARA", [SplitKey.Of("Anna"), SplitKey.Of("Bartek")], ["Dashboard"]),
        ];

        Assert.Equal([1, 3, 0, 2], SplitExecutor.StartOrder(recipients));
    }
}
