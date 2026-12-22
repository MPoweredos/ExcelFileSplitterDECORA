using Xunit;

namespace ExcelFileSplitter.Tests;

public class BufferedProgressReporterTests
{
    private sealed class Recorder : IProgressReporter
    {
        public List<string> Lines { get; } = [];

        public void Step(string message) => Lines.Add("S:" + message);
        public void Detail(string message) => Lines.Add("D:" + message);
        public void Warning(string message) => Lines.Add("W:" + message);
    }

    [Fact]
    public void Przekazuje_wpisy_w_kolejnosci_i_z_rodzajem()
    {
        var buffer = new BufferedProgressReporter();
        buffer.Step("plik");
        buffer.Detail("kopia");
        buffer.Warning("uwaga");
        buffer.Detail("razem");
        var target = new Recorder();

        buffer.FlushTo(target);

        Assert.Equal(["S:plik", "D:kopia", "W:uwaga", "D:razem"], target.Lines);
    }

    [Fact]
    public void Po_przekazaniu_zbiera_od_nowa()
    {
        var buffer = new BufferedProgressReporter();
        buffer.Detail("pierwszy");
        buffer.FlushTo(new Recorder());
        buffer.Detail("drugi");
        var target = new Recorder();

        buffer.FlushTo(target);

        Assert.Equal(["D:drugi"], target.Lines);
        Assert.Equal(0, buffer.Count);
    }
}
