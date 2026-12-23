namespace ExcelFileSplitter;

public sealed record RecordedLine(DateTime At, char Kind, string Text);

/// <summary>Przekazuje wpisy dalej i zapamiętuje je z godziną, żeby cały log dało się dołączyć do raportu z podziału.</summary>
public sealed class RecordingReporter(IProgressReporter inner) : IProgressReporter
{
    private readonly object _gate = new();
    private readonly List<RecordedLine> _lines = [];

    public List<RecordedLine> Lines
    {
        get { lock (_gate) return [.. _lines]; }
    }

    public void Step(string message)
    {
        Add('S', message);
        inner.Step(message);
    }

    public void Detail(string message)
    {
        Add('D', message);
        inner.Detail(message);
    }

    public void Warning(string message)
    {
        Add('W', message);
        inner.Warning(message);
    }

    private void Add(char kind, string message)
    {
        lock (_gate) _lines.Add(new RecordedLine(DateTime.Now, kind, message));
    }
}
