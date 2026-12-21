namespace ExcelFileSplitter;

/// <summary>
/// Zbiera wpisy jednego pliku, żeby przy kilku plikach naraz trafiły do logu w jednym kawałku, w kolejności,
/// w jakiej powstały.
/// </summary>
public sealed class BufferedProgressReporter : IProgressReporter
{
    private enum Kind { Step, Detail, Warning }

    private readonly object _gate = new();
    private readonly List<(Kind Kind, string Message)> _lines = [];

    public void Step(string message) => Add(Kind.Step, message);

    public void Detail(string message) => Add(Kind.Detail, message);

    public void Warning(string message) => Add(Kind.Warning, message);

    public int Count
    {
        get { lock (_gate) return _lines.Count; }
    }

    /// <summary>Przekazuje zebrane wpisy dalej i zaczyna zbierać od nowa.</summary>
    public void FlushTo(IProgressReporter target)
    {
        List<(Kind Kind, string Message)> lines;
        lock (_gate)
        {
            lines = [.. _lines];
            _lines.Clear();
        }

        foreach ((Kind kind, string message) in lines)
        {
            switch (kind)
            {
                case Kind.Step: target.Step(message); break;
                case Kind.Warning: target.Warning(message); break;
                default: target.Detail(message); break;
            }
        }
    }

    private void Add(Kind kind, string message)
    {
        lock (_gate) _lines.Add((kind, message));
    }
}
