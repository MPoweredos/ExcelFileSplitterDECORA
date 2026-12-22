namespace ExcelFileSplitter.Interop;

/// <summary>
/// Excel widziany od strony procesu, bez COM: tyle, ile trzeba, żeby zdecydować, czy zostaje na następny plik.
/// Osobny interfejs pozwala sprawdzić te decyzje testami bez Excela.
/// </summary>
public interface IExcelProcess : IDisposable
{
    TimeSpan Startup { get; }

    bool Crashed { get; }

    /// <summary>Ile pamięci proces zajmuje teraz; 0 = nie wiadomo.</summary>
    long MemoryBytes();

    /// <summary>
    /// null = można w nim zrobić następny plik; inaczej powód, dla którego nie. Przywraca też ustawienia, z którymi
    /// Excel wystartował.
    /// </summary>
    string? WhyNotReadyForNextFile();

    string ExitCodeText();

    string DescribeShutdown();
}
