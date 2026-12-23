using System.Net.Mail;

namespace ExcelFileSplitter.Core;

/// <summary>Treść maili i adresy odbiorców. Program tylko przygotowuje szkice, wysyła je użytkownik.</summary>
public sealed class MailOptions
{
    public const string DefaultSubject = "{raport} - {value}";
    public const string DefaultBody = "Dzień dobry,\n\nw załączniku przesyłam raport {raport}.\n";

    public string Subject { get; set; } = DefaultSubject;

    public string Body { get; set; } = DefaultBody;

    /// <summary>Do wiadomości w każdym mailu; kilka adresów oddziela średnik.</summary>
    public string Cc { get; set; } = "";

    /// <summary>Nazwa odbiorcy (ta z nazwy pliku) i jego adres; kilka adresów oddziela średnik.</summary>
    public Dictionary<string, string> Addresses { get; set; } = [];

    public string AddressOf(string recipient) =>
        Addresses.FirstOrDefault(entry => MailAddresses.SameName(entry.Key, recipient)).Value ?? "";

    public void SetAddress(string recipient, string address)
    {
        foreach (string same in Addresses.Keys.Where(name => MailAddresses.SameName(name, recipient)).ToList()) Addresses.Remove(same);
        if (address.Trim().Length > 0) Addresses[recipient] = address.Trim();
    }
}

/// <summary>Gotowy i sprawdzony plik, który można wysłać.</summary>
/// <param name="People">Ilu odbiorców dane są w pliku; więcej niż jeden = plik zbiorczy.</param>
/// <param name="WrittenUtc">Razem z rozmiarem mówi, czy od kontroli nikt pliku nie zmienił.</param>
public sealed record MailFile(
    string Recipient, string Path, int People, long Bytes, DateTime WrittenUtc, IReadOnlyList<string> Doubts)
{
    /// <summary>Tylko pliki, które przeszły kontrolę w tym przebiegu. Odrzuconych i starych nie da się tu dostać.</summary>
    public static List<MailFile> From(IEnumerable<SplitOutcome> outcomes) => outcomes
        .Where(outcome => outcome is { Ok: true, Verification: not null, Path.Length: > 0 } && File.Exists(outcome.Path))
        .Select(outcome =>
        {
            var file = new FileInfo(outcome.Path);
            return new MailFile(
                outcome.Recipient.Name, file.FullName, outcome.Recipient.Keys.Count, file.Length, file.LastWriteTimeUtc, outcome.Doubts);
        })
        .ToList();

    /// <summary>Dlaczego pliku nie wolno już wysłać bez ponownej kontroli; null = jest taki sam jak po kontroli.</summary>
    public string? WhyChanged()
    {
        var now = new FileInfo(Path);
        if (!now.Exists) return "pliku już nie ma w folderze";
        return now.Length == Bytes && now.LastWriteTimeUtc == WrittenUtc ? null : "plik zmienił się po kontroli";
    }
}

public sealed record MailDraft(
    string Recipient, IReadOnlyList<string> To, IReadOnlyList<string> Cc, string Subject, string Body, string Attachment)
{
    public static MailDraft For(MailFile file, string address, MailOptions options, string report, DateTime day)
    {
        string Fill(string text) => text
            .Replace("{value}", file.Recipient).Replace("{name}", file.Recipient)
            .Replace("{raport}", report)
            .Replace("{data}", day.ToString("dd.MM.yyyy"))
            .Replace("{plik}", Path.GetFileName(file.Path));

        // Temat to jeden wiersz: znak nowej linii mógłby dopisać do maila własny nagłówek.
        return new MailDraft(
            file.Recipient, MailAddresses.Split(address), MailAddresses.Split(options.Cc),
            string.Join(' ', Fill(options.Subject).Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries)),
            Fill(options.Body), file.Path);
    }
}

public static class MailAddresses
{
    /// <summary>Od tego rozmiaru załącznika serwer pocztowy często już go nie przyjmuje.</summary>
    public const long LargeAttachment = 20 * 1024 * 1024;

    public static bool SameName(string one, string other) =>
        string.Equals(one.Trim(), other.Trim(), StringComparison.OrdinalIgnoreCase);

    public static List<string> Split(string addresses) =>
        addresses.Split([';', ',', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

    public static bool IsValid(string address) =>
        MailAddress.TryCreate(address, out MailAddress? parsed) && parsed.Address == address && parsed.Host.Contains('.')
        && !address.Any(char.IsWhiteSpace);

    /// <summary>Dlaczego na ten adres nie da się przygotować maila; null = da się.</summary>
    public static string? Problem(string addresses)
    {
        List<string> all = Split(addresses);
        if (all.Count == 0) return "brak adresu";
        List<string> wrong = all.Where(address => !IsValid(address)).ToList();
        return wrong.Count == 0 ? null : $"to nie jest poprawny adres: {string.Join(", ", wrong)}";
    }

    /// <summary>Na co spojrzeć przed wysłaniem. Pomyłka w adresie to dane jednej osoby u drugiej, więc lepiej ostrzec raz za dużo.</summary>
    /// <param name="book">Książka adresowa; pusta = nie ma z czym porównać.</param>
    public static List<string> Notes(
        MailFile file, string addresses, IEnumerable<(string Recipient, string Addresses)> others, AddressBook? book = null)
    {
        var notes = new List<string>();
        if (file.Doubts.Count > 0) notes.Add("może brakować wierszy, sprawdź log");
        if (file.People > 1) notes.Add($"plik zbiorczy, dane {file.People} odbiorców");

        HashSet<string> own = Split(addresses).ToHashSet(StringComparer.OrdinalIgnoreCase);
        List<string> shared = others
            .Where(other => !SameName(other.Recipient, file.Recipient) && Split(other.Addresses).Any(own.Contains))
            .Select(other => other.Recipient)
            .ToList();
        if (shared.Count > 0) notes.Add($"ten sam adres dostanie też: {string.Join(", ", shared)}");

        if (book is { Entries.Count: > 0 })
        {
            List<string> valid = Split(addresses).Where(IsValid).ToList();
            List<string> unknown = valid.Where(address => book.Find(address) is null).ToList();
            if (unknown.Count > 0) notes.Add($"nie ma w książce adresowej: {string.Join(", ", unknown)}");

            List<string> disabled = valid.Where(address => book.Find(address) is { Disabled: true }).ToList();
            if (disabled.Count > 0) notes.Add($"konto jest wyłączone: {string.Join(", ", disabled)}");
        }

        if (file.Bytes > LargeAttachment) notes.Add($"załącznik ma {LocalWork.Megabytes(file.Bytes)}, serwer pocztowy może go nie przyjąć");
        return notes;
    }
}

/// <summary>Adresy skopiowane z Excela: w wierszu nazwa odbiorcy i adres, w dowolnej kolejności kolumn.</summary>
/// <param name="Matched">Odbiorca z listy plików i jego adres.</param>
/// <param name="NotMatched">Wiersze, których nazwa nie pasuje do żadnego pliku. Program nie zgaduje, o kogo chodzi.</param>
public sealed record PastedAddresses(Dictionary<string, string> Matched, List<string> NotMatched)
{
    public static PastedAddresses Read(string text, IReadOnlyCollection<string> recipients)
    {
        var matched = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        var notMatched = new List<string>();

        foreach (string line in text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            List<string> cells = line.Split('\t', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Select(cell => cell.Trim('"').Trim()).ToList();
            List<string> addresses = cells.Where(cell => cell.Contains('@')).ToList();
            if (addresses.Count == 0) continue;

            string? recipient = cells.Where(cell => !cell.Contains('@'))
                .Select(cell => recipients.FirstOrDefault(name => MailAddresses.SameName(name, cell)))
                .FirstOrDefault(name => name is not null);
            if (recipient is null)
            {
                notMatched.Add(string.Join(" ", cells));
                continue;
            }

            if (!matched.TryGetValue(recipient, out List<string>? known)) matched.Add(recipient, known = []);
            known.AddRange(addresses.SelectMany(MailAddresses.Split));
        }

        return new PastedAddresses(
            matched.ToDictionary(
                entry => entry.Key, entry => string.Join("; ", entry.Value.Distinct(StringComparer.OrdinalIgnoreCase)),
                StringComparer.OrdinalIgnoreCase),
            notMatched);
    }
}
