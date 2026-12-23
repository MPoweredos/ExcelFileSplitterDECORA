using System.Globalization;
using System.Text;
using System.Text.Json;

namespace ExcelFileSplitter.Core;

/// <param name="Disabled">Konto jest wyłączone: skrzynka wspólna albo ktoś, kto już nie pracuje.</param>
public sealed record AddressBookEntry(string Name, string Address, bool Disabled)
{
    /// <summary>Adres logowania z domeny technicznej Microsoft 365. Poczta może chodzić pod innym.</summary>
    public bool IsTechnical => Address.EndsWith(".onmicrosoft.com", StringComparison.OrdinalIgnoreCase);

    public string Note => string.Join(", ", new[] { Disabled ? "konto wyłączone" : "", IsTechnical ? "adres techniczny" : "" }
        .Where(note => note.Length > 0));
}

/// <summary>Adresy z firmowego katalogu użytkowników (eksport z Microsoft Entra), z których okno podpowiada odbiorców maili.</summary>
public sealed class AddressBook(DateTime loadedAt, IReadOnlyList<AddressBookEntry> entries)
{
    private const string Guest = "#EXT#";

    private static readonly string[] NameColumns = ["displayName", "display name", "nazwa wyświetlana", "imię i nazwisko", "nazwa", "name"];
    private static readonly string[] MailColumns = ["mail", "email", "e-mail", "email address", "e-mail address", "adres e-mail", "adres"];
    private static readonly string[] LoginColumns = ["userPrincipalName", "user principal name", "główna nazwa użytkownika"];
    private static readonly string[] EnabledColumns = ["accountEnabled", "account enabled", "konto włączone"];

    public static AddressBook Empty { get; } = new(default, []);

    public DateTime LoadedAt { get; } = loadedAt;

    public IReadOnlyList<AddressBookEntry> Entries { get; } = entries;

    private readonly (AddressBookEntry Entry, string Address, string Name, string[] Words)[] _index = entries
        .Select(entry => (entry, Plain(entry.Address), string.Join(' ', WordsOf(entry.Name)),
            WordsOf(entry.Name).Concat(WordsOf(entry.Address.Split('@')[0])).ToArray()))
        .ToArray();

    public AddressBookEntry? Find(string address) =>
        Entries.FirstOrDefault(entry => string.Equals(entry.Address, address.Trim(), StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Adresy pasujące do wpisanego początku: adresu, imienia albo nazwiska. Polskie litery i ich odpowiedniki bez kresek
    /// liczą się tak samo. Kilka słów musi pasować naraz („jan kow”).
    /// </summary>
    public List<AddressBookEntry> Suggest(string typed, int count = 8)
    {
        string wanted = Plain(typed.Trim());
        string[] words = WordsOf(typed);
        if (words.Length == 0) return [];

        return _index
            .Select(row => (row.Entry, Rank:
                row.Address.StartsWith(wanted, StringComparison.Ordinal) ? 0
                : row.Name.StartsWith(string.Join(' ', words), StringComparison.Ordinal) ? 1
                : !typed.Contains('@') && words.All(word => row.Words.Any(own => own.StartsWith(word, StringComparison.Ordinal))) ? 2
                : -1))
            .Where(row => row.Rank >= 0)
            .OrderBy(row => row.Entry.Disabled || row.Entry.IsTechnical)
            .ThenBy(row => row.Rank)
            .ThenBy(row => row.Entry.Name, StringComparer.CurrentCultureIgnoreCase)
            .Take(count)
            .Select(row => row.Entry)
            .ToList();
    }

    /// <summary>Czyta eksport użytkowników. Kolejność kolumn i separator nie mają znaczenia, liczą się nazwy kolumn.</summary>
    public static AddressBook ReadCsv(string path, DateTime now)
    {
        using var reader = new StringReader(ReadText(path));
        var records = new CsvRecordReader(reader);
        string header = records.Next() ?? "";

        foreach (char delimiter in new[] { ',', ';', '\t' })
        {
            List<string> columns = CsvFields.Split(header, delimiter).Select(column => column.Trim().TrimStart('\uFEFF')).ToList();
            int mail = IndexOf(columns, MailColumns), login = IndexOf(columns, LoginColumns);
            if (mail < 0 && login < 0) continue;

            int name = IndexOf(columns, NameColumns), enabled = IndexOf(columns, EnabledColumns);
            var entries = new Dictionary<string, AddressBookEntry>(StringComparer.OrdinalIgnoreCase);
            while (records.Next() is { } record)
            {
                List<string> fields = CsvFields.Split(record, delimiter);
                string address = Field(fields, mail);
                if (!MailAddresses.IsValid(address)) address = FromLogin(Field(fields, login));
                if (!MailAddresses.IsValid(address)) continue;

                entries.TryAdd(address, new AddressBookEntry(
                    Field(fields, name) is { Length: > 0 } known ? known : address, address,
                    string.Equals(Field(fields, enabled), "false", StringComparison.OrdinalIgnoreCase)));
            }

            return entries.Count > 0
                ? new AddressBook(now, entries.Values.ToList())
                : throw new InvalidDataException("W tym pliku nie ma żadnego poprawnego adresu.");
        }

        throw new InvalidDataException(
            "To nie wygląda na listę użytkowników: brakuje kolumny userPrincipalName albo mail. Potrzebny jest plik CSV pobrany z Microsoft Entra (Użytkownicy, Pobierz użytkowników).");
    }

    /// <summary>Gość ma login „jan_firma.pl#EXT#@nasza.onmicrosoft.com”. W domenie nie ma podkreśleń, więc ostatnie to dawna małpa.</summary>
    private static string FromLogin(string login)
    {
        int guest = login.IndexOf(Guest, StringComparison.OrdinalIgnoreCase);
        if (guest < 0) return login;

        string own = login[..guest];
        int at = own.LastIndexOf('_');
        return at < 0 ? "" : $"{own[..at]}@{own[(at + 1)..]}";
    }

    private static string ReadText(string path)
    {
        byte[] bytes = File.ReadAllBytes(path);
        try
        {
            using var reader = new StreamReader(new MemoryStream(bytes), new UTF8Encoding(false, throwOnInvalidBytes: true));
            return reader.ReadToEnd();
        }
        catch (DecoderFallbackException)
        {
            // Plik zapisany jeszcze raz w polskim Excelu.
            return CodePagesEncodingProvider.Instance.GetEncoding(1250)!.GetString(bytes);
        }
    }

    private static int IndexOf(List<string> columns, string[] names) => names
        .Select(name => columns.FindIndex(column => string.Equals(column, name, StringComparison.OrdinalIgnoreCase)))
        .FirstOrDefault(index => index >= 0, -1);

    private static string Field(List<string> fields, int index) => index >= 0 && index < fields.Count ? fields[index].Trim() : "";

    private static string[] WordsOf(string text) => Plain(text)
        .Split([' ', '.', '_', '-', ',', '(', ')', '[', ']', '+', '\t', '@', '/'], StringSplitOptions.RemoveEmptyEntries);

    private static string Plain(string text)
    {
        var plain = new StringBuilder(text.Length);
        foreach (char letter in text.ToLowerInvariant().Normalize(NormalizationForm.FormD))
            if (CharUnicodeInfo.GetUnicodeCategory(letter) != UnicodeCategory.NonSpacingMark) plain.Append(letter == 'ł' ? 'l' : letter);
        return plain.ToString();
    }
}

/// <summary>
/// Książka adresowa zapamiętana na tym komputerze. Z wczytanego pliku zostają tylko nazwy, adresy i to, czy konto działa.
/// </summary>
public sealed class AddressBookStore(string path)
{
    private sealed record Saved(DateTime LoadedAt, List<AddressBookEntry> Entries);

    private static readonly JsonSerializerOptions Json = new() { IgnoreReadOnlyProperties = true };

    private AddressBook? _current;

    public static AddressBookStore Default { get; } = new(Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelFileSplitter", "ksiazka_adresowa.json"));

    public AddressBook Current => _current ??= Read();

    /// <summary>Wczytuje plik CSV i zastępuje nim poprzednią książkę. Gdy plik się nie nadaje, poprzednia zostaje.</summary>
    public AddressBook Load(string csv, DateTime now)
    {
        AddressBook book = AddressBook.ReadCsv(csv, now);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, JsonSerializer.Serialize(new Saved(book.LoadedAt, book.Entries.ToList()), Json));
        return _current = book;
    }

    private AddressBook Read()
    {
        try
        {
            if (!File.Exists(path) || JsonSerializer.Deserialize<Saved>(File.ReadAllText(path), Json) is not { Entries: not null } saved)
                return AddressBook.Empty;
            return new AddressBook(saved.LoadedAt, saved.Entries);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or JsonException)
        {
            return AddressBook.Empty;
        }
    }
}

/// <summary>Pole z adresami, w którym może być ich kilka: podpowiedzi dotyczą tego, przy którym stoi kursor.</summary>
public static class AddressTyping
{
    private static readonly char[] Separators = [';', ','];

    /// <param name="recipient">Czyj to plik. Dopóki nic nie wpisano, podpowiedzi są według tej nazwy.</param>
    public static List<AddressBookEntry> Suggest(AddressBook book, string text, int caret, string recipient)
    {
        if (text.Trim().Length == 0) return book.Suggest(recipient);

        (int start, int end) = PartAt(text, caret);
        string typed = text[start..end].Trim();
        List<AddressBookEntry> found = book.Suggest(typed);

        // Gotowy adres nie potrzebuje podpowiedzi.
        return found.Any(entry => string.Equals(entry.Address, typed, StringComparison.OrdinalIgnoreCase)) ? [] : found;
    }

    /// <summary>Wstawia wybrany adres w miejsce tego, co wpisano przy kursorze.</summary>
    public static (string Text, int Caret) Insert(string text, int caret, string address)
    {
        (int start, int end) = PartAt(text, caret);
        string before = text[..start] + (start > 0 ? " " : "") + address;
        return (before + text[end..], before.Length);
    }

    private static (int Start, int End) PartAt(string text, int caret)
    {
        caret = Math.Clamp(caret, 0, text.Length);
        int start = caret == 0 ? 0 : text.LastIndexOfAny(Separators, caret - 1) + 1;
        int end = text.IndexOfAny(Separators, caret);
        return (start, end < 0 ? text.Length : end);
    }
}
