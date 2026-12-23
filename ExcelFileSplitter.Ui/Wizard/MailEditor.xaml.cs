using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelFileSplitter.Core;
using Microsoft.Win32;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>Treść maili i adresy plików. To samo w kroku kreatora i w oknie po podziale.</summary>
public partial class MailEditor : UserControl
{
    private List<MailRow> _rows = [];
    private bool _filesReady;

    public MailEditor() => InitializeComponent();

    public IReadOnlyList<MailRow> Rows => _rows;

    /// <param name="filesReady">Pliki już powstały, więc można wybrać, które wysłać. W kreatorze adres jest nieobowiązkowy.</param>
    public void Show(MailOptions options, IEnumerable<MailFile> files, bool filesReady)
    {
        PoleTemat.Text = options.Subject;
        PoleTresc.Text = options.Body;
        PoleDw.Text = options.Cc;

        _filesReady = filesReady;
        Tresc.IsExpanded = filesReady;
        KolumnaPtaszka.Width = new GridLength(filesReady ? 26 : 0);

        _rows = files.Select(file => new MailRow(file, options.AddressOf(file.Recipient), filesReady)).ToList();
        foreach (MailRow row in _rows) row.AddressChanged += AddressChanged;
        ShowNotes();
        ShowBook();
        Lista.ItemsSource = _rows;
    }

    /// <summary>Zapisuje treść i adresy. Adresy osób, których plików tu nie ma, zostają w ustawieniach.</summary>
    public void Save(MailOptions options)
    {
        AddressBox.CommitFocused();
        options.Subject = PoleTemat.Text.Trim();
        options.Body = PoleTresc.Text;
        options.Cc = PoleDw.Text.Trim();
        foreach (MailRow row in _rows) options.SetAddress(row.Recipient, row.Address);
    }

    /// <summary>Wpisane, ale niepoprawne adresy.</summary>
    public List<string> WrongAddresses()
    {
        List<string> wrong = _rows
            .Where(row => row.Address.Length > 0 && MailAddresses.Problem(row.Address) is not null)
            .Select(row => $"{row.Recipient} - {MailAddresses.Problem(row.Address)}")
            .ToList();
        if (PoleDw.Text.Trim().Length > 0 && MailAddresses.Problem(PoleDw.Text) is { } cc) wrong.Insert(0, $"do wiadomości - {cc}");
        return wrong;
    }

    private void AddressChanged(MailRow changed)
    {
        // Przy kilku podziałach ta sama osoba może mieć kilka plików, a adres ma jeden.
        foreach (MailRow row in _rows.Where(row => MailAddresses.SameName(row.Recipient, changed.Recipient))) row.Address = changed.Address;
        ShowNotes();
    }

    private void ShowNotes()
    {
        var all = _rows.Select(row => (row.Recipient, row.Address)).ToList();
        foreach (MailRow row in _rows)
        {
            string? problem = MailAddresses.Problem(row.Address);
            bool wrong = problem is not null && row.Address.Length > 0;

            List<string> notes = MailAddresses.Notes(row.File, row.Address, all, AddressBookStore.Default.Current);
            if (wrong || (problem is not null && _filesReady)) notes.Insert(0, problem!);
            row.ShowNotes(string.Join("; ", notes), wrong);
        }
    }

    private void ShowBook()
    {
        AddressBook book = AddressBookStore.Default.Current;
        Say(book.Entries.Count > 0
            ? $"Książka adresowa: {book.Entries.Count} adresów, wczytana {book.LoadedAt:dd.MM.yyyy}. Zacznij pisać imię, nazwisko albo adres."
            : "Wczytaj książkę adresową, a program będzie podpowiadał adresy.");
    }

    private void Say(string text, bool problem = false)
    {
        Stan.Text = text;
        Stan.Foreground = problem ? Brushes.Firebrick : Brushes.DimGray;
    }

    private void Ksiazka_Click(object sender, RoutedEventArgs e)
    {
        var picker = new OpenFileDialog
        {
            Title = "Wczytaj książkę adresową",
            Filter = "Lista użytkowników (*.csv)|*.csv|Wszystkie pliki|*.*",
            CheckFileExists = true,
        };
        if (picker.ShowDialog() != true) return;

        try
        {
            AddressBookStore.Default.Load(picker.FileName, DateTime.Now);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidDataException)
        {
            Say($"Nie udało się wczytać książki adresowej: {exception.Message.Trim()}", problem: true);
            return;
        }
        ShowBook();
        ShowNotes();
    }

    private void Wklej_Click(object sender, RoutedEventArgs e)
    {
        string text;
        try
        {
            text = Clipboard.GetText();
        }
        catch (COMException)
        {
            Say("Schowek jest teraz zajęty przez inny program - spróbuj jeszcze raz.", problem: true);
            return;
        }

        PastedAddresses pasted = PastedAddresses.Read(text, _rows.Select(row => row.Recipient).ToList());
        if (pasted.Matched.Count == 0 && pasted.NotMatched.Count == 0)
        {
            Say("W schowku nie ma adresów. Skopiuj w Excelu dwie kolumny: nazwę odbiorcy i adres.", problem: true);
            return;
        }

        foreach (MailRow row in _rows)
            if (pasted.Matched.TryGetValue(row.Recipient, out string? address)) row.Address = address;

        Say($"Wstawione adresy: {pasted.Matched.Count}." +
            (pasted.NotMatched.Count > 0
                ? $" Pominięte, bo nazwa nie pasuje do żadnego pliku ({pasted.NotMatched.Count}): " +
                  string.Join("; ", pasted.NotMatched.Take(5)) + (pasted.NotMatched.Count > 5 ? "..." : "")
                : ""),
            problem: pasted.NotMatched.Count > 0);
    }

    /// <summary>Lista podpowiedzi nie jedzie razem z polem, więc przy przewijaniu się chowa.</summary>
    private void Przewijanie_ScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        if (!ReferenceEquals(e.OriginalSource, Przewijanie) || e.VerticalChange == 0) return;
        AddressBox.CloseFocused();
    }
}
