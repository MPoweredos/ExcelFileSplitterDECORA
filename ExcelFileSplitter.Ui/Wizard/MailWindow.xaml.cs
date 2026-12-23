using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Interop;
using ExcelFileSplitter.Ui.Engine;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>Szkice maili dla plików, które przeszły kontrolę w ostatnim podziale.</summary>
public partial class MailWindow : Window
{
    private readonly IWizardHost _host;
    private readonly HashSet<string> _alreadyDrafted;
    private readonly List<MailRow> _rows;
    private readonly string _outputFolder;
    private bool _working;

    /// <param name="alreadyDrafted">Pliki, dla których szkic już powstał. Wspólne dla kolejnych otwarć okna po tym samym podziale.</param>
    public MailWindow(IWizardHost host, IReadOnlyList<MailFile> files, HashSet<string> alreadyDrafted)
    {
        _host = host;
        _alreadyDrafted = alreadyDrafted;
        InitializeComponent();

        MailOptions options = _host.State.Config.Mail;
        PoleTemat.Text = options.Subject;
        PoleTresc.Text = options.Body;
        PoleDw.Text = options.Cc;

        _outputFolder = Path.GetFullPath(Path.GetDirectoryName(files[0].Path)!);
        _rows = files.Select(file => new MailRow(file, options.AddressOf(file.Recipient))).ToList();
        foreach (MailRow row in _rows)
        {
            row.AddressChanged += () => AddressChanged(row);
            row.Selected = MailAddresses.Problem(row.Address) is null && row.File.Doubts.Count == 0;
        }
        ShowNotes();
        Lista.ItemsSource = _rows;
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
            List<string> notes = MailAddresses.Notes(row.File, row.Address, all);
            if (problem is not null) notes.Insert(0, problem);
            row.ShowNotes(string.Join("; ", notes), problem is not null && row.Address.Length > 0);
        }
    }

    private MailOptions Collect()
    {
        // Adres wpisany w polu, z którego nikt jeszcze nie wyszedł, też ma się liczyć.
        (Keyboard.FocusedElement as TextBox)?.GetBindingExpression(TextBox.TextProperty)?.UpdateSource();

        MailOptions options = _host.State.Config.Mail;
        options.Subject = PoleTemat.Text.Trim();
        options.Body = PoleTresc.Text;
        options.Cc = PoleDw.Text.Trim();
        foreach (MailRow row in _rows) options.SetAddress(row.Recipient, row.Address);
        return options;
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
            Show("Schowek jest teraz zajęty przez inny program - spróbuj jeszcze raz.", ok: false);
            return;
        }

        PastedAddresses pasted = PastedAddresses.Read(text, _rows.Select(row => row.Recipient).ToList());
        if (pasted.Matched.Count == 0 && pasted.NotMatched.Count == 0)
        {
            Show("W schowku nie ma adresów. Skopiuj w Excelu dwie kolumny: nazwę odbiorcy i adres.", ok: false);
            return;
        }

        foreach (MailRow row in _rows)
        {
            if (!pasted.Matched.TryGetValue(row.Recipient, out string? address)) continue;
            row.Address = address;
            row.Selected = MailAddresses.Problem(address) is null && row.File.Doubts.Count == 0;
        }

        Show($"Wstawione adresy: {pasted.Matched.Count}." +
             (pasted.NotMatched.Count > 0
                 ? $" Pominięte, bo nazwa nie pasuje do żadnego pliku ({pasted.NotMatched.Count}): " +
                   string.Join("; ", pasted.NotMatched.Take(5)) + (pasted.NotMatched.Count > 5 ? "..." : "")
                 : ""),
            ok: pasted.NotMatched.Count == 0);
    }

    /// <summary>Szkice do zrobienia; null = coś trzeba najpierw poprawić albo użytkownik się rozmyślił.</summary>
    private List<MailDraft>? DraftsToMake()
    {
        MailOptions options = Collect();
        List<MailRow> chosen = _rows.Where(row => row.Selected).ToList();

        if (chosen.Count == 0)
        {
            Show("Zaznacz pliki, dla których mają powstać maile.", ok: false);
            return null;
        }

        List<string> wrong = chosen
            .Select(row => (row.Recipient, Problem: MailAddresses.Problem(row.Address) ?? row.File.WhyChanged()))
            .Where(row => row.Problem is not null)
            .Select(row => $"{row.Recipient} - {row.Problem}")
            .ToList();
        if (options.Cc.Length > 0 && MailAddresses.Problem(options.Cc) is { } cc) wrong.Insert(0, $"do wiadomości - {cc}");
        if (wrong.Count > 0)
        {
            Show($"Popraw albo odznacz: {string.Join("; ", wrong)}.", ok: false);
            return null;
        }

        int again = chosen.Count(row => _alreadyDrafted.Contains(row.File.Path));
        if (again > 0 && MessageBox.Show(
                this, $"Dla {again} z zaznaczonych plików maile już przygotowano. Przygotować je drugi raz?",
                "Przygotuj maile", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            return null;

        _host.BackUpSettings();
        string report = Path.GetFileNameWithoutExtension(_host.State.Config.SourceWorkbook);
        return chosen.Select(row => MailDraft.For(row.File, row.Address, options, report, DateTime.Today)).ToList();
    }

    private async void Outlook_Click(object sender, RoutedEventArgs e) => await MakeAsync(
        "Zakładam szkice w Outlooku",
        (drafts, reporter) => OutlookDrafts.Create(drafts, reporter),
        (made, all) => made.Count == all
            ? $"Gotowe szkice: {made.Count}. Są w Wersjach roboczych w Outlooku - sprawdź adres i załącznik, zanim je wyślesz."
            : $"Powstało {made.Count} z {all} szkiców. Powód jest w logu w głównym oknie.");

    private async void Pliki_Click(object sender, RoutedEventArgs e)
    {
        string folder = "";
        await MakeAsync(
            "Zapisuję maile",
            (drafts, reporter) =>
            {
                folder = EmlFile.SaveAll(drafts, _outputFolder, DateTime.Now);
                reporter.Detail($"maile zapisane w {folder}");
                return drafts.Select(draft => draft.Recipient).ToList();
            },
            (made, _) => $"Gotowe maile: {made.Count}, w folderze {folder}. Otwórz każdy, sprawdź adres i załącznik i wyślij.");

        if (folder.Length == 0) return;
        try
        {
            Process.Start(new ProcessStartInfo(folder) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is Win32Exception or IOException)
        {
            _host.Log(new ProgressLine(ProgressKind.Warning, $"nie udało się otworzyć folderu {folder}: {ex.Message.Trim()}"));
        }
    }

    private async Task MakeAsync(
        string what, Func<List<MailDraft>, IProgressReporter, List<string>> make, Func<List<string>, int, string> describe)
    {
        if (DraftsToMake() is not { } drafts) return;

        _working = true;
        Przyciski.IsEnabled = Tresc.IsEnabled = Lista.IsEnabled = false;
        Show($"{what}...", ok: true);
        try
        {
            List<string> made = await _host.RunAsync(what, (_, reporter) => make(drafts, reporter), lockContent: false);
            foreach (MailRow row in _rows.Where(row => row.Selected && made.Contains(row.Recipient))) _alreadyDrafted.Add(row.File.Path);
            Show(describe(made, drafts.Count), ok: made.Count == drafts.Count);
        }
        catch (Exception ex)
        {
            Show(ex.Message, ok: false);
            _host.Log(new ProgressLine(ProgressKind.Warning, ex.Message));
        }
        finally
        {
            _working = false;
            Przyciski.IsEnabled = Tresc.IsEnabled = Lista.IsEnabled = true;
        }
    }

    private void Show(string text, bool ok)
    {
        Wynik.Text = text;
        Wynik.Foreground = ok ? Brushes.DarkGreen : Brushes.Firebrick;
    }

    private void Zamknij_Click(object sender, RoutedEventArgs e) => Close();

    private void Window_Closing(object? sender, CancelEventArgs e)
    {
        if (_working)
        {
            e.Cancel = true;
            return;
        }

        // Kopia ustawień ma mieć adresy, nawet jeśli żaden mail jeszcze nie powstał.
        Collect();
        _host.BackUpSettings();
    }

    public sealed class MailRow(MailFile file, string address) : INotifyPropertyChanged
    {
        private string _address = address;
        private bool _selected;

        public MailFile File { get; } = file;

        public string Recipient => File.Recipient;

        public string FileName => Path.GetFileName(File.Path);

        public string Notes { get; private set; } = "";

        public string NotesColor { get; private set; } = "#8A5300";

        public string Address
        {
            get => _address;
            set
            {
                if (_address == value.Trim()) return;

                bool hadNone = _address.Length == 0;
                _address = value.Trim();
                Changed(nameof(Address));

                // Kto właśnie dostał poprawny adres, ma dostać też maila, chyba że plik wymaga sprawdzenia.
                if (hadNone && MailAddresses.Problem(_address) is null && File.Doubts.Count == 0) Selected = true;
                AddressChanged?.Invoke();
            }
        }

        public bool Selected
        {
            get => _selected;
            set
            {
                if (_selected == value) return;
                _selected = value;
                Changed(nameof(Selected));
            }
        }

        public void ShowNotes(string notes, bool blocking)
        {
            Notes = notes;
            NotesColor = blocking ? "#B00020" : "#8A5300";
            Changed(nameof(Notes));
            Changed(nameof(NotesColor));
        }

        public event Action? AddressChanged;

        public event PropertyChangedEventHandler? PropertyChanged;

        private void Changed(string property) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(property));
    }
}
