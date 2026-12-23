using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;
using System.Windows;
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
    private readonly string _outputFolder;
    private bool _working;

    /// <param name="alreadyDrafted">Pliki, dla których szkic już powstał. Wspólne dla kolejnych otwarć okna po tym samym podziale.</param>
    public MailWindow(IWizardHost host, IReadOnlyList<MailFile> files, HashSet<string> alreadyDrafted)
    {
        _host = host;
        _alreadyDrafted = alreadyDrafted;
        _outputFolder = Path.GetFullPath(Path.GetDirectoryName(files[0].Path)!);
        InitializeComponent();
        Edytor.Show(_host.State.Config.Mail, files, filesReady: true);
    }

    /// <summary>Szkice do zrobienia; null = coś trzeba najpierw poprawić albo użytkownik się rozmyślił.</summary>
    private List<MailDraft>? DraftsToMake()
    {
        MailOptions options = _host.State.Config.Mail;
        Edytor.Save(options);
        List<MailRow> chosen = Edytor.Rows.Where(row => row.Selected).ToList();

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
        Przyciski.IsEnabled = Edytor.IsEnabled = false;
        Show($"{what}...", ok: true);
        try
        {
            List<string> made = await _host.RunAsync(what, (_, reporter) => make(drafts, reporter), lockContent: false);
            foreach (MailRow row in Edytor.Rows.Where(row => row.Selected && made.Contains(row.Recipient))) _alreadyDrafted.Add(row.File.Path);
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
            Przyciski.IsEnabled = Edytor.IsEnabled = true;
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
        Edytor.Save(_host.State.Config.Mail);
        _host.BackUpSettings();
    }
}
