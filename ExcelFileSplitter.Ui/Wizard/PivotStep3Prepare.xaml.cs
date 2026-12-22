using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Ui.Engine;

namespace ExcelFileSplitter.Ui.Wizard;

public partial class PivotStep3Prepare : UserControl, IWizardStep
{
    private readonly IWizardHost _host;

    public PivotStep3Prepare(IWizardHost host)
    {
        _host = host;
        InitializeComponent();
        ListaLogu.ItemsSource = _host.LogLines;
    }

    public string Title => "Przygotowanie";

    public Task EnterAsync()
    {
        Wynik.Text = "";
        ShowState();
        return Task.CompletedTask;
    }

    public void Flush() { }

    public Task<string?> LeaveAsync()
    {
        SplitConfig config = _host.State.Config;

        if (!File.Exists(config.PreparedWorkbookPath()))
            return Task.FromResult<string?>(
                "Nie ma jeszcze skoroszytu roboczego - kliknij \"Przygotuj skoroszyt\". " +
                "Bez niego dalsze etapy pracowałyby na nieprzygotowanym raporcie.");

        if (MatchesSettings(config) == false)
            return Task.FromResult<string?>(
                "Skoroszyt roboczy ma inne filtry niż wybrane w poprzednim kroku - kliknij \"Przygotuj ponownie\". " +
                "O zawartości plików decydują filtry z tego skoroszytu.");

        return Task.FromResult<string?>(null);
    }

    private void ShowState()
    {
        SplitConfig config = _host.State.Config;
        string prepared = config.PreparedWorkbookPath();
        bool exists = File.Exists(prepared);

        OpisZrodla.Text = $"Źródło: {config.SourceWorkbook}";
        OpisRoboczego.Text = $"Skoroszyt roboczy: {prepared}" +
                             (exists
                                 ? $"   (istnieje, z {File.GetLastWriteTime(prepared):yyyy-MM-dd HH:mm})"
                                 : "   (jeszcze nie istnieje)");

        string? reason = !exists ? null
            : MatchesSettings(config) == false ? "Skoroszyt roboczy ma inne filtry niż wybrane w poprzednim kroku - przygotuj go ponownie."
            : File.GetLastWriteTimeUtc(prepared) < File.GetLastWriteTimeUtc(config.SourceWorkbook)
                ? "Raport był zapisywany po przygotowaniu skoroszytu roboczego. Jeśli coś się w nim zmieniło, przygotuj go ponownie."
                : null;
        Uwaga.Text = reason ?? "";
        Uwaga.Visibility = reason is null ? Visibility.Collapsed : Visibility.Visible;

        PrzyciskPrzygotuj.Content = exists ? "Przygotuj ponownie" : "Przygotuj skoroszyt";
    }

    /// <summary>Null = z pliku nie da się tego odczytać; wtedy sprawdzi to Excel w podsumowaniu.</summary>
    private static bool? MatchesSettings(SplitConfig config)
    {
        try
        {
            return WorkbookPreparer.FileMatchesSettings(config.PreparedWorkbookPath(), config);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidDataException
                                              or FormatException or System.Xml.XmlException)
        {
            return null;
        }
    }

    private async void Przygotuj_Click(object sender, RoutedEventArgs e)
    {
        SplitConfig config = _host.State.Config;
        PrzyciskPrzygotuj.IsEnabled = false;
        Wynik.Text = "";

        try
        {
            string prepared = await _host.RunAsync(
                "Przygotowuję skoroszyt - kopiowanie i wstrzykiwanie filtrów w kod M",
                (workspace, reporter) => workspace.Prepare(config, reporter),
                lockContent: false);

            Wynik.Text = $"Gotowe: {Path.GetFileName(prepared)}";
            Wynik.Foreground = Brushes.DarkGreen;
        }
        catch (Exception ex)
        {
            Wynik.Text = $"Nie udało się przygotować skoroszytu: {ex.Message}";
            Wynik.Foreground = Brushes.Firebrick;
            _host.Log(new ProgressLine(ProgressKind.Warning, ex.Message));
        }
        finally
        {
            PrzyciskPrzygotuj.IsEnabled = true;
            ShowState();
        }
    }
}
