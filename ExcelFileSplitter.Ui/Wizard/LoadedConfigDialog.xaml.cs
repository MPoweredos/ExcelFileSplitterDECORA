using System.IO;
using System.Windows;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

public partial class LoadedConfigDialog : Window
{
    public LoadedConfigDialog(SplitConfig config, string configPath, bool isBackup)
    {
        InitializeComponent();

        string source = config.SourceWorkbook.Length > 0 ? config.SourceWorkbook : "(nie wskazano pliku źródłowego)";
        OpisPliku.Text = (isBackup ? "Kopia z poprzedniego podziału: " : "") + $"{Path.GetFileName(configPath)}\n" +
                         $"Plik do podziału: {source}\n" +
                         $"Podział według: {(config.SplitColumnNames.Count > 0 ? string.Join(" + ", config.SplitColumnNames) : "(nie wskazano)")}";

        PanelKontroli.Visibility = config.Mode == SplitMode.Worksheet ? Visibility.Visible : Visibility.Collapsed;
        OstrzezenieKontroli.Visibility = config.Worksheet.DeleteEntireRow ? Visibility.Visible : Visibility.Collapsed;
    }

    /// <summary>Użytkownik chce od razu do ostatniego kroku.</summary>
    public bool SkipFileReview { get; private set; }

    public bool SkipReadinessCheck => PomijajKontrole.IsChecked == true;

    private void Ostatni_Click(object sender, RoutedEventArgs e)
    {
        SkipFileReview = true;
        DialogResult = true;
    }

    private void Przejrzyj_Click(object sender, RoutedEventArgs e) => DialogResult = true;

    private void Anuluj_Click(object sender, RoutedEventArgs e) => DialogResult = false;
}
