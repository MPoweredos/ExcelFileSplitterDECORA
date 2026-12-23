using System.IO;
using System.Windows;
using System.Windows.Controls;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>Pojawia się, gdy duży raport albo któryś folder jest na dysku sieciowym.</summary>
public partial class LocalCopyNote : UserControl
{
    private SplitConfig? _config;

    public LocalCopyNote() => InitializeComponent();

    public async void Show(SplitConfig config, string source, params string[] folders)
    {
        _config = config;
        int over = config.LocalCopyOverMegabytes > 0 ? config.LocalCopyOverMegabytes : LocalWork.DefaultMegabytes;
        string[] paths = [source, .. folders];

        // Dysk sieciowy, którego akurat nie ma, potrafi odpowiadać kilkanaście sekund - okno nie może na to czekać.
        (bool applies, long size) = await Task.Run(() => (paths.Any(LocalWork.Default.IsRemote) && SizeOf(source) >= over * 1048576L, SizeOf(source)));

        PolePracujLokalnie.IsChecked = config.LocalCopyOverMegabytes > 0;
        Ramka.Visibility = applies ? Visibility.Visible : Visibility.Collapsed;
        Opis.Text = $"Raport ma {size / 1048576.0:N0} MB, a program korzysta z dysku sieciowego. Z kopią lokalną raport i każdy " +
                    "gotowy plik idą przez sieć tylko raz. Kopia znika po zamknięciu programu. Odznacz, jeśli zapytania w " +
                    "raporcie szukają plików źródłowych względem miejsca, w którym leży raport.";
    }

    private static long SizeOf(string path)
    {
        try
        {
            return File.Exists(path) ? new FileInfo(path).Length : 0;
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException
                                              or NotSupportedException)
        {
            return 0;
        }
    }

    private void Pracuj_Click(object sender, RoutedEventArgs e)
    {
        if (_config is not null)
            _config.LocalCopyOverMegabytes = PolePracujLokalnie.IsChecked == true ? LocalWork.DefaultMegabytes : 0;
    }
}
