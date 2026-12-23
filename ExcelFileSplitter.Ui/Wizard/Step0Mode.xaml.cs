using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

public partial class Step0Mode : UserControl, IWizardStep
{
    private readonly IWizardHost _host;

    public Step0Mode(IWizardHost host)
    {
        _host = host;
        InitializeComponent();
    }

    public string Title => "Rodzaj pliku";

    public Task EnterAsync()
    {
        bool pivot = _host.State.Config.Mode == SplitMode.PowerPivot;
        TrybModelu.IsChecked = pivot;
        TrybZwykly.IsChecked = !pivot;

        List<SavedSettings> recent = SettingsBackup.Default.Recent(5);
        ListaOstatnich.ItemsSource = recent;
        PanelOstatnich.Visibility = recent.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        return Task.CompletedTask;
    }

    private async void Uzyj_Click(object sender, RoutedEventArgs e)
    {
        if ((sender as FrameworkElement)?.Tag is string path) await _host.LoadSettingsAsync(path, isBackup: true);
    }

    public void Flush() => _host.State.Config.Mode = Chosen();

    public Task<string?> LeaveAsync()
    {
        _host.StartMode(Chosen());
        return Task.FromResult<string?>(null);
    }

    private SplitMode Chosen() => TrybModelu.IsChecked == true ? SplitMode.PowerPivot : SplitMode.Worksheet;
}
