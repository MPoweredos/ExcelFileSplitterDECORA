using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>Adresy odbiorców wpisane z góry, jeszcze przed podziałem.</summary>
public partial class StepMail : UserControl, IWizardStep
{
    private readonly IWizardHost _host;

    public StepMail(IWizardHost host)
    {
        _host = host;
        InitializeComponent();
    }

    public string Title => "Maile";

    public async Task EnterAsync()
    {
        // Najpierw to, co jest w ustawieniach: gdyby odczyt się nie udał, zapis nie może skasować treści ani adresów.
        Edytor.Show(_host.State.Config.Mail, [], filesReady: false);
        try
        {
            foreach (PassDraft draft in _host.State.Drafts)
            {
                await DraftData.ReadKeysAsync(_host, draft);
                if (draft.Pass.Rule is { HasCollective: true } && draft.GroupingOfRule is null)
                    await DraftData.FindGroupingsAsync(_host, draft);
            }
        }
        finally
        {
            List<MailFile> files = _host.State.PlannedMailFiles();
            BrakPlikow.Visibility = files.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            Edytor.Show(_host.State.Config.Mail, files, filesReady: false);
        }
    }

    public void Flush() => Edytor.Save(_host.State.Config.Mail);

    public Task<string?> LeaveAsync()
    {
        Flush();
        List<string> wrong = Edytor.WrongAddresses();
        return Task.FromResult(wrong.Count == 0 ? null : $"Popraw albo skasuj adres: {string.Join("; ", wrong)}.");
    }
}
