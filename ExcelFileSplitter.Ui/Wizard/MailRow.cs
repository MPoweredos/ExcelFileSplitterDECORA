using System.ComponentModel;
using System.Windows;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>Jeden plik i adres, na który ma trafić.</summary>
public sealed class MailRow(MailFile file, string address, bool canChoose) : INotifyPropertyChanged
{
    private string _address = address.Trim();
    private bool _selected = canChoose && Ready(file, address);

    public MailFile File { get; } = file;

    public string Recipient => File.Recipient;

    public string FileName => Path.GetFileName(File.Path);

    /// <summary>Ptaszek jest tylko przy gotowych plikach. Przed podziałem nie ma jeszcze czego wysyłać.</summary>
    public Visibility ChoiceVisibility => canChoose ? Visibility.Visible : Visibility.Collapsed;

    public string Notes { get; private set; } = "";

    public string NotesColor { get; private set; } = "#8A5300";

    public string Address
    {
        get => _address;
        set
        {
            string trimmed = (value ?? "").Trim();
            if (_address == trimmed) return;

            bool hadNone = _address.Length == 0;
            _address = trimmed;
            Changed(nameof(Address));

            // Kto właśnie dostał poprawny adres, ma dostać też maila, chyba że plik wymaga sprawdzenia.
            if (hadNone && canChoose && Ready(File, _address)) Selected = true;
            AddressChanged?.Invoke(this);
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

    public event Action<MailRow>? AddressChanged;

    public event PropertyChangedEventHandler? PropertyChanged;

    private static bool Ready(MailFile file, string address) => MailAddresses.Problem(address) is null && file.Doubts.Count == 0;

    private void Changed(string property) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(property));
}
