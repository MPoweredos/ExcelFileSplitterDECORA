using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelFileSplitter.Core;

namespace ExcelFileSplitter.Ui.Wizard;

/// <summary>
/// Pole na jeden albo kilka adresów, z podpowiedziami z książki adresowej. Strzałki wybierają, Enter i kliknięcie wstawiają,
/// Esc chowa listę. Program sam niczego nie wpisuje.
/// </summary>
public partial class AddressBox : UserControl
{
    public static readonly DependencyProperty TextProperty = DependencyProperty.Register(
        nameof(Text), typeof(string), typeof(AddressBox),
        new FrameworkPropertyMetadata("", FrameworkPropertyMetadataOptions.BindsTwoWayByDefault, (box, _) => ((AddressBox)box).ShowText()));

    public static readonly DependencyProperty RecipientProperty = DependencyProperty.Register(
        nameof(Recipient), typeof(string), typeof(AddressBox), new PropertyMetadata(""));

    private bool _filling;

    public AddressBox()
    {
        InitializeComponent();
        Pole.Tag = this;
        Unloaded += (_, _) => CloseSuggestions();
    }

    public string Text
    {
        get => (string)GetValue(TextProperty);
        set => SetValue(TextProperty, value);
    }

    /// <summary>Czyj to plik - puste pole podpowiada osoby o tej nazwie.</summary>
    public string Recipient
    {
        get => (string)GetValue(RecipientProperty);
        set => SetValue(RecipientProperty, value);
    }

    /// <summary>Przekazuje dalej to, co wpisano. Dzieje się samo po wyjściu z pola.</summary>
    public void Commit() => SetCurrentValue(TextProperty, Pole.Text);

    /// <summary>Zatwierdza pole, w którym użytkownik właśnie pisze, np. gdy zamyka okno bez wychodzenia z niego.</summary>
    public static void CommitFocused() => Focused()?.Commit();

    public static void CloseFocused() => Focused()?.CloseSuggestions();

    private static AddressBox? Focused() => (Keyboard.FocusedElement as TextBox)?.Tag as AddressBox;

    private void CloseSuggestions() => Okno.IsOpen = false;

    private void ShowText()
    {
        string text = Text ?? "";
        if (Pole.Text != text) Fill(text, text.Length);
    }

    private void Fill(string text, int caret)
    {
        _filling = true;
        try
        {
            Pole.Text = text;
            Pole.CaretIndex = caret;
        }
        finally
        {
            _filling = false;
        }
    }

    private void Suggest()
    {
        List<AddressBookEntry> found = AddressTyping.Suggest(
            AddressBookStore.Default.Current, Pole.Text, Pole.CaretIndex, Recipient ?? "");
        if (found.Count == 0)
        {
            CloseSuggestions();
            return;
        }

        Propozycje.ItemsSource = found;
        // W pustym polu nic nie jest zaznaczone, żeby sam Enter nie wpisał osoby, której nikt nie wybrał.
        Propozycje.SelectedIndex = Pole.Text.Trim().Length > 0 ? 0 : -1;
        Okno.IsOpen = true;
    }

    private void Pick(AddressBookEntry entry)
    {
        (string text, int caret) = AddressTyping.Insert(Pole.Text, Pole.CaretIndex, entry.Address);
        Fill(text, caret);
        CloseSuggestions();
        Commit();
    }

    private void Pole_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (!_filling && Pole.IsKeyboardFocused) Suggest();
    }

    private void Pole_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (!Okno.IsOpen)
        {
            if (e.Key != Key.Down) return;
            Suggest();
            e.Handled = true;
            return;
        }

        switch (e.Key)
        {
            case Key.Down:
                Move(1);
                break;
            case Key.Up:
                Move(-1);
                break;
            case Key.Enter when Propozycje.SelectedItem is AddressBookEntry chosen:
                Pick(chosen);
                break;
            case Key.Enter or Key.Escape:
                CloseSuggestions();
                break;
            default:
                return;
        }
        e.Handled = true;
    }

    private void Move(int by)
    {
        Propozycje.SelectedIndex = Math.Clamp(Propozycje.SelectedIndex + by, 0, Propozycje.Items.Count - 1);
        Propozycje.ScrollIntoView(Propozycje.SelectedItem);
    }

    private void Propozycje_MouseDown(object sender, MouseButtonEventArgs e)
    {
        object? under = e.OriginalSource switch
        {
            FrameworkElement element => element.DataContext,
            FrameworkContentElement element => element.DataContext,
            _ => null,
        };
        if (under is not AddressBookEntry entry) return;

        Pick(entry);
        e.Handled = true;
    }

    private void Pole_GotKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        if (Pole.Text.Trim().Length > 0) return;

        // Lista otwiera się dopiero, gdy okno skończy przewijać do tego pola - inaczej zostałaby w starym miejscu.
        Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, () =>
        {
            if (Pole.IsKeyboardFocused && Pole.Text.Trim().Length == 0) Suggest();
        });
    }

    private void Pole_LostKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        CloseSuggestions();
        Commit();
    }
}
