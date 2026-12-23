using System.Text;
using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class AddressBookTests : IDisposable
{
    private const string Header =
        "id,displayName,userPrincipalName,userType,onPremisesSyncEnabled,identities,companyName,creationType,accountEnabled";

    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-adresy-{Guid.NewGuid():N}");

    public AddressBookTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private static string User(string name, string login, bool enabled = true) =>
        $"3f0c,{name},{login},Member,True,\"[{{\"\"signInType\"\":\"\"userPrincipalName\"\",\"\"issuer\"\":\"\"firma.onmicrosoft.com\"\"," +
        $"\"\"issuerAssignedId\"\":\"\"{login}\"\"}}]\",,,{enabled}";

    private string Csv(params string[] lines)
    {
        string path = Path.Combine(_folder, "uzytkownicy.csv");
        File.WriteAllText(path, string.Join("\r\n", lines) + "\r\n", new UTF8Encoding(true));
        return path;
    }

    private AddressBook Book() => AddressBook.ReadCsv(Csv(
        Header,
        User("Łukasz Nowak", "lukasz.nowak@firma.pl"),
        User("Anna Kowalska-Żak", "akowalska@firma.pl"),
        User("Jan Kowalczyk", "jan.kowalczyk@firma.pl"),
        User("[Firma.com] Kontakt", "kontakt@firma.onmicrosoft.com", enabled: false),
        User("Kowal Dawny", "kowal.dawny@firma.pl", enabled: false)), DateTime.Now);

    private static List<string> Adresy(IEnumerable<AddressBookEntry> entries) => entries.Select(entry => entry.Address).ToList();

    [Fact]
    public void Eksport_z_Entra_daje_nazwy_adresy_i_stan_kont()
    {
        AddressBook book = Book();

        Assert.Equal(5, book.Entries.Count);
        Assert.Equal(new AddressBookEntry("Łukasz Nowak", "lukasz.nowak@firma.pl", false), book.Entries[0]);
        Assert.Equal("konto wyłączone, adres techniczny", book.Find("KONTAKT@firma.onmicrosoft.com")!.Note);
        Assert.Equal("", book.Entries[0].Note);
        Assert.Null(book.Find("ktos@firma.pl"));
    }

    [Fact]
    public void Podpowiada_po_poczatku_adresu_imienia_albo_nazwiska_takze_bez_polskich_liter()
    {
        AddressBook book = Book();

        Assert.Equal(["lukasz.nowak@firma.pl"], Adresy(book.Suggest("luk")));
        Assert.Equal(["lukasz.nowak@firma.pl"], Adresy(book.Suggest("ŁUKASZ_NOWAK")));
        Assert.Equal(["lukasz.nowak@firma.pl"], Adresy(book.Suggest("Nowak Łukasz")));
        Assert.Equal(["akowalska@firma.pl"], Adresy(book.Suggest("żak")));
        Assert.Equal(["jan.kowalczyk@firma.pl"], Adresy(book.Suggest("jan kow")));
        Assert.Equal(["jan.kowalczyk@firma.pl"], Adresy(book.Suggest("jan.kowalczyk@f")));
        Assert.Empty(book.Suggest("  "));
        Assert.Empty(book.Suggest("walska"));
    }

    [Fact]
    public void Wylaczone_konta_sa_na_koncu_podpowiedzi()
    {
        Assert.Equal(["akowalska@firma.pl", "jan.kowalczyk@firma.pl", "kowal.dawny@firma.pl"], Adresy(Book().Suggest("kowal")));
        Assert.Equal(2, Book().Suggest("kowal", count: 2).Count);
    }

    [Fact]
    public void Gosc_dostaje_swoj_prawdziwy_adres()
    {
        AddressBook book = AddressBook.ReadCsv(
            Csv(Header, User("Gość", "jan_nowak_klient.com#EXT#@firma.onmicrosoft.com"), User("Zły", "bezpodkreslen#EXT#@firma.onmicrosoft.com")), DateTime.Now);

        Assert.Equal(["jan_nowak@klient.com"], Adresy(book.Entries));
    }

    [Fact]
    public void Kolumna_mail_jest_wazniejsza_od_loginu_a_separator_i_kodowanie_moga_byc_z_Excela()
    {
        string path = Path.Combine(_folder, "excel.csv");
        File.WriteAllBytes(path, CodePagesEncodingProvider.Instance.GetEncoding(1250)!.GetBytes(
            "DisplayName;Mail;UserPrincipalName\r\nŻaneta Łoś;zaneta@firma.pl;zlos@firma.onmicrosoft.com\r\nBez Maila;;bez@firma.pl\r\nNikt;;\r\n"));

        AddressBook book = AddressBook.ReadCsv(path, DateTime.Now);

        Assert.Equal([new("Żaneta Łoś", "zaneta@firma.pl", false), new AddressBookEntry("Bez Maila", "bez@firma.pl", false)], book.Entries);
    }

    [Fact]
    public void Zly_plik_nie_kasuje_poprzedniej_ksiazki()
    {
        string saved = Path.Combine(_folder, "dane", "ksiazka.json");
        var store = new AddressBookStore(saved);
        Assert.Empty(store.Current.Entries);

        store.Load(Csv(Header, User("Anna", "anna@firma.pl")), new DateTime(2026, 12, 23));
        Assert.Contains("userPrincipalName", Assert.Throws<InvalidDataException>(() => store.Load(Csv("a,b", "1,2"), DateTime.Now)).Message);
        Assert.Throws<InvalidDataException>(() => store.Load(Csv(Header), DateTime.Now));

        AddressBook again = new AddressBookStore(saved).Current;
        Assert.Equal((new DateTime(2026, 12, 23), "anna@firma.pl"), (again.LoadedAt, Assert.Single(again.Entries).Address));
        Assert.DoesNotContain("3f0c", File.ReadAllText(saved));

        File.WriteAllText(saved, "{ uszkodzony");
        Assert.Empty(new AddressBookStore(saved).Current.Entries);
    }

    [Fact]
    public void Puste_pole_podpowiada_po_nazwie_odbiorcy_a_gotowy_adres_nic_nie_podpowiada()
    {
        AddressBook book = Book();

        Assert.Equal(["lukasz.nowak@firma.pl"], Adresy(AddressTyping.Suggest(book, "", 0, "ŁUKASZ_NOWAK")));
        Assert.Empty(AddressTyping.Suggest(book, "", 0, "PROFI_TOTAL"));
        Assert.Empty(AddressTyping.Suggest(book, "jan.kowalczyk@firma.pl", 5, "Jan"));
        Assert.Empty(AddressTyping.Suggest(AddressBook.Empty, "jan", 3, "Jan"));
    }

    [Fact]
    public void Przy_kilku_adresach_podpowiedz_dotyczy_tego_przy_kursorze()
    {
        const string text = "szef@firma.pl; luk; inny@firma.pl";
        Assert.Equal(["lukasz.nowak@firma.pl"], Adresy(AddressTyping.Suggest(Book(), text, 18, "Anna")));

        (string filled, int caret) = AddressTyping.Insert(text, 18, "lukasz.nowak@firma.pl");
        Assert.Equal("szef@firma.pl; lukasz.nowak@firma.pl; inny@firma.pl", filled);
        Assert.Equal("szef@firma.pl; lukasz.nowak@firma.pl".Length, caret);

        Assert.Equal(("a@firma.pl", 10), AddressTyping.Insert("luk", 3, "a@firma.pl"));
        Assert.Equal(("a@firma.pl", 10), AddressTyping.Insert("", 0, "a@firma.pl"));
        Assert.Equal(("x@firma.pl; a@firma.pl", 22), AddressTyping.Insert("x@firma.pl;", 11, "a@firma.pl"));
    }

    [Fact]
    public void Uwagi_ostrzegaja_o_adresie_spoza_ksiazki_i_o_wylaczonym_koncie()
    {
        var file = new MailFile("Anna", "a.xlsx", 1, 1, default, []);

        List<string> notes = MailAddresses.Notes(file, "kowal.dawny@firma.pl; literowka@frima.pl", [], Book());

        Assert.Equal(["nie ma w książce adresowej: literowka@frima.pl", "konto jest wyłączone: kowal.dawny@firma.pl"], notes);
        Assert.Empty(MailAddresses.Notes(file, "akowalska@firma.pl", [], Book()));
        Assert.Empty(MailAddresses.Notes(file, "ktos@obcy.pl", [], AddressBook.Empty));
    }
}
