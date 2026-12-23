using System.Text;
using System.Text.RegularExpressions;
using ExcelFileSplitter.Core;
using ExcelFileSplitter.Interop;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class MailTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"efs-maile-{Guid.NewGuid():N}");

    public MailTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private string Attachment(string name = "Raport_Łucja.xlsx", int bytes = 200_000)
    {
        string path = Path.Combine(_folder, name);
        var content = new byte[bytes];
        new Random(1).NextBytes(content);
        File.WriteAllBytes(path, content);
        return path;
    }

    private sealed record Checked(bool Ok, Completeness? Completeness = null) : IVerificationResult
    {
        public string Summary() => "";
    }

    private static SplitOutcome Outcome(string path, IVerificationResult? check, string? error = null) => new(
        new Recipient(Path.GetFileNameWithoutExtension(path), [SplitKey.Of("Anna")], ["Raport"]), path, TimeSpan.Zero, check, error);

    [Fact]
    public void Maile_dostaja_tylko_pliki_ktore_przeszly_kontrole()
    {
        string good = Attachment("dobry.xlsx", 10), rejected = Attachment("zly_NIE_WYSYŁAĆ.xlsx", 10), unchecked_ = Attachment("bez.xlsx", 10);

        List<MailFile> files = MailFile.From(
        [
            Outcome(good, new Checked(true)),
            Outcome(rejected, new Checked(false)),
            Outcome(unchecked_, null),
            Outcome(Attachment("blad.xlsx", 10), new Checked(true), "Excel przestał odpowiadać"),
            Outcome(Path.Combine(_folder, "nie-ma-go.xlsx"), new Checked(true)),
        ]);

        Assert.Equal("dobry", Assert.Single(files).Recipient);
    }

    [Fact]
    public void Plik_zmieniony_po_kontroli_nie_nadaje_sie_do_wyslania()
    {
        string path = Attachment("dobry.xlsx", 10);
        MailFile file = Assert.Single(MailFile.From([Outcome(path, new Checked(true))]));
        Assert.Null(file.WhyChanged());

        File.AppendAllText(path, "x");
        Assert.Contains("zmienił się", file.WhyChanged());

        File.Delete(path);
        Assert.Contains("już nie ma", file.WhyChanged());
    }

    [Fact]
    public void Adresy_sa_dopasowane_po_nazwie_odbiorcy_bez_wielkosci_liter()
    {
        var options = new MailOptions { Addresses = { ["ANNA KOWALSKA"] = "anna@firma.pl" } };
        Assert.Equal("anna@firma.pl", options.AddressOf("Anna Kowalska"));
        Assert.Equal("", options.AddressOf("Anna"));

        options.SetAddress("Anna Kowalska", " nowy@firma.pl ");
        Assert.Equal(("Anna Kowalska", "nowy@firma.pl"), options.Addresses.Select(entry => (entry.Key, entry.Value)).Single());

        options.SetAddress("anna kowalska", "");
        Assert.Empty(options.Addresses);
    }

    [Fact]
    public void Adresy_i_tresc_zapisuja_sie_w_ustawieniach_a_starsze_ustawienia_maja_domyslne()
    {
        string path = Path.Combine(_folder, "config.json");
        var config = new SplitConfig();
        config.Mail.SetAddress("Łucja", "lucja@firma.pl");
        config.Save(path);
        Assert.Equal("lucja@firma.pl", SplitConfig.Load(path).Mail.AddressOf("Łucja"));

        File.WriteAllText(path, "{ \"Mail\": null }");
        Assert.Equal(MailOptions.DefaultSubject, SplitConfig.Load(path).Mail.Subject);
        File.WriteAllText(path, "{ \"Mail\": { \"Addresses\": null } }");
        Assert.Equal("", SplitConfig.Load(path).Mail.AddressOf("Łucja"));
    }

    [Theory]
    [InlineData("anna@firma.pl", null)]
    [InlineData("anna@firma.pl; piotr@firma.pl", null)]
    [InlineData("", "brak adresu")]
    [InlineData(" ; ", "brak adresu")]
    [InlineData("anna.firma.pl", "to nie jest poprawny adres: anna.firma.pl")]
    [InlineData("anna@firma", "to nie jest poprawny adres: anna@firma")]
    [InlineData("anna@firma.pl; piotr@", "to nie jest poprawny adres: piotr@")]
    [InlineData("Anna <anna@firma.pl>", "to nie jest poprawny adres: Anna <anna@firma.pl>")]
    public void Zly_adres_jest_wykrywany_przed_zalozeniem_maila(string addresses, string? problem) =>
        Assert.Equal(problem, MailAddresses.Problem(addresses));

    [Fact]
    public void Uwagi_ostrzegaja_przed_wspolnym_adresem_plikiem_zbiorczym_brakami_i_duzym_zalacznikiem()
    {
        var file = new MailFile("Anna", "a.xlsx", People: 3, Bytes: 30 * 1024 * 1024, DateTime.UtcNow, ["fact ma 48 wierszy"]);

        List<string> notes = MailAddresses.Notes(
            file, "szef@firma.pl", [("Anna", "szef@firma.pl"), ("Piotr", "SZEF@firma.pl; piotr@firma.pl"), ("Zofia", "zofia@firma.pl")]);

        Assert.Equal(4, notes.Count);
        Assert.Contains("ten sam adres dostanie też: Piotr", notes);
        Assert.Contains("plik zbiorczy, dane 3 odbiorców", notes);
        Assert.Contains(notes, note => note.Contains("30 MB"));

        Assert.Empty(MailAddresses.Notes(file with { People = 1, Bytes = 10, Doubts = [] }, "", [("Anna", ""), ("Piotr", "")]));
    }

    [Fact]
    public void Adresy_wklejone_z_Excela_trafiaja_do_wlasciwych_osob_a_reszta_jest_wypisana()
    {
        PastedAddresses pasted = PastedAddresses.Read(
            "Odbiorca\tMail\r\nanna kowalska\tanna@firma.pl\r\npiotr@firma.pl\tPiotr\r\nPiotr\tpiotr2@firma.pl\r\nKtoś Inny\tinny@firma.pl\r\n\r\n",
            ["Anna Kowalska", "Piotr", "Zofia"]);

        Assert.Equal("anna@firma.pl", pasted.Matched["Anna Kowalska"]);
        Assert.Equal("piotr@firma.pl; piotr2@firma.pl", pasted.Matched["Piotr"]);
        Assert.Equal(2, pasted.Matched.Count);
        Assert.Equal("Ktoś Inny inny@firma.pl", Assert.Single(pasted.NotMatched));
    }

    private MailDraft Draft(string? attachment = null, string subject = "{raport} - {value} ({data})") => MailDraft.For(
        new MailFile("Łucja Żak", attachment ?? Attachment(), 1, 1, DateTime.UtcNow, []), "lucja@firma.pl; biuro@firma.pl",
        new MailOptions { Subject = subject, Body = "Dzień dobry,\n\nplik {plik} & reszta <b>", Cc = "szef@firma.pl" },
        "Sprzedaż", new DateTime(2026, 12, 23));

    [Fact]
    public void Znaczniki_w_temacie_i_tresci_sa_zamieniane()
    {
        MailDraft draft = Draft();

        Assert.Equal("Sprzedaż - Łucja Żak (23.12.2026)", draft.Subject);
        Assert.Contains("plik Raport_Łucja.xlsx", draft.Body);
        Assert.Equal(["lucja@firma.pl", "biuro@firma.pl"], draft.To);
    }

    [Fact]
    public void Temat_nie_moze_dopisac_do_maila_wlasnego_naglowka() =>
        Assert.Equal("Raport Bcc: ktos@obcy.pl", Draft(subject: "Raport\r\nBcc: ktos@obcy.pl").Subject);

    [Fact]
    public void Plik_eml_ma_caly_zalacznik_i_polskie_litery()
    {
        string attachment = Attachment();
        using var output = new MemoryStream();
        EmlFile.Write(Draft(attachment), output);
        string eml = Encoding.ASCII.GetString(output.ToArray());

        Assert.StartsWith("X-Unsent: 1\r\nTo: lucja@firma.pl,\r\n biuro@firma.pl\r\nCc: szef@firma.pl\r\n", eml);
        Assert.All(eml.Split("\r\n"), line => Assert.True(line.Length <= 200, line));

        string subject = Regex.Match(eml, "Subject: (.*?)\r\nMIME", RegexOptions.Singleline).Groups[1].Value;
        Assert.Equal("Sprzedaż - Łucja Żak (23.12.2026)", string.Concat(Regex.Matches(subject, @"=\?utf-8\?B\?(.*?)\?=")
            .Select(word => Encoding.UTF8.GetString(Convert.FromBase64String(word.Groups[1].Value)))));

        string[] parts = eml.Split(Regex.Match(eml, "boundary=\"(.*?)\"").Groups[1].Value);
        Assert.Contains("filename*=utf-8''Raport_%C5%81ucja.xlsx", parts[3]);
        string base64 = parts[3][(parts[3].IndexOf("\r\n\r\n", StringComparison.Ordinal) + 4)..^2];
        Assert.Equal(File.ReadAllBytes(attachment), Convert.FromBase64String(base64));

        string body = Encoding.UTF8.GetString(Convert.FromBase64String(
            parts[2][(parts[2].IndexOf("\r\n\r\n", StringComparison.Ordinal) + 4)..^2]));
        Assert.Contains("&amp; reszta &lt;b&gt;", body);
        Assert.Contains("Dzie&#324; dobry,<br>".Replace("&#324;", "ń"), body);
    }

    [Fact]
    public void Dlugi_naglowek_jest_dzielony_miedzy_literami()
    {
        string text = string.Concat(Enumerable.Repeat("zażółć gęślą jaźń 😀 ", 10));

        List<string> words = EmlFile.EncodedWords(text).Split("\r\n ").ToList();

        Assert.True(words.Count > 1);
        Assert.All(words, word => Assert.True(word.Length <= 75));
        Assert.Equal(text, string.Concat(words.Select(word => Encoding.UTF8.GetString(Convert.FromBase64String(word[10..^2])))));
        Assert.Equal("Raport 2026", EmlFile.EncodedWords("Raport 2026"));
    }

    [Fact]
    public void Maile_z_kazdego_podzialu_maja_osobny_folder_i_zaden_nie_nadpisuje_drugiego()
    {
        MailDraft draft = Draft();
        string folder = EmlFile.SaveAll([draft, draft], _folder, new DateTime(2026, 12, 23, 14, 5, 0));

        Assert.Equal(["Raport_Łucja (2).eml", "Raport_Łucja.eml"], Directory.EnumerateFiles(folder).Select(Path.GetFileName).Order());
        Assert.NotEqual(folder, EmlFile.SaveAll([draft], _folder, new DateTime(2026, 12, 23, 14, 6, 0)));
    }

    [Fact]
    public void Tresc_trafia_przed_podpis_z_Outlooka()
    {
        Assert.Equal("<html><BODY lang=PL>TREŚĆ<p>podpis</p></body></html>",
            OutlookDrafts.PutBefore("<html><BODY lang=PL><p>podpis</p></body></html>", "TREŚĆ"));
        Assert.Contains("TREŚĆ", OutlookDrafts.PutBefore("", "TREŚĆ"));
    }
}
