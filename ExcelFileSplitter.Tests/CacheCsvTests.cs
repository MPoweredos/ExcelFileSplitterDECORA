using ExcelFileSplitter.Core;
using Xunit;

namespace ExcelFileSplitter.Tests;

public class CacheCsvTests
{
    private static List<string> Records(string text)
    {
        var reader = new CsvRecordReader(new StringReader(text));
        var records = new List<string>();
        while (reader.Next() is { } record) records.Add(record);
        return records;
    }

    [Fact]
    public void Rekordy_dziela_sie_tylko_na_koncach_linii_poza_cudzyslowem()
    {
        string text = "A;B\r\n\"x;y\";\"linia1\r\nlinia2\"\r\n\"cytat \"\"w\"\" środku\";z\r\n";

        List<string> records = Records(text);

        Assert.Equal(["A;B", "\"x;y\";\"linia1\r\nlinia2\"", "\"cytat \"\"w\"\" środku\";z"], records);
    }

    [Fact]
    public void Obsluguje_rozne_konce_linii_i_brak_konca_na_ostatnim_rekordzie()
    {
        Assert.Equal(["a", "b", "c", "", "d"], Records("a\nb\r\nc\r\rd"));
    }

    [Fact]
    public void Pusty_tekst_nie_daje_rekordow()
    {
        Assert.Empty(Records(""));
    }

    [Fact]
    public void Pole_jest_odczytywane_z_odcudzyslowieniem()
    {
        const string record = "1;\"Kowalski; Jan\";\"powiedział \"\"tak\"\"\";;ostatnie";

        Assert.Equal("1", CsvFields.Get(record, 0));
        Assert.Equal("Kowalski; Jan", CsvFields.Get(record, 1));
        Assert.Equal("powiedział \"tak\"", CsvFields.Get(record, 2));
        Assert.Equal("", CsvFields.Get(record, 3));
        Assert.Equal("ostatnie", CsvFields.Get(record, 4));
        Assert.Equal("", CsvFields.Get(record, 9));
    }

    [Fact]
    public void Split_zwraca_wszystkie_pola_lacznie_z_pustym_ostatnim()
    {
        Assert.Equal(["a", "b;c", ""], CsvFields.Split("a;\"b;c\";"));
        Assert.Equal([""], CsvFields.Split(""));
    }
}
