namespace ExcelFileSplitter;

public static class RowCount
{
    /// <summary>Liczba wierszy z poprawną odmianą: 1 wiersz, 3 wiersze, 12 wierszy.</summary>
    public static string Rows(this long rows)
    {
        long ones = rows % 10, tens = rows / 10 % 10;
        string word = rows == 1 ? "wiersz" : ones is >= 2 and <= 4 && tens != 1 ? "wiersze" : "wierszy";
        return $"{rows:N0} {word}";
    }
}
