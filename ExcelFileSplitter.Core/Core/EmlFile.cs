using System.Net;
using System.Text;

namespace ExcelFileSplitter.Core;

/// <summary>
/// Szkic maila jako plik .eml, dla programów pocztowych, którymi nie da się sterować z zewnątrz (np. nowy Outlook).
/// Nagłówek X-Unsent mówi programowi, że to jeszcze niewysłana wiadomość.
/// </summary>
public static class EmlFile
{
    /// <summary>Zapisuje każdy mail do osobnego pliku w nowym podfolderze i zwraca jego ścieżkę.</summary>
    public static string SaveAll(IReadOnlyList<MailDraft> drafts, string outputFolder, DateTime now)
    {
        // Nowy folder za każdym razem, żeby maile z tego podziału nie pomieszały się ze starymi.
        string folder = Path.Combine(outputFolder, $"Maile {now:yyyy-MM-dd HH-mm-ss}");
        Directory.CreateDirectory(folder);

        foreach (MailDraft draft in drafts)
        {
            string name = Path.GetFileNameWithoutExtension(draft.Attachment);
            string path = Path.Combine(folder, name + ".eml");
            for (int number = 2; File.Exists(path); number++) path = Path.Combine(folder, $"{name} ({number}).eml");

            using FileStream file = File.Create(path);
            Write(draft, file);
        }
        return folder;
    }

    public static void Write(MailDraft draft, Stream output)
    {
        string boundary = $"=_efs_{Guid.NewGuid():N}";
        string name = Path.GetFileName(draft.Attachment);

        var head = new StringBuilder();
        head.Append("X-Unsent: 1\r\n");
        head.Append($"To: {string.Join(",\r\n ", draft.To)}\r\n");
        if (draft.Cc.Count > 0) head.Append($"Cc: {string.Join(",\r\n ", draft.Cc)}\r\n");
        head.Append($"Subject: {EncodedWords(draft.Subject)}\r\n");
        head.Append("MIME-Version: 1.0\r\n");
        head.Append($"Content-Type: multipart/mixed;\r\n boundary=\"{boundary}\"\r\n\r\n");

        head.Append($"--{boundary}\r\nContent-Type: text/html; charset=utf-8\r\nContent-Transfer-Encoding: base64\r\n\r\n");
        head.Append(Convert.ToBase64String(
            Encoding.UTF8.GetBytes($"<html><body>{HtmlBody(draft.Body)}</body></html>"), Base64FormattingOptions.InsertLineBreaks));

        head.Append($"\r\n--{boundary}\r\nContent-Type: {ContentTypeOf(name)};\r\n name=\"{EncodedWords(name)}\"\r\n");
        head.Append("Content-Transfer-Encoding: base64\r\n");
        head.Append($"Content-Disposition: attachment;\r\n filename*=utf-8''{Uri.EscapeDataString(name)}\r\n\r\n");
        Put(output, head.ToString());

        // Wiersz base64 ma 76 znaków, czyli 57 bajtów pliku. Czytamy wielokrotność, żeby wiersze się nie rozjechały.
        using (FileStream attachment = File.OpenRead(draft.Attachment))
        {
            var block = new byte[57 * 4096];
            int read;
            while ((read = attachment.ReadAtLeast(block, block.Length, throwOnEndOfStream: false)) > 0)
                Put(output, Convert.ToBase64String(block, 0, read, Base64FormattingOptions.InsertLineBreaks) + "\r\n");
        }

        Put(output, $"--{boundary}--\r\n");
    }

    internal static string HtmlBody(string text) =>
        "<div style=\"font-family:Calibri,Arial,sans-serif;font-size:11pt\">" +
        WebUtility.HtmlEncode(text.Replace("\r\n", "\n")).Replace("\n", "<br>\r\n") + "</div>";

    /// <summary>
    /// Tekst z polskimi literami w nagłówku (RFC 2047). Jeden kawałek ma najwyżej 75 znaków i nie może dzielić litery.
    /// </summary>
    internal static string EncodedWords(string text)
    {
        if (text.All(letter => letter is >= ' ' and <= '~' and not '"')) return text;

        var words = new List<string>();
        var bytes = new List<byte>();
        foreach (Rune letter in text.EnumerateRunes())
        {
            byte[] next = Encoding.UTF8.GetBytes(letter.ToString());
            if (bytes.Count + next.Length > 45) Flush();
            bytes.AddRange(next);
        }
        Flush();
        return string.Join("\r\n ", words);

        void Flush()
        {
            if (bytes.Count > 0) words.Add($"=?utf-8?B?{Convert.ToBase64String([.. bytes])}?=");
            bytes.Clear();
        }
    }

    private static string ContentTypeOf(string name) => Path.GetExtension(name).ToLowerInvariant() switch
    {
        ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xlsm" => "application/vnd.ms-excel.sheet.macroEnabled.12",
        ".xlsb" => "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
        ".xls" => "application/vnd.ms-excel",
        _ => "application/octet-stream",
    };

    private static void Put(Stream output, string text) => output.Write(Encoding.ASCII.GetBytes(text));
}
