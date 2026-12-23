using System.IO.Compression;
using System.Text;

namespace ExcelFileSplitter.Tests;

/// <summary>Udawany skoroszyt z samym pakietem zapytań Power Query.</summary>
internal static class MashupFile
{
    public static string Create(string code, params (string Query, (string Type, string Value)[] Entries)[] queries)
    {
        string path = Path.Combine(Path.GetTempPath(), $"efs-test-{Guid.NewGuid():N}.zip");
        using var package = ZipFile.Open(path, ZipArchiveMode.Create);
        Write(package, "customXml/item1.xml", Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(
            "<?xml version=\"1.0\" encoding=\"utf-16\"?><DataMashup xmlns=\"http://schemas.microsoft.com/DataMashup\">" +
            Convert.ToBase64String(Mashup(code, queries)) + "</DataMashup>")).ToArray());
        return path;
    }

    private static byte[] Mashup(string code, (string Query, (string Type, string Value)[] Entries)[] queries)
    {
        using var parts = new MemoryStream();
        using (var package = new ZipArchive(parts, ZipArchiveMode.Create, leaveOpen: true))
            Write(package, "Formulas/Section1.m", Encoding.UTF8.GetBytes(code));

        string items = string.Concat(queries.Select(query =>
            $"<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{Uri.EscapeDataString(query.Query)}</ItemPath>" +
            "</ItemLocation><StableEntries>" +
            string.Concat(query.Entries.Select(entry =>
                $"<Entry Type=\"{entry.Type}\" Value=\"{System.Security.SecurityElement.Escape(entry.Value)}\" />")) +
            "</StableEntries></Item>"));
        byte[] xml = Encoding.UTF8.GetBytes($"<LocalPackageMetadataFile><Items>{items}</Items></LocalPackageMetadataFile>");

        return
        [
            .. BitConverter.GetBytes(0),
            .. WithLength(parts.ToArray()),
            .. WithLength(Encoding.UTF8.GetBytes("<PermissionList />")),
            .. WithLength([.. BitConverter.GetBytes(0), .. WithLength(xml), .. WithLength([])]),
        ];
    }

    private static byte[] WithLength(byte[] content) => [.. BitConverter.GetBytes(content.Length), .. content];

    private static void Write(ZipArchive package, string part, byte[] content)
    {
        using Stream stream = package.CreateEntry(part).Open();
        stream.Write(content, 0, content.Length);
    }
}
