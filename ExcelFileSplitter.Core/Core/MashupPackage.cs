using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace ExcelFileSplitter.Core;

/// <summary>Pakiet zapytań Power Query (DataMashup) zapisany w skoroszycie: kod M i informacje o zapytaniach.</summary>
internal static class MashupPackage
{
    private const string SectionPrefix = "Section1/";

    public static byte[]? Find(string workbookPath)
    {
        // Skoroszyt może być w tej chwili otwarty w Excelu - czytamy go bez blokowania.
        using var file = new FileStream(workbookPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var package = new ZipArchive(file, ZipArchiveMode.Read);

        foreach (ZipArchiveEntry entry in package.Entries)
        {
            if (!entry.FullName.StartsWith("customXml/item", StringComparison.OrdinalIgnoreCase)
                || !entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;

            XElement? root = TryLoad(entry);
            if (root is null || root.Name.LocalName != "DataMashup") continue;

            return Convert.FromBase64String(root.Value.Trim());
        }
        return null;
    }

    /// <summary>Kod M wszystkich zapytań, tak jak leży w pliku (Section1.m).</summary>
    public static string? ReadCode(byte[] mashup)
    {
        int length = ReadLength(mashup, 4);
        using var parts = new ZipArchive(new MemoryStream(mashup, 8, length, writable: false), ZipArchiveMode.Read);

        ZipArchiveEntry? section = parts.Entries.FirstOrDefault(
            entry => entry.FullName.EndsWith("Section1.m", StringComparison.OrdinalIgnoreCase));
        if (section is null) return null;

        using var reader = new StreamReader(section.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    public static IEnumerable<(string Query, Dictionary<string, string> Entries)> ReadQueries(byte[] mashup)
    {
        foreach (XElement item in ReadMetadata(mashup).Descendants().Where(element => element.Name.LocalName == "Item"))
        {
            XElement? location = item.Elements().FirstOrDefault(element => element.Name.LocalName == "ItemLocation");
            string? type = location?.Elements().FirstOrDefault(element => element.Name.LocalName == "ItemType")?.Value;
            string? path = location?.Elements().FirstOrDefault(element => element.Name.LocalName == "ItemPath")?.Value;
            if (type != "Formula" || path is null || !path.StartsWith(SectionPrefix, StringComparison.Ordinal)) continue;

            var entries = item.Descendants()
                .Where(element => element.Name.LocalName == "Entry")
                .Select(element => (Type: element.Attribute("Type")?.Value, Value: element.Attribute("Value")?.Value))
                .Where(entry => entry.Type is not null && entry.Value is not null)
                .GroupBy(entry => entry.Type!)
                .ToDictionary(group => group.Key, group => group.First().Value!);

            yield return (Uri.UnescapeDataString(path[SectionPrefix.Length..]), entries);
        }
    }

    private static XElement ReadMetadata(byte[] mashup)
    {
        int position = 4;
        position += 4 + ReadLength(mashup, position);
        position += 4 + ReadLength(mashup, position);
        int metadataLength = ReadLength(mashup, position);
        position += 4;

        int xmlLength = ReadLength(mashup, position + 4);
        if (xmlLength > metadataLength - 8) throw new InvalidDataException("uszkodzone metadane zapytań Power Query");

        string xml = Encoding.UTF8.GetString(mashup, position + 8, xmlLength).TrimStart('\uFEFF');
        return XElement.Parse(xml);
    }

    private static int ReadLength(byte[] bytes, int position)
    {
        if (position < 0 || position + 4 > bytes.Length) throw new InvalidDataException("uszkodzony pakiet zapytań Power Query");
        int length = BitConverter.ToInt32(bytes, position);
        if (length < 0 || position + 4 + length > bytes.Length) throw new InvalidDataException("uszkodzony pakiet zapytań Power Query");
        return length;
    }

    private static XElement? TryLoad(ZipArchiveEntry entry)
    {
        try
        {
            using Stream stream = entry.Open();
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            return XElement.Load(reader);
        }
        catch (XmlException)
        {
            return null;
        }
    }
}
