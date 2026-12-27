using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace CellBridge.TestFixtures;

/// <summary>OOXML metadata with inert placeholders in the VBA parts, for offline round-trip checks.</summary>
public static class InertMacroOfficePackage
{
    private static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string MicrosoftRelationships = "http://schemas.microsoft.com/office/2006/relationships/";
    public const string Worksheet = "xl/worksheets/sheet1.xml";
    public const string WorkbookRelationships = "xl/_rels/workbook.xml.rels";
    public const string WorkbookProject = "xl/opaque/project.bin";

    public static byte[] Create(string extension = ".xlsm", bool signed = false, bool includeProject = true)
    {
        var (original, main, standard, macro) = extension switch
        {
            ".docm" => (MinimalDocx.Create(), "word/document.xml", "wordprocessingml.document", "ms-word.document"),
            ".pptm" => (MinimalPptx.Create(), "ppt/presentation.xml", "presentationml.presentation", "ms-powerpoint.presentation"),
            ".xlsm" => (MinimalXlsx.Create(), "xl/workbook.xml", "spreadsheetml.sheet", "ms-excel.sheet"),
            _ => throw new ArgumentOutOfRangeException(nameof(extension)),
        };
        var parts = ReadParts(original);
        var types = XDocument.Parse(Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
        var mainType = types.Root!.Elements(Types + "Override").Single(entry =>
            (string?)entry.Attribute("ContentType") == $"application/vnd.openxmlformats-officedocument.{standard}.main+xml");
        mainType.SetAttributeValue("ContentType", $"application/vnd.{macro}.macroEnabled.main+xml");

        if (includeProject)
        {
            var directory = main[..main.IndexOf('/')];
            var mainRels = directory + "/_rels/" + Path.GetFileName(main) + ".rels";
            var rels = XDocument.Parse(Encoding.UTF8.GetString(parts[mainRels]));
            AddRelationship(rels, "project", "vbaProject", "opaque/project.bin");
            parts[mainRels] = Encode(rels);
            AddPart(directory + "/opaque/project.bin", "application/vnd.ms-office.vbaProject", "inert VBA placeholder"u8);
            var projectRels = new XDocument(new XElement(Relationships + "Relationships"));
            if (extension == ".docm")
            {
                AddRelationship(projectRels, "data", "wordVbaData", "data.xml");
                AddPart(directory + "/opaque/data.xml", "application/vnd.ms-word.vbaData+xml", "<inert />"u8);
            }
            if (signed)
            {
                AddRelationship(projectRels, "signature", "vbaProjectSignatureV3", "signature.bin");
                AddPart(directory + "/opaque/signature.bin", "application/vnd.ms-office.vbaProjectSignatureV3",
                    "inert signature placeholder"u8);
            }
            if (projectRels.Root!.HasElements)
                parts[directory + "/opaque/_rels/project.bin.rels"] = Encode(projectRels);
        }

        parts["[Content_Types].xml"] = Encode(types);
        return WriteParts(parts);

        void AddPart(string name, string contentType, ReadOnlySpan<byte> payload)
        {
            parts[name] = payload.ToArray();
            types.Root!.Add(new XElement(Types + "Override", new XAttribute("PartName", "/" + name),
                new XAttribute("ContentType", contentType)));
        }
    }

    public static Dictionary<string, byte[]> ReadParts(byte[] bytes)
    {
        using var zip = new ZipArchive(new MemoryStream(bytes));
        var parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var entry in zip.Entries)
        {
            using var source = entry.Open();
            using var part = new MemoryStream();
            source.CopyTo(part);
            parts.Add(entry.FullName, part.ToArray());
        }
        return parts;
    }

    public static byte[] WriteParts(Dictionary<string, byte[]> parts)
    {
        using var result = new MemoryStream();
        using (var zip = new ZipArchive(result, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, bytes) in parts)
            {
                var entry = zip.CreateEntry(name);
                entry.LastWriteTime = new DateTimeOffset(2025, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var destination = entry.Open();
                destination.Write(bytes);
            }
        }
        return result.ToArray();
    }

    private static byte[] Encode(XDocument document) => Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting));

    private static void AddRelationship(XDocument rels, string id, string type, string target) =>
        rels.Root!.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", MicrosoftRelationships + type), new XAttribute("Target", target)));
}
