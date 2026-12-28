using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal static class MacroPackagePreservation
{
    private const string Error = "A save must preserve the existing macro-enabled format, VBA parts and relationships.";
    private const string MicrosoftRelationships = "http://schemas.microsoft.com/office/2006/relationships/";
    private const string ProjectType = "application/vnd.ms-office.vbaProject";
    private const string WordDataType = "application/vnd.ms-word.vbaData+xml";
    private const string RelationshipsType = "application/vnd.openxmlformats-package.relationships+xml";
    private const string ProjectName = "vbaProject.bin";
    private const string WordDataName = "vbaData.xml";
    private const int MaxProjectComparisonBytes = 4 * 1024 * 1024;
    private const int MaxWordDataBytes = 1024 * 1024;
    private static readonly XNamespace WordExtensions = "http://schemas.microsoft.com/office/word/2006/wordml";
    private static readonly XName Ignorable = XName.Get("Ignorable", "http://schemas.openxmlformats.org/markup-compatibility/2006");

    internal static async ValueTask<bool> PreserveAsync(Stream original, Stream candidate, Stream destination,
        ValidatedMacroPackage before, ValidatedMacroPackage after, long maxDocumentBytes, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (before.ReadOnly || after.ReadOnly || before.Extension != after.Extension ||
            OfficeDocumentFormat.ForExtension(before.Extension) is not { MacroEnabled: true } format)
            throw new InvalidDataException(Error);

        StorageLimits.Check("document bytes", original.Length, maxDocumentBytes);
        StorageLimits.Check("document bytes", candidate.Length, maxDocumentBytes);
        original.Position = 0;
        candidate.Position = 0;
        using var stored = new ZipArchive(original, ZipArchiveMode.Read, leaveOpen: true, Encoding.UTF8);
        using var proposed = new ZipArchive(candidate, ZipArchiveMode.Read, leaveOpen: true, Encoding.UTF8);
        var storedGraph = ReadCanonicalGraph(stored, format, maxDocumentBytes, ct);
        var proposedGraph = ReadCanonicalGraph(proposed, format, maxDocumentBytes, ct);

        string oldId = storedGraph.ProjectLink.Id;
        string newId = proposedGraph.ProjectLink.Id;
        if (storedGraph.WordDataLink != proposedGraph.WordDataLink ||
            oldId != newId && !(IsNumericRelationshipId(oldId) && IsNumericRelationshipId(newId)))
            throw new InvalidDataException(Error);

        var oldProject = Entry(stored, storedGraph.ProjectLink.Resolved!);
        var newProject = Entry(proposed, proposedGraph.ProjectLink.Resolved!);
        bool rewrite = !await HaveSameBytesAsync(oldProject, newProject, ct);
        if (rewrite)
        {
            var oldBytes = await ReadProjectAsync(oldProject, ct);
            var newBytes = await ReadProjectAsync(newProject, ct);
            if (!VbaProjectComparison.HaveSameSource(oldBytes, newBytes, isWordDocument: format.Extension == ".docm", ct))
                throw new InvalidDataException(Error);
        }

        var replacements = new Dictionary<string, ZipArchiveEntry>(StringComparer.Ordinal)
        {
            [oldProject.FullName] = oldProject,
        };
        if (storedGraph.WordDataLink is { Resolved: { } wordData, RelationshipPart: var wordRelationships })
        {
            var oldData = Entry(stored, wordData);
            var newData = Entry(proposed, wordData);
            if (!await HaveSameBytesAsync(oldData, newData, ct))
            {
                if (!XNode.DeepEquals(ReadWordData(oldData, ct), ReadWordData(newData, ct)))
                    throw new InvalidDataException(Error);
                rewrite = true;
            }

            var oldRelationships = Entry(stored, wordRelationships);
            rewrite |= !await HaveSameBytesAsync(oldRelationships, Entry(proposed, wordRelationships), ct);
            replacements.Add(wordData, oldData);
            replacements.Add(wordRelationships, oldRelationships);
        }

        ct.ThrowIfCancellationRequested();
        if (!rewrite) return false;

        // Keep the candidate's main relationship ID. Other links may already use the stored ID.
        // Every VBA-owned part comes from the current revision, including compiled project data.
        await WritePackageAsync(proposed, destination, replacements, maxDocumentBytes, ct);
        return true;
    }

    private static (MacroPackageValidation.PackageLink ProjectLink, MacroPackageValidation.PackageLink? WordDataLink)
        ReadCanonicalGraph(ZipArchive zip, OfficeDocumentFormat format, long maxDocumentBytes, CancellationToken ct)
    {
        try
        {
            using (var rootRelationships = OpenXml(Entry(zip, ExcelWorkbookPart.RootRelationships), maxDocumentBytes))
            {
                if (ExcelWorkbookPart.ReadOfficeDocumentTarget(rootRelationships, ct) != format.MainPart)
                    throw new InvalidDataException(Error);
            }

            var main = Entry(zip, format.MainPart);
            var directory = format.MainPart[..(format.MainPart.LastIndexOf('/') + 1)];
            var mainRelationships = directory + "_rels/" + format.MainPart[directory.Length..] + ".rels";
            var project = directory + ProjectName;
            var graph = MacroPackageValidation.ReadGraph(zip.Entries.Select(entry => entry.FullName),
                name => OpenXml(Entry(zip, name), maxDocumentBytes), ct, canonicalVbaLinks: true);
            bool word = format.Extension == ".docm";
            if (graph.ReadOnly || graph.Parts.Count != (word ? 3 : 1) || graph.Links.Count != (word ? 2 : 1) ||
                !graph.Parts.Contains(new MacroPackageValidation.VbaPart(project, ProjectType)))
                throw new InvalidDataException(Error);

            var projectLink = FindLink(graph, mainRelationships, "vbaProject", ProjectName, project);
            RequireImplicitLink(main, projectLink.Id, maxDocumentBytes, ct);

            if (!word) return (projectLink, null);
            var wordData = directory + WordDataName;
            var projectRelationships = directory + "_rels/" + ProjectName + ".rels";
            if (!graph.Parts.Contains(new MacroPackageValidation.VbaPart(wordData, WordDataType)) ||
                !graph.Parts.Contains(new MacroPackageValidation.VbaPart(projectRelationships, RelationshipsType)))
                throw new InvalidDataException(Error);
            return (projectLink, FindLink(graph, projectRelationships, "wordVbaData", WordDataName, wordData));
        }
        catch (XmlException error)
        {
            throw new InvalidDataException(Error, error);
        }
    }

    private static MacroPackageValidation.PackageLink FindLink(MacroPackageValidation.VbaGraph graph,
        string relationshipPart, string type, string target, string resolved) =>
        graph.Links.FirstOrDefault(link => link.RelationshipPart == relationshipPart &&
            link.Type == MicrosoftRelationships + type && link.Mode is null && link.Target == target &&
            link.Resolved == resolved) ?? throw new InvalidDataException(Error);

    private static bool IsNumericRelationshipId(string id) =>
        id.Length > 3 && id.StartsWith("rId", StringComparison.Ordinal) && id[3] is >= '1' and <= '9' &&
        id.AsSpan(4).IndexOfAnyExceptInRange('0', '9') < 0;

    private static void RequireImplicitLink(ZipArchiveEntry main, string id, long maxBytes, CancellationToken ct)
    {
        using var reader = OpenXml(main, maxBytes);
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element) continue;
            while (reader.MoveToNextAttribute())
            {
                if (reader.Value.AsSpan().Trim().SequenceEqual(id))
                    throw new InvalidDataException(Error);
            }
            reader.MoveToElement();
        }
    }

    private static XElement ReadWordData(ZipArchiveEntry entry, CancellationToken ct)
    {
        // MS-OFFMACRO2 vbaSuppData contains document events and macro descriptors.
        // Compare their expanded XML names and values. Desktop Word can add unused namespace declarations.
        if (entry.Length > MaxWordDataBytes) throw new InvalidDataException(Error);
        try
        {
            using var reader = OpenXml(entry, MaxWordDataBytes, ignoreWhitespace: true);
            var document = XDocument.Load(reader);
            var root = document.Root;
            if (root?.Name != WordExtensions + "vbaSuppData" ||
                document.Nodes().Any(node => node is not XElement and not XComment))
                throw new InvalidDataException(Error);

            if (root.Attribute(Ignorable) is { } ignorable)
            {
                foreach (var prefix in ignorable.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
                {
                    if (root.GetNamespaceOfPrefix(XmlConvert.VerifyNCName(prefix)) is not { } ns ||
                        ns == WordExtensions || ns == XNamespace.Xml || ns == XNamespace.Xmlns)
                        throw new InvalidDataException(Error);
                }
                ignorable.Remove();
            }

            foreach (var element in root.DescendantsAndSelf())
            {
                ct.ThrowIfCancellationRequested();
                if (element.Name.Namespace != WordExtensions || !IsWordDataElement(element))
                    throw new InvalidDataException(Error);
                foreach (var comment in element.Nodes().OfType<XComment>().ToArray())
                    comment.Remove();
                if (element.Nodes().Any(node => node is not XElement))
                    throw new InvalidDataException(Error);

                var attributes = element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).ToArray();
                if (attributes.Any(attribute => element.Name.LocalName != "mcd" ||
                    attribute.Name.Namespace != WordExtensions ||
                    attribute.Name.LocalName is not ("macroName" or "name" or "menuHelp" or "bEncrypt" or "cmg")))
                    throw new InvalidDataException(Error);
                element.ReplaceAttributes(attributes.OrderBy(attribute => attribute.Name.LocalName, StringComparer.Ordinal));
            }
            return root;
        }
        catch (XmlException error)
        {
            throw new InvalidDataException(Error, error);
        }
    }

    private static bool IsWordDataElement(XElement element) => element.Parent?.Name.LocalName switch
    {
        null => true,
        "vbaSuppData" => element.Name.LocalName is "docEvents" or "mcds",
        "mcds" => element.Name.LocalName == "mcd",
        "docEvents" => element.Name.LocalName.StartsWith("eventDoc", StringComparison.Ordinal),
        _ => false,
    };

    private static async ValueTask<byte[]> ReadProjectAsync(ZipArchiveEntry entry, CancellationToken ct)
    {
        if (entry.Length > MaxProjectComparisonBytes) throw new InvalidDataException(Error);
        var bytes = new byte[(int)entry.Length];
        using var input = entry.Open();
        await input.ReadExactlyAsync(bytes, ct);
        return bytes;
    }

    private static async ValueTask<bool> HaveSameBytesAsync(ZipArchiveEntry original, ZipArchiveEntry candidate,
        CancellationToken ct)
    {
        if (original.Length != candidate.Length) return false;
        using var oldBytes = original.Open();
        using var newBytes = candidate.Open();
        var oldHash = await SHA256.HashDataAsync(oldBytes, ct);
        var newHash = await SHA256.HashDataAsync(newBytes, ct);
        return oldHash.AsSpan().SequenceEqual(newHash);
    }

    private static async ValueTask WritePackageAsync(ZipArchive candidate, Stream destination,
        Dictionary<string, ZipArchiveEntry> replacements, long maxBytes, CancellationToken ct)
    {
        long expanded = 0;
        foreach (var entry in candidate.Entries)
        {
            ct.ThrowIfCancellationRequested();
            long length = replacements.GetValueOrDefault(entry.FullName, entry).Length;
            expanded = checked(expanded + length);
            StorageLimits.Check("expanded package bytes", expanded, maxBytes);
        }

        destination.Position = 0;
        using var target = new LimitedZipOutput(destination, maxBytes, ct);
        using var rewritten = new ZipArchive(target, ZipArchiveMode.Create, leaveOpen: true, Encoding.UTF8)
        {
            Comment = candidate.Comment,
        };
        foreach (var entry in candidate.Entries)
        {
            ct.ThrowIfCancellationRequested();
            var copy = rewritten.CreateEntry(entry.FullName);
            copy.LastWriteTime = entry.LastWriteTime;
            copy.ExternalAttributes = entry.ExternalAttributes;
            copy.Comment = entry.Comment;
            using var input = replacements.GetValueOrDefault(entry.FullName, entry).Open();
            using var output = copy.Open();
            await input.CopyToAsync(output, ct);
        }
    }

    private static ZipArchiveEntry Entry(ZipArchive zip, string name) =>
        zip.GetEntry(name) ?? throw new InvalidDataException(Error);

    private static XmlReader OpenXml(ZipArchiveEntry entry, long maxBytes, bool ignoreWhitespace = false) => XmlReader.Create(entry.Open(),
        new XmlReaderSettings
        {
            CloseInput = true,
            DtdProcessing = DtdProcessing.Prohibit,
            IgnoreWhitespace = ignoreWhitespace,
            XmlResolver = null,
            MaxCharactersInDocument = maxBytes,
        });

    private sealed class LimitedZipOutput(Stream output, long maxBytes, CancellationToken ct) : Stream
    {
        public override bool CanRead => false;
        public override bool CanSeek => true;
        public override bool CanWrite => true;
        public override long Length => output.Length;
        public override long Position { get => output.Position; set => output.Position = value; }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override void Flush() => output.Flush();
        public override long Seek(long offset, SeekOrigin origin) => output.Seek(offset, origin);
        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            CheckWrite(buffer.Length);
            output.Write(buffer);
        }

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            CheckWrite(buffer.Length);
            return output.WriteAsync(buffer, cancellationToken);
        }

        private void CheckWrite(int count)
        {
            ct.ThrowIfCancellationRequested();
            StorageLimits.Check("document bytes", checked(output.Position + count), maxBytes);
        }
    }
}
