using System.Text;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.Storage.Tests;

public sealed class MacroPackagePreservationTests
{
    private const int Limit = 1024 * 1024;
    internal const string WordDataPath = "word/vbaData.xml";
    internal const string WordRelationships = "word/_rels/vbaProject.bin.rels";
    private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string VbaType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
    private const string SupplementalNamespace = "http://schemas.microsoft.com/office/word/2006/wordml";
    private const string WordData = $"""
        <v:vbaSuppData xmlns:v="{SupplementalNamespace}">
          <v:docEvents><v:eventDocOpen/></v:docEvents>
          <v:mcds><v:mcd v:macroName="PROJECT.MODULE.CHECK" v:name="Project.Module.Check" v:bEncrypt="00" v:cmg="56"/></v:mcds>
        </v:vbaSuppData>
        """;

    [Theory]
    [InlineData(".docm")]
    [InlineData(".xlsm")]
    [InlineData(".pptm")]
    public async Task UsesCandidateDirectlyForUnreferencedNumericProjectId(string extension)
    {
        var (parts, main, relationships, _) = CreatePackage(extension);
        using var original = Open(parts);
        parts[relationships] = Replace(parts[relationships], "rId99", "rId100");
        parts[main] = [.. parts[main], .. "<!-- edited -->"u8];
        using var candidate = Open(parts);
        using var output = new MemoryStream();

        Assert.False(await PreserveAsync(original, candidate, output, extension));
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public async Task RestoresRawWordPartsAndKeepsCandidateEditsAndImplicitId()
    {
        var (parts, main, relationships, project) = CreatePackage(".docm");
        byte[] storedData = parts[WordDataPath], storedRelationships = parts[WordRelationships], storedProject = parts[project];
        using var original = Open(parts);
        parts[WordDataPath] = Encode($"""
            <?xml version="1.0"?>
            <wne:vbaSuppData xmlns:wne="{SupplementalNamespace}"
                xmlns:new="urn:unused" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="new">
              <wne:docEvents><wne:eventDocOpen /></wne:docEvents>
              <wne:mcds><wne:mcd wne:cmg="56" wne:name="Project.Module.Check" wne:bEncrypt="00" wne:macroName="PROJECT.MODULE.CHECK" /></wne:mcds>
            </wne:vbaSuppData>
            """);
        parts[WordRelationships] = [.. "<?xml version='1.0'?>\r\n"u8, .. parts[WordRelationships]];
        parts[relationships] = Replace(parts[relationships], "rId99", "rId100");
        parts[main] = [.. parts[main], .. "<!-- edited -->"u8];
        using var candidate = Open(parts);
        using var output = new MemoryStream();

        Assert.True(await PreserveAsync(original, candidate, output, ".docm"));
        var actual = InertMacroOfficePackage.ReadParts(output.ToArray());
        Assert.Equal(parts.Count, actual.Count);
        Assert.Equal(storedData, actual[WordDataPath]);
        Assert.Equal(storedRelationships, actual[WordRelationships]);
        Assert.Equal(storedProject, actual[project]);
        foreach (var (name, bytes) in parts.Where(part => part.Key is not (WordDataPath or WordRelationships)))
            Assert.Equal(bytes, actual[name]);
        parts[WordDataPath] = storedData;
        parts[WordRelationships] = storedRelationships;
        using var expected = Open(parts);
        Assert.Equal(await ValidateAsync(expected, ".docm"), await ValidateAsync(output, ".docm"));
    }

    [Theory]
    [InlineData("changed project bytes")]
    [InlineData("added project")]
    [InlineData("removed project")]
    [InlineData("changed main relationship id")]
    [InlineData("changed main relationship target")]
    [InlineData("changed Word relationship id")]
    [InlineData("extra incoming link")]
    [InlineData("changed macro name")]
    [InlineData("changed event")]
    [InlineData("extra relationship attribute")]
    [InlineData("DTD")]
    [InlineData("signed")]
    [InlineData("ActiveX")]
    [InlineData("XLM")]
    [InlineData("explicit reference")]
    public async Task RejectsChangesOutsideThePreservationRules(string change)
    {
        var (parts, main, relationships, project) = CreatePackage(".docm");
        using var original = Open(parts);
        switch (change)
        {
            case "changed project bytes":
                parts[project] = "different inert bytes"u8.ToArray();
                break;
            case "added project":
                parts["word/vbaProject2.bin"] = parts[project];
                break;
            case "removed project":
                parts.Remove(project);
                parts.Remove(WordDataPath);
                parts.Remove(WordRelationships);
                var rels = XDocument.Parse(Encoding.UTF8.GetString(parts[relationships]));
                rels.Root!.Elements().Single(element => (string?)element.Attribute("Type") == VbaType).Remove();
                parts[relationships] = Encode(rels.ToString());
                break;
            case "changed main relationship id":
                parts[relationships] = Replace(parts[relationships], "rId99", "project");
                break;
            case "changed main relationship target":
                parts[relationships] = Replace(parts[relationships], "Target=\"vbaProject.bin\"", "Target=\"/word/vbaProject.bin\"");
                break;
            case "changed Word relationship id":
                parts[WordRelationships] = Replace(parts[WordRelationships], "Id=\"data\"", "Id=\"rId2\"");
                break;
            case "extra incoming link":
                var root = XDocument.Parse(Encoding.UTF8.GetString(parts["_rels/.rels"]));
                root.Root!.Add(new XElement(root.Root.Name.Namespace + "Relationship", new XAttribute("Id", "additional"),
                    new XAttribute("Type", VbaType), new XAttribute("Target", project)));
                parts["_rels/.rels"] = Encode(root.ToString());
                break;
            case "changed macro name":
                parts[WordDataPath] = Replace(parts[WordDataPath], "Project.Module.Check", "Project.Module.Run");
                break;
            case "changed event":
                parts[WordDataPath] = Replace(parts[WordDataPath], "eventDocOpen", "eventDocClose");
                break;
            case "extra relationship attribute":
                parts[WordRelationships] = Replace(parts[WordRelationships], "Id=\"data\"", "Id=\"data\" xml:base=\"elsewhere/\"");
                break;
            case "DTD":
                parts[WordDataPath] = [.. "<!DOCTYPE v:vbaSuppData [<!ENTITY x 'unsafe'>]>"u8, .. parts[WordDataPath]];
                break;
            case "signed":
                parts["_xmlsignatures/sig1.xml"] = "<inert />"u8.ToArray();
                break;
            case "ActiveX":
                parts["word/activeX/activeX1.bin"] = "inert"u8.ToArray();
                break;
            case "XLM":
                parts["word/macrosheets/sheet.xml"] = "<inert />"u8.ToArray();
                break;
            case "explicit reference":
                parts[relationships] = Replace(parts[relationships], "rId99", "rId100");
                var document = XDocument.Parse(Encoding.UTF8.GetString(parts[main]));
                document.Root!.SetAttributeValue(XName.Get("id", OfficeRelationships), "rId100");
                parts[main] = Encode(document.ToString());
                break;
        }

        using var candidate = Open(parts);
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<InvalidDataException>(() => PreserveAsync(original, candidate, output, ".docm"));
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public async Task RejectsRewriteWhenCombinedExpandedSizeExceedsLimit()
    {
        var (parts, main, _, _) = CreatePackage(".docm");
        parts[WordDataPath] = Encode(WordData + "<!--" + new string('a', 8192) + "-->");
        using var original = Open(parts);
        long limit = parts.Values.Sum(bytes => bytes.LongLength);
        parts[WordDataPath] = Encode(WordData);
        parts[main] = [.. parts[main], .. Encode("<!--" + new string('b', 4096) + "-->")];
        using var candidate = Open(parts);
        using var output = new MemoryStream();

        var error = await Assert.ThrowsAsync<StorageQuotaExceededException>(
            () => PreserveAsync(original, candidate, output, ".docm", limit));
        Assert.Equal("expanded package bytes", error.Budget);
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public async Task HonorsCancellationBeforeStaging()
    {
        var (parts, _, relationships, _) = CreatePackage(".pptm");
        using var original = Open(parts);
        parts[relationships] = Replace(parts[relationships], "rId99", "rId100");
        using var candidate = Open(parts);
        using var output = new MemoryStream();
        var before = await ValidateAsync(original, ".pptm");
        var after = await ValidateAsync(candidate, ".pptm");
        await Assert.ThrowsAsync<OperationCanceledException>(() => MacroPackagePreservation
            .PreserveAsync(original, candidate, output, before, after, Limit, new CancellationToken(canceled: true)).AsTask());
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public async Task StreamsUncachedMacroMetadataAsynchronously()
    {
        var (parts, _, relationships, _) = CreatePackage(".docm");
        using var original = new AsyncZipStream(InertMacroOfficePackage.WriteParts(parts));
        parts[relationships] = Replace(parts[relationships], "rId99", "rId100");
        using var candidate = new AsyncZipStream(InertMacroOfficePackage.WriteParts(parts));
        using var output = new MemoryStream();
        var before = await ValidateAsync(original, ".docm");
        var after = await ValidateAsync(candidate, ".docm");

        Assert.False(await MacroPackagePreservation.PreserveAsync(original, candidate, output, before, after, Limit, default));
    }

    private static async Task<bool> PreserveAsync(MemoryStream original, MemoryStream candidate, MemoryStream output,
        string extension, long limit = Limit)
    {
        var before = await ValidateAsync(original, extension, limit);
        var after = await ValidateAsync(candidate, extension, limit);
        Assert.True(before.VbaEnvelopeSha256 != after.VbaEnvelopeSha256 || before.ReadOnly != after.ReadOnly);
        original.Position = 17;
        candidate.Position = 29;
        return await MacroPackagePreservation.PreserveAsync(original, candidate, output, before, after, limit, default);
    }

    private static async Task<ValidatedMacroPackage> ValidateAsync(Stream stream, string extension, long limit = Limit) =>
        Assert.IsType<ValidatedMacroPackage>((await OfficePackageValidation.ValidateWholeFileAsync(
            stream, "/test" + extension, limit, default)).MacroPackage);

    internal static (Dictionary<string, byte[]> Parts, string Main, string Relationships, string Project) CreatePackage(string extension)
    {
        var format = OfficeDocumentFormat.ForExtension(extension)!;
        var main = format.MainPart;
        var directory = main[..main.IndexOf('/')];
        var relationships = directory + "/_rels/" + Path.GetFileName(main) + ".rels";
        var project = directory + "/vbaProject.bin";
        var parts = InertMacroOfficePackage.ReadParts(InertMacroOfficePackage.Create(extension));
        parts[project] = parts.Remove(directory + "/opaque/project.bin", out var binary) ? binary : throw new InvalidOperationException();
        parts[relationships] = Replace(parts[relationships], "Id=\"project\"", "Id=\"rId99\"");
        parts[relationships] = Replace(parts[relationships], "opaque/project.bin", "vbaProject.bin");
        parts["[Content_Types].xml"] = Replace(parts["[Content_Types].xml"], "/opaque/project.bin", "/vbaProject.bin");
        if (extension == ".docm")
        {
            parts.Remove("word/opaque/data.xml");
            parts[WordDataPath] = Encode(WordData);
            parts[WordRelationships] = Replace(parts["word/opaque/_rels/project.bin.rels"], "Target=\"data.xml\"", "Target=\"vbaData.xml\"");
            parts.Remove("word/opaque/_rels/project.bin.rels");
            parts["[Content_Types].xml"] = Replace(parts["[Content_Types].xml"], "/opaque/data.xml", "/vbaData.xml");
        }
        return (parts, main, relationships, project);
    }

    private static MemoryStream Open(Dictionary<string, byte[]> parts) => new(InertMacroOfficePackage.WriteParts(parts));
    private static byte[] Encode(string value) => Encoding.UTF8.GetBytes(value);
    internal static byte[] Replace(byte[] value, string oldText, string newText) =>
        Encode(Encoding.UTF8.GetString(value).Replace(oldText, newText, StringComparison.Ordinal));

    private sealed class AsyncZipStream(byte[] bytes) : Stream
    {
        private readonly MemoryStream _source = new(bytes, writable: false);
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _source.Length;
        public override long Position { get => _source.Position; set => _source.Position = value; }
        public override long Seek(long offset, SeekOrigin origin) => _source.Seek(offset, origin);
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            _source.ReadAsync(buffer, cancellationToken);
        public override int Read(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("ZIP metadata must use asynchronous reads.");
        public override void Flush() => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing)
        {
            if (disposing) _source.Dispose();
            base.Dispose(disposing);
        }
    }
}
