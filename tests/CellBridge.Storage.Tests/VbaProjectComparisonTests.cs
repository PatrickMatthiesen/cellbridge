using System.Buffers.Binary;
using System.Text;
using CellBridge.AspNetCore;
using OpenMcdf;
using CompoundStorage = OpenMcdf.Storage;

namespace CellBridge.Storage.Tests;

public sealed class VbaProjectComparisonTests
{
    private const string Comment = "' CellBridge test\r\n";
    private const string NameAttribute = "Attribute VB_Name = \"Module1\"\r\n";
    private const string WordDefaults =
        "Attribute VB_Name = \"ThisDocument\"\r\n" +
        "Attribute VB_Base = \"1Normal.ThisDocument\"\r\n" +
        "Attribute VB_GlobalNameSpace = False\r\n" +
        "Attribute VB_Creatable = False\r\n" +
        "Attribute VB_PredeclaredId = True\r\n" +
        "Attribute VB_Exposed = True\r\n" +
        "Attribute VB_TemplateDerived = True\r\n" +
        "Attribute VB_Customizable = True\r\n";

    [Fact]
    public void ComparesSourceAcrossRawChunksCopyTokensAndCompiledCaches()
    {
        string source = "'" + new string('a', 4095) + "\r\n";
        var module = new Module("Module1", source);
        byte[] before = MakeProject([module]);
        byte[] after = MakeProject([module with { UseCopyToken = true }], cacheBytes: 120, version: 2);
        Assert.False(before.AsSpan().SequenceEqual(after));
        Assert.True(SameSource(before, after));
    }

    [Theory]
    [InlineData("' different comment\r\n")]
    [InlineData("Attribute VB_Description = \"new attribute\"\r\n' CellBridge test\r\n")]
    [InlineData("Attribute VB_Name = \"Module1\"\r\n' CellBridge test\r\n")]
    [InlineData("' CellBridge test\n")]
    [InlineData("' CellBridge test\r\n\0")]
    public void RejectsAlteredAuthoredText(string edited)
    {
        Assert.False(SameSource(MakeProject([new("Module1", Comment)]), MakeProject([new("Module1", edited)])));
    }

    [Fact]
    public void SupportsTerminalNulButRejectsEmbeddedNul()
    {
        byte[] valid = MakeProject([new("Module1", Comment + "\0")]);
        byte[] invalid = MakeProject([new("Module1", "' CellBridge\0 test\r\n")]);
        Assert.True(SameSource(valid, valid));
        Assert.False(SameSource(invalid, invalid));
    }

    [Fact]
    public void RequiresEveryModuleAndDistinguishesNamesAndTypes()
    {
        var module = new Module("Module1", Comment);
        var document = new Module("Sheet1", "", "Document");
        byte[] before = MakeProject([module, document]);
        Assert.True(SameSource(before, MakeProject([document, module])));
        Assert.False(SameSource(before, MakeProject([module])));
        Assert.False(SameSource(before, MakeProject([module, document, new("Extra", "")])));
        Assert.False(SameSource(before, MakeProject([module with { Name = "Renamed" }, document])));
        Assert.False(SameSource(before, MakeProject([module, document with { Kind = "Class" }])));
    }

    [Theory]
    [InlineData(@"*\CNormal")]
    [InlineData(@"*\C..\Normal")]
    public void AcceptsOnlyExactWordFirstSaveAnnotations(string relativeReference)
    {
        byte[] uncompiled = MakeProject([new("ThisDocument", "", "Document"), new("Module1", Comment)], codePage: 1251);
        var annotated = new Module("Module1", NameAttribute + Comment);
        var wordDocument = new Module("ThisDocument", WordDefaults, "Document");
        byte[] saved = MakeProject([wordDocument, annotated], wordSave: true, cacheBytes: 80, relativeReference: relativeReference);
        Assert.True(SameSource(uncompiled, saved, isWordDocument: true));
        Assert.False(SameSource(uncompiled, saved));
        Assert.False(SameSource(saved, uncompiled, isWordDocument: true));
        Assert.False(SameSource(uncompiled, MakeProject([wordDocument with { Source = WordDefaults + Comment }, annotated], wordSave: true),
            isWordDocument: true));
        Assert.False(SameSource(uncompiled, MakeProject([wordDocument, annotated with
        {
            Source = NameAttribute + "Attribute VB_Description = \"changed\"\r\n" + Comment
        }], wordSave: true), isWordDocument: true));
        Assert.False(SameSource(uncompiled, MakeProject([wordDocument, annotated], wordSave: true, reference: @"*\COther"),
            isWordDocument: true));
    }

    [Fact]
    public void AcceptsWordNormalRelativePathRewriteWithUnchangedSource()
    {
        Module[] modules = [new("ThisDocument", WordDefaults, "Document"), new("Module1", NameAttribute + Comment)];
        byte[] original = MakeProject(modules, wordSave: true, cacheBytes: 80);
        byte[] saved = MakeProject(modules, wordSave: true, cacheBytes: 200, version: 3, relativeReference: @"*\C..\Normal");

        Assert.True(SameSource(original, saved, isWordDocument: true));
        Assert.False(SameSource(original, saved));
        modules[1] = modules[1] with { Source = NameAttribute + "' changed\r\n" };
        Assert.False(SameSource(original, MakeProject(modules, wordSave: true, relativeReference: @"*\C..\Normal"),
            isWordDocument: true));
    }

    [Theory]
    [InlineData("Other", @"*\CNormal", @"*\C..\Normal", 1u, 0)]
    [InlineData("Normal", @"*\C..\Normal", @"*\C..\Normal", 1u, 0)]
    [InlineData("Normal", @"*\CNormal", @"*\C..\..\Normal", 1u, 0)]
    [InlineData("Normal", @"*\CNormal", @"*\C..\Normal", 2u, 0)]
    [InlineData("Normal", @"*\CNormal", @"*\C..\Normal", 1u, 1)]
    public void RejectsOtherChangesToTheNormalReference(string name, string absolute, string relative, uint major, ushort minor)
    {
        Module[] modules = [new("ThisDocument", WordDefaults, "Document")];
        byte[] original = MakeProject(modules, wordSave: true);
        byte[] saved = MakeProject(modules, wordSave: true, reference: absolute, relativeReference: relative,
            referenceName: name, referenceMajor: major, referenceMinor: minor);

        Assert.False(SameSource(original, saved, isWordDocument: true));
    }

    [Fact]
    public void RejectsRelativePathRewriteOfAnOrdinaryReference()
    {
        Module[] modules = [new("ThisDocument", WordDefaults, "Document")];
        byte[] original = MakeProject(modules, wordSave: true, reference: @"*\COther", referenceName: "Other");
        byte[] saved = MakeProject(modules, wordSave: true, reference: @"*\COther", relativeReference: @"*\C..\Other", referenceName: "Other");

        Assert.True(SameSource(original, original, isWordDocument: true));
        Assert.False(SameSource(original, saved, isWordDocument: true));
    }

    [Fact]
    public void AcceptsUnusedZeroFlagsAfterAFullWordTokenSequence()
    {
        const string source = "' test\r\n";
        var module = new Module("ThisDocument", source, "Document");
        byte[] original = MakeProject([module], wordSave: true);
        byte[] compressed = [1, 0x09, 0xB0, 0, .. Encoding.ASCII.GetBytes(source), 0];
        byte[] saved = MakeProject([module with { CompressedSource = compressed }], wordSave: true);

        Assert.True(SameSource(original, saved, isWordDocument: true));
        Assert.False(SameSource(original, saved));

        compressed[^1] = 1;
        Assert.False(SameSource(original, MakeProject([module with { CompressedSource = compressed }], wordSave: true),
            isWordDocument: true));

        byte[] emptyChunk = MakeProject([module with { CompressedSource = [1, 0, 0xB0, 0] }], wordSave: true);
        Assert.False(SameSource(emptyChunk, emptyChunk, isWordDocument: true));
    }

    [Fact]
    public void RejectsInvalidAndUnsupportedProjects()
    {
        var module = new Module("Module1", Comment);
        var valid = MakeProject([module]);
        Assert.False(SameSource("plain text"u8.ToArray(), "plain text"u8.ToArray()));
        Assert.False(SameSource(valid, valid[..512]));
        Assert.False(SameSource(valid, MakeProject([module], extraStream: true)));
        Assert.False(SameSource(valid, MakeProject([module with { Kind = "BaseClass" }])));
        Assert.False(SameSource(valid, MakeProject([module with { WrongUnicodeName = true }])));
        Assert.False(SameSource(valid, MakeProject([module with { MalformedCompression = true }])));
        Assert.False(SameSource(valid, MakeProject([module with { Name = "Module2", Source = NameAttribute + Comment }])));
    }

    [Fact]
    public void RejectsExcessiveInputAndDecompressedSource()
    {
        var module = new Module("Module1", Comment);
        byte[] valid = MakeProject([module]);
        Assert.False(SameSource(valid, new byte[4 * 1024 * 1024 + 1]));

        // Each short copy-token block expands to a full chunk.
        byte[] expandedChunk = BuildCopyTokenChunk();
        using var encoded = new MemoryStream();
        encoded.WriteByte(1);
        for (int i = 0; i < 256; i++)
            encoded.Write(expandedChunk);

        byte[] atLimit = MakeProject([module with { CompressedSource = encoded.ToArray() }]);
        Assert.True(SameSource(atLimit, atLimit));
        encoded.Write(expandedChunk);
        byte[] tooMuchSource = MakeProject([module with { CompressedSource = encoded.ToArray() }]);
        Assert.True(tooMuchSource.Length < 8192);
        Assert.False(SameSource(tooMuchSource, tooMuchSource));
    }

    [Fact]
    public void PropagatesCancellation()
    {
        byte[] project = MakeProject([new("Module1", Comment)]);
        Assert.Throws<OperationCanceledException>(() =>
            VbaProjectComparison.HaveSameSource(project, project, isWordDocument: false, new CancellationToken(canceled: true)));
    }

    private static bool SameSource(byte[] before, byte[] after, bool isWordDocument = false) =>
        VbaProjectComparison.HaveSameSource(before, after, isWordDocument, CancellationToken.None);

    internal static byte[] MakeProject(Module[] modules, bool wordSave = false, int cacheBytes = 0,
        uint version = 1, ushort codePage = 1252, string reference = @"*\CNormal", bool extraStream = false,
        string? relativeReference = null, string referenceName = "Normal", uint referenceMajor = 1, ushort referenceMinor = 0)
    {
        using var bytes = new MemoryStream();
        using (var root = RootStorage.Create(bytes, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen))
        {
            var vba = root.CreateStorage("VBA");
            var properties = new StringBuilder();
            using var dir = new MemoryStream();
            using var writer = new BinaryWriter(dir);
            writer.Record(0x0001, wordSave ? 3u : 1u);
            writer.Record(0x0002, 0x409u);
            writer.Record(0x0014, 0x409u);
            writer.Record(0x0003, codePage);
            writer.Record(0x0004, "Project"u8);
            writer.Paired(0x0005, 0x0040, "");
            writer.Paired(0x0006, 0x003D, "");
            writer.Record(0x0007, 0u);
            writer.Record(0x0008, 0u);
            writer.Record(0x0009, version);
            writer.Write((ushort)0);
            if (wordSave)
            {
                writer.Paired(0x0016, 0x003E, referenceName);
                byte[] absolute = Encoding.ASCII.GetBytes(reference);
                byte[] relative = Encoding.ASCII.GetBytes(relativeReference ?? reference);
                writer.Write((ushort)0x000E);
                writer.Write(14 + absolute.Length + relative.Length);
                writer.Write(absolute.Length);
                writer.Write(absolute);
                writer.Write(relative.Length);
                writer.Write(relative);
                writer.Write(referenceMajor);
                writer.Write(referenceMinor);
            }
            writer.Record(0x000F, (ushort)modules.Length);
            writer.Record(0x0013, ushort.MaxValue);

            using var nameMap = new MemoryStream();
            foreach (var module in modules)
            {
                writer.Paired(0x0019, 0x0047, module.Name, module.WrongUnicodeName ? "Other" : module.Name);
                writer.Paired(0x001A, 0x0032, module.Name);
                writer.Paired(0x001C, 0x0048, "");
                writer.Record(0x0031, (uint)cacheBytes);
                writer.Record(0x001E, 0u);
                writer.Record(0x002C, ushort.MaxValue);
                writer.Record(module.Kind == "Module" ? (ushort)0x0021 : (ushort)0x0022, []);
                writer.Record(0x002B, []);

                properties.Append(module.Kind).Append('=').Append(module.Name);
                if (module.Kind == "Document")
                    properties.Append("/&H00000000");
                properties.Append("\r\n");
                nameMap.Write(Encoding.ASCII.GetBytes(module.Name + "\0"));
                nameMap.Write(Encoding.Unicode.GetBytes(module.Name + "\0"));
                byte[] compressed = module.CompressedSource ??
                    (module.MalformedCompression ? [1, 0, 0xB0, 1] :
                        Compress(Encoding.Latin1.GetBytes(module.Source), module.UseCopyToken));
                Put(vba, module.Name, [.. new byte[cacheBytes], .. compressed]);
            }
            writer.Record(0x0010, []);

            properties.Append("Name=\"Project\"\r\n");
            if (wordSave)
            {
                properties.Append("HelpContextID=\"0\"\r\n");
                nameMap.Write([0, 0]);
                Put(root, "PROJECTwm", nameMap.ToArray());
            }
            byte[] cache = [0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0, .. new byte[cacheBytes]];
            if (wordSave)
                cache[2] = 0xB5;
            if (extraStream)
                Put(vba, "Unlisted", [0]);
            Put(vba, "_VBA_PROJECT", cache);
            Put(vba, "dir", Compress(dir.ToArray()));
            Put(root, "PROJECT", Encoding.ASCII.GetBytes(properties.ToString()));
        }
        return bytes.ToArray();
    }

    private static void Put(CompoundStorage storage, string name, byte[] bytes)
    {
        using var stream = storage.CreateStream(name);
        stream.Write(bytes);
    }

    private static byte[] Compress(byte[] input, bool useCopyToken = false)
    {
        using var bytes = new MemoryStream();
        using var writer = new BinaryWriter(bytes);
        writer.Write((byte)1);
        foreach (var chunk in input.Chunk(4096))
        {
            if (chunk.Length == 4096)
            {
                if (useCopyToken)
                    writer.Write(BuildCopyTokenChunk());
                else
                {
                    writer.Write((ushort)0x3FFF);
                    writer.Write(chunk);
                }
                continue;
            }

            var literals = chunk.Chunk(8).ToArray();
            writer.Write((ushort)(0xB000 | (chunk.Length + literals.Length - 1)));
            foreach (var group in literals)
            {
                writer.Write((byte)0);
                writer.Write(group);
            }
        }
        return bytes.ToArray();
    }

    private static byte[] BuildCopyTokenChunk()
    {
        // Two literals and a distance-one copy of the preceding 'a' 4094 times.
        return [0x04, 0xB0, 0b100, (byte)'\'', (byte)'a', 0xFB, 0x0F];
    }

    internal sealed record Module(string Name, string Source, string Kind = "Module",
        bool UseCopyToken = false, bool WrongUnicodeName = false, bool MalformedCompression = false, byte[]? CompressedSource = null);
}

file static class VbaTestRecords
{
    public static void Record(this BinaryWriter writer, ushort id, ReadOnlySpan<byte> bytes)
    {
        writer.Write(id);
        writer.Write(bytes.Length);
        writer.Write(bytes);
    }

    public static void Record(this BinaryWriter writer, ushort id, uint value)
    {
        Span<byte> bytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        writer.Record(id, bytes);
    }

    public static void Record(this BinaryWriter writer, ushort id, ushort value)
    {
        Span<byte> bytes = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(bytes, value);
        writer.Record(id, bytes);
    }

    public static void Paired(this BinaryWriter writer, ushort id, ushort unicodeId, string value, string? unicode = null)
    {
        writer.Record(id, Encoding.ASCII.GetBytes(value));
        writer.Record(unicodeId, Encoding.Unicode.GetBytes(unicode ?? value));
    }
}
