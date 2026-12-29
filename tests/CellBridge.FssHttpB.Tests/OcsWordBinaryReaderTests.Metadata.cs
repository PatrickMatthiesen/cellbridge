using System.Buffers.Binary;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed partial class OcsWordBinaryReaderTests
{
    private static readonly Dictionary<string, (int Slot, byte[] Bytes)> RequiredNativeMetadata =
        CreateRequiredNativeMetadata();

    [Fact]
    public void ReadsAllSevenNativeExternalStreamsAndDisposesOnlyThoseStreams()
    {
        var streams = Simple(native: true);
        var metadata = DeclareAllNativeMetadata(streams.Word);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);
        var opened = new Dictionary<string, MemoryStream>();

        var document = OcsWordBinaryReader.Read(word, table, CancellationToken.None, name =>
        {
            var stream = new MemoryStream(metadata[name].Bytes, writable: false);
            opened.Add(name, stream);
            return stream;
        });

        var paragraph = Assert.Single(document.Paragraphs);
        Assert.Equal("X", Assert.Single(paragraph.Runs).Text);
        Assert.Equal(0x45678912u, document.DocumentId);
        Assert.Equal(11, document.Defaults.CompatibilityMode);
        Assert.Equal(0x42u, paragraph.ParagraphId);
        Assert.Equal(0x71u, paragraph.TextId);
        Assert.Equal(metadata.Keys.Order(), opened.Keys.Order());
        Assert.All(opened.Values, stream => Assert.False(stream.CanRead));
        Assert.True(word.CanRead);
        Assert.True(table.CanRead);
    }

    [Fact]
    public void RejectsNativeFramesWithoutAnExternalResolver()
    {
        var streams = Simple(native: true);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);

        var error = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None));
        Assert.Contains("external stream resolver", error.Message);
    }

    [Theory]
    [InlineData("Dop")]
    [InlineData("Stsh")]
    [InlineData("Sttbfffn")]
    [InlineData("Rsid")]
    [InlineData("Oss")]
    [InlineData("ColorSchemeMapping")]
    [InlineData("Parids")]
    public void RejectsEveryMissingAdvertisedNativeStream(string missing)
    {
        var streams = Simple(native: true);
        var metadata = DeclareAllNativeMetadata(streams.Word);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);
        var opened = new List<MemoryStream>();

        var error = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None, name =>
            {
                if (name == missing)
                    return null;
                var stream = new MemoryStream(metadata[name].Bytes, writable: false);
                opened.Add(stream);
                return stream;
            }));

        Assert.Contains($"missing OCSB2 external stream {missing}", error.Message);
        Assert.All(opened, stream => Assert.False(stream.CanRead));
        Assert.True(word.CanRead);
        Assert.True(table.CanRead);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(1)]
    public void RejectsAndDisposesNativeStreamsWithMismatchedLengths(int difference)
    {
        var streams = Simple(native: true);
        byte[] stsh = RequiredNativeMetadata["Stsh"].Bytes;
        byte[] changed = new byte[stsh.Length + difference];
        stsh.AsSpan(0, Math.Min(stsh.Length, changed.Length)).CopyTo(changed);
        var changedStream = new MemoryStream(changed, writable: false);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);

        var error = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None,
                name => name == "Stsh" ? changedStream : OpenTestExternal(name)));

        Assert.Contains("Stsh does not match its FIB length", error.Message);
        Assert.False(changedStream.CanRead);
    }

    [Fact]
    public void RejectsUnadvertisedNativeMetadataAndPreservesOrdinaryCallers()
    {
        var streams = Simple(native: true);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);
        var undeclared = new MemoryStream([1], writable: false);

        var error = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None,
                name => name == "Rsid" ? undeclared : OpenTestExternal(name)));

        Assert.Contains("undeclared OCSB2 external stream Rsid", error.Message);
        Assert.False(undeclared.CanRead);

        var (ordinaryWord, ordinaryTable) = Simple();
        using var embeddedWord = new MemoryStream(ordinaryWord, writable: false);
        using var embeddedTable = new MemoryStream(ordinaryTable, writable: false);
        Assert.Single(OcsWordBinaryReader.Read(embeddedWord, embeddedTable, CancellationToken.None,
            _ => throw new InvalidOperationException()).Paragraphs);
    }

    [Theory]
    [InlineData(1, "Stsh")]
    [InlineData(15, "Sttbfffn")]
    [InlineData(31, "Dop")]
    [InlineData(183, "Parids")]
    public void RejectsMissingRequiredNativeFibPairs(int slot, string name)
    {
        var streams = Simple(native: true);
        SetPair(streams.Word, slot, 0, 0);

        var error = Assert.Throws<InvalidDataException>(() => Read(streams));

        Assert.Contains($"missing OCSB2 FIB entry for {name}", error.Message);
    }

    [Fact]
    public void IgnoresUndefinedStyleOriginalAndAbsentTableOffsetsAndReservedDopBit()
    {
        var streams = Simple(native: true);
        SetPair(streams.Word, 0, -1, -1); // Undefined StshfOrig.
        SetPair(streams.Word, 113, -1, 0);
        byte[] dop = (byte[])RequiredNativeMetadata["Dop"].Bytes.Clone();
        dop[6] |= 0x80; // An undefined bit set in several native captures.
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);

        var document = OcsWordBinaryReader.Read(word, table, CancellationToken.None,
            name => name == "Dop" ? new MemoryStream(dop, writable: false) : OpenTestExternal(name));

        Assert.Single(document.Paragraphs);
    }

    [Theory]
    [InlineData(0, 0x04)] // fPMHMainDoc
    [InlineData(5, 0x40)] // fLinkStyles
    [InlineData(5, 0x80)] // fRevMarking
    [InlineData(6, 0x10)] // fLockAtn
    [InlineData(7, 0x02)] // fProtEnabled
    [InlineData(7, 0x40)] // fLockRev
    public void AppliesDopFlagsToNativeAndEmbeddedStreams(int offset, byte flag)
    {
        byte[] dop = (byte[])RequiredNativeMetadata["Dop"].Bytes.Clone();
        dop[offset] |= flag;
        var native = Simple(native: true);
        using var word = new MemoryStream(native.Word, writable: false);
        using var table = new MemoryStream(native.Table, writable: false);
        Func<string, Stream?> resolver = name => name == "Dop"
            ? new MemoryStream(dop, writable: false)
            : OpenTestExternal(name);
        var nativeError = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None, resolver));

        var embedded = Simple();
        SetPair(embedded.Word, 31, embedded.Table.Length, dop.Length);
        var embeddedError = Assert.Throws<InvalidDataException>(() => Read((embedded.Word, [.. embedded.Table, .. dop])));

        Assert.Contains("document protection", nativeError.Message);
        Assert.Equal(nativeError.Message, embeddedError.Message);
    }

    [Fact]
    public void RejectsTruncatedNativeDopEvenWhenItsLengthMatches()
    {
        var streams = Simple(native: true);
        var dop = new byte[83];
        SetPair(streams.Word, 31, 0, dop.Length);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);

        var error = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None,
                name => name == "Dop" ? new MemoryStream(dop, writable: false) : OpenTestExternal(name)));

        Assert.Contains("truncated DopBase", error.Message);
    }

    [Theory]
    [InlineData(0, 0x30, false)] // Default protection mode with enforcement off.
    [InlineData(0x02, 0x30, false)] // Configured style lock with enforcement off.
    [InlineData(0x22, 0x30, true)] // Enforced style lock.
    [InlineData(0, 0x38, true)] // Enforced read-only protection.
    public void ChecksEnforcementInsteadOfRejectingInactiveDop2003Settings(
        byte styleFlags, byte protectionFlags, bool reject)
    {
        var streams = Simple(native: true);
        byte[] dop = (byte[])RequiredNativeMetadata["Dop"].Bytes.Clone();
        dop[594] = styleFlags;
        dop[598] = protectionFlags;
        SetPair(streams.Word, 31, 0, dop.Length);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);
        Func<string, Stream?> resolver = name => name == "Dop"
            ? new MemoryStream(dop, writable: false)
            : OpenTestExternal(name);

        if (reject)
            Assert.Throws<InvalidDataException>(() =>
                OcsWordBinaryReader.Read(word, table, CancellationToken.None, resolver));
        else
            Assert.Single(OcsWordBinaryReader.Read(word, table, CancellationToken.None, resolver).Paragraphs);
    }

    [Fact]
    public void RejectsAnAliasedExternalStreamAndLeavesInputsOpen()
    {
        var streams = Simple(native: true);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);

        var error = Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryReader.Read(word, table, CancellationToken.None, _ => table));

        Assert.Contains("aliases an input stream", error.Message);
        Assert.True(word.CanRead);
        Assert.True(table.CanRead);
    }

    private static MemoryStream? OpenTestExternal(string name) =>
        RequiredNativeMetadata.TryGetValue(name, out var part) ? new MemoryStream(part.Bytes, writable: false) : null;

    private static OcsWordDocument ReadWithNativeParids((byte[] Word, byte[] Table) streams, params int[] marks)
    {
        int characters = BinaryPrimitives.ReadInt32LittleEndian(streams.Word.AsSpan(76));
        byte[] parids = MakeTestParids(characters, marks);
        return ReadWithOverride(streams, "Parids", 183, parids);
    }

    private static OcsWordDocument ReadWithOverride((byte[] Word, byte[] Table) streams, string partName,
        int slot, byte[] part, OcsWordDefaults? expected = null, Stream? previousStyles = null)
    {
        SetPair(streams.Word, slot, 0, part.Length);
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);
        return OcsWordBinaryReader.Read(word, table, CancellationToken.None,
            name => name == partName ? new MemoryStream(part, writable: false) : OpenTestExternal(name),
            expected, previousStyles: previousStyles);
    }

    private static byte[] MakeTestParids(int characters, params int[] marks)
    {
        var bytes = new byte[4 + 12 * marks.Length];
        int pairsOffset = 4 * (marks.Length + 1);
        for (int i = 0; i < marks.Length; i++)
        {
            SetDword(bytes, i * 4, marks[i]);
            SetDword(bytes, pairsOffset + i * 8, i + 1);
            SetDword(bytes, pairsOffset + i * 8 + 4, 0x77777777);
        }
        SetDword(bytes, marks.Length * 4, characters + 2);
        return bytes;
    }

    [Theory]
    [InlineData("size")]
    [InlineData("terminal")]
    [InlineData("mark")]
    [InlineData("zero paragraph ID")]
    [InlineData("high paragraph ID")]
    [InlineData("zero text ID")]
    [InlineData("high text ID")]
    [InlineData("duplicate paragraph ID")]
    public void RejectsMalformedNativeParids(string change)
    {
        // The first paragraph contains a surrogate pair. Its mark is at CP 2.
        var streams = MakeBinary(native: true, [(TextStart, "🙂\r\r", false)],
            [(TextStart, TextStart + 8, [])],
            [(TextStart, TextStart + 6, []), (TextStart + 6, TextStart + 8, [])]);
        byte[] parids = MakeTestParids(4, 2, 3);
        switch (change)
        {
            case "size": parids = parids[..^1]; break;
            case "terminal": SetDword(parids, 8, 4); break;
            case "mark": SetDword(parids, 0, 1); break;
            case "zero paragraph ID": SetDword(parids, 12, 0); break;
            case "high paragraph ID": SetDword(parids, 12, int.MinValue); break;
            case "zero text ID": SetDword(parids, 16, 0); break;
            case "high text ID": SetDword(parids, 16, int.MinValue); break;
            case "duplicate paragraph ID": SetDword(parids, 20, 1); break;
        }

        var error = Assert.Throws<InvalidDataException>(() => ReadWithOverride(streams, "Parids", 183, parids));
        Assert.Contains("Parids", error.Message);
    }

    [Theory]
    [InlineData(11, 0, false)]
    [InlineData(11, 15, true)]
    [InlineData(12, 12, false)]
    [InlineData(14, 14, false)]
    [InlineData(15, 15, false)]
    [InlineData(0, 0, true)]
    [InlineData(13, 13, true)]
    public void ChecksNativeDopCompatibilityAgainstExpectedDefaults(int actual, int expected, bool reject)
    {
        byte[] dop = (byte[])RequiredNativeMetadata["Dop"].Bytes.Clone();
        SetDword(dop, 678, actual);
        var streams = Simple(native: true);
        var defaults = new OcsWordDefaults(CompatibilityMode: expected);
        if (reject)
        {
            var error = Assert.Throws<InvalidDataException>(() => ReadWithOverride(streams, "Dop", 31, dop, defaults));
            Assert.Contains("compatibility mode", error.Message);
        }
        else
        {
            var document = ReadWithOverride(streams, "Dop", 31, dop, defaults);
            Assert.Equal(actual, document.Defaults.CompatibilityMode);
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(int.MinValue)]
    public void RejectsInvalidNativeDocumentIds(int id)
    {
        byte[] dop = (byte[])RequiredNativeMetadata["Dop"].Bytes.Clone();
        SetDword(dop, 674, id);
        var error = Assert.Throws<InvalidDataException>(() => ReadWithOverride(Simple(native: true), "Dop", 31, dop));
        Assert.Contains("document ID", error.Message);
    }

    private static Dictionary<string, (int Slot, byte[] Bytes)> DeclareAllNativeMetadata(byte[] word)
    {
        var metadata = new Dictionary<string, (int Slot, byte[] Bytes)>(RequiredNativeMetadata)
        {
            ["Rsid"] = (113, [0, 0, 0, 0]),
            ["Oss"] = (181, [1]),
            ["ColorSchemeMapping"] = (182, [2])
        };
        foreach (var (_, (slot, bytes)) in metadata)
            SetPair(word, slot, 0, bytes.Length);
        return metadata;
    }

    private static Dictionary<string, (int Slot, byte[] Bytes)> CreateRequiredNativeMetadata()
    {
        using var styles = new MemoryStream();
        using var fonts = new MemoryStream();
        using var dop = new MemoryStream();
        using var parids = new MemoryStream();
        var document = new OcsWordDocument([new([new("X")]) { ParagraphId = 0x42, TextId = 0x71 }])
        {
            DocumentId = 0x45678912
        };
        var output = OcsWordOutput.Discard with
        {
            Styles = styles,
            Fonts = fonts,
            DocumentProperties = dop,
            Paragraphs = parids
        };
        OcsWordBinaryWriter.Write(document, output, CancellationToken.None);
        return new()
        {
            ["Dop"] = (31, dop.ToArray()),
            ["Stsh"] = (1, styles.ToArray()),
            ["Sttbfffn"] = (15, fonts.ToArray()),
            ["Parids"] = (183, parids.ToArray())
        };
    }
}
