namespace CellBridge.FssHttpB.Tests;

public sealed class BinaryParsingBoundsTests
{
    [Fact]
    public void NodeProbeTreatsInvalidHeadersAsRawButRejectsTruncatedNodeBodies()
    {
        var writer = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.LeafNodeObject, 40000).Serialize(writer);
        byte[] bytes = writer.ToArray();
        for (int count = 0; count < bytes.Length; count++)
            Assert.Equal(ObjectGroupPayloadKind.Raw, ObjectGroupDataElement.ParseNode(bytes[..count]).Kind);
        Assert.Throws<InvalidDataException>(() => ObjectGroupDataElement.ParseNode(bytes));

        bytes[0] &= 0xFB; // Missing compound bit.
        Assert.Equal(ObjectGroupPayloadKind.Raw, ObjectGroupDataElement.ParseNode(bytes).Kind);
        foreach (byte value in new byte[] { 1, 3, 0xFF })
            Assert.Equal(ObjectGroupPayloadKind.Raw, ObjectGroupDataElement.ParseNode([value, 0, 0, 0]).Kind);
    }

    [Fact]
    public void RawNodeProbesAvoidPerChunkAllocations()
    {
        // End markers, short starts, a non-node, a missing compound bit and a truncated large length.
        byte[][] chunks = [[1], [3], [0], [2, 0], [0, 0], [0xF8, 0], [0xFE, 0, 0xFE, 0xFF, 0x80]];
        long minimum = long.MaxValue;
        for (int attempt = 0; attempt < 3; attempt++)
        {
            long before = GC.GetAllocatedBytesForCurrentThread();
            for (int i = 0; i < 256; i++)
                foreach (var chunk in chunks)
                    _ = ObjectGroupDataElement.ParseNode(chunk);
            minimum = Math.Min(minimum, GC.GetAllocatedBytesForCurrentThread() - before);
        }
        Assert.InRange(minimum, 0, 1024);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    public void PutChangesLeavesTheEnclosingEndHeaderUnread(byte end)
    {
        var writer = new BinaryWriterEx();
        writer.WriteByte(0xFF);
        new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.Knowledge).Serialize(writer);
        new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.Knowledge).Serialize(writer);
        writer.WriteByte(end);
        writer.WriteByte(0);
        var reader = new BinaryReaderEx(writer.ToArray(), 1, writer.Length - 1);
        var data = PutChangesSubResponseData.Deserialize(reader);
        Assert.Equal(writer.ToArray()[1..^2], data.KnowledgeBytes);
        Assert.Equal(2, reader.Remaining);
        Assert.Equal(end, reader.ReadByte());
    }

    [Fact]
    public void PutChangesOwnsTheCompleteSerialReassignmentAndKnowledgeFrames()
    {
        Guid guid = Guid.NewGuid();
        var serials = PutChangesSerialReassignments.Serialize([
            new(DataElementType.ObjectGroupDataElementData, new(1, guid), new(guid, 10)),
            new(DataElementType.ObjectGroupDataElementData, new(2, guid), new(guid, 11)),
        ]);
        var knowledge = BinaryKnowledgeBuilder.FromRanges([], ExGuid.Null, 0);
        byte[] wire = [..serials, ..knowledge];
        var parsed = PutChangesSubResponseData.Deserialize(new(wire));
        Array.Clear(wire);
        Assert.Equal(serials, parsed.SerialNumberReassignAllBytes);
        Assert.Equal(knowledge, parsed.KnowledgeBytes);
    }

    [Fact]
    public void PutChangesRejectsAuthorCountBeforeAllocatingEntries()
    {
        var wire = PutChangesWithAuthors(
            (ulong)PutChangesSubRequestData.MaximumAuthorLogins + 1, []);

        var error = Assert.Throws<InvalidDataException>(() =>
            PutChangesSubRequestData.Deserialize(new(wire)));

        Assert.Contains("Author login count", error.Message);
    }

    [Fact]
    public void PutChangesAcceptsAuthorCountAtLimit()
    {
        string[] authors = Enumerable.Repeat(string.Empty,
            PutChangesSubRequestData.MaximumAuthorLogins).ToArray();

        var parsed = PutChangesSubRequestData.Deserialize(new(PutChangesWithAuthors(
            (ulong)authors.Length, authors)));

        Assert.Equal(authors.Length, parsed.AuthorLogins.Count);
    }

    [Fact]
    public void PutChangesRejectsCumulativeAuthorCharactersBeforeDecodingOversizedEntry()
    {
        string[] authors = [
            new('a', PutChangesSubRequestData.MaximumAuthorLoginCharacters),
            "b",
        ];

        var error = Assert.Throws<InvalidDataException>(() =>
            PutChangesSubRequestData.Deserialize(new(PutChangesWithAuthors(2, authors))));

        Assert.Contains("character limit", error.Message);
    }

    [Theory]
    [InlineData(33)]
    [InlineData(34)]
    [InlineData(1000)]
    public void PutChangesResponseNestingIncludesOuterKnowledgeObject(int levels)
    {
        var wire = new BinaryWriterEx();
        new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.Knowledge, 0).Serialize(wire);
        for (int i = 1; i < levels; i++)
            new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(wire);
        for (int i = 1; i < levels; i++)
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(wire);
        new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.Knowledge).Serialize(wire);
        var bytes = wire.ToArray();
        var reader = new BinaryReaderEx(bytes);
        if (levels == 33)
        {
            Assert.Equal(bytes, PutChangesSubResponseData.Deserialize(reader).KnowledgeBytes);
            Assert.Equal(0, reader.Remaining);
        }
        else
            Assert.Contains("nesting limit", Assert.Throws<InvalidDataException>(() =>
                PutChangesSubResponseData.Deserialize(reader)).Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PutChangesResponseChecksHugeLengthsBeforeOffsetArithmetic(bool child)
    {
        var wire = new BinaryWriterEx();
        if (child)
            new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.Knowledge, 0).Serialize(wire);
        new StreamObjectHeaderStart32Bit(child ? StreamObjectTypeHeaderStart.UserAgentGUID :
            StreamObjectTypeHeaderStart.Knowledge, int.MaxValue).Serialize(wire);
        Assert.Throws<EndOfStreamException>(() => PutChangesSubResponseData.Deserialize(new(wire.ToArray())));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PutChangesResponseRejectsMissingOrWrongKnowledgeEnd(bool wrongEnd)
    {
        var wire = new BinaryWriterEx();
        new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.Knowledge, 0).Serialize(wire);
        if (wrongEnd)
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(wire);
        if (wrongEnd)
            Assert.Throws<InvalidDataException>(() => PutChangesSubResponseData.Deserialize(new(wire.ToArray())));
        else
            Assert.Throws<EndOfStreamException>(() => PutChangesSubResponseData.Deserialize(new(wire.ToArray())));
    }

    [Theory]
    [InlineData(0x80000000UL)]
    [InlineData(0x100000000UL)]
    [InlineData(0x100000001UL)]
    [InlineData(ulong.MaxValue)]
    public void LargeLengthsCannotWrapIntoSupportedLengths(ulong length)
    {
        var header = new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgentGUID,
            StreamObjectHeaderStart.LargeLengthSentinel) { LargeLength = new(length) };
        var wire = new BinaryWriterEx();
        header.Serialize(wire);
        var reader = new BinaryReaderEx(wire.ToArray());
        Assert.Null(StreamObjectHeaderStart.Read(reader, required: false));
        Assert.Equal(0, reader.Position);
        var error = Assert.Throws<InvalidDataException>(() => StreamObjectHeaderStart.Parse(reader));
        Assert.Contains("length", error.Message);
    }

    [Fact]
    public void MaximumSupportedHeaderLengthRemainsRepresentable()
    {
        var wire = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgentGUID, int.MaxValue).Serialize(wire);
        Assert.Equal(int.MaxValue, StreamObjectHeaderStart.Parse(new(wire.ToArray())).Length);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.UserAgentGUID, -1));
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgentGUID, -1));
    }

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current, 33)]
    [InlineData(FsshttpbSerializationProfile.Current, 34)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11, 33)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11, 34)]
    public void DataElementNestingIsBoundedForBothWireProfiles(FsshttpbSerializationProfile profile, int levels)
    {
        var element = NestedElement(levels);
        var wire = new BinaryWriterEx();
        element.Serialize(wire, profile);
        var reader = new BinaryReaderEx(wire.ToArray());
        if (levels == 33)
        {
            Assert.Equal(element.Data, DataElement.Deserialize(reader).Data);
            Assert.Equal(0, reader.Remaining);
        }
        else
        {
            var error = Assert.Throws<InvalidDataException>(() => DataElement.Deserialize(reader));
            Assert.Contains("nesting limit", error.Message);
        }
    }

    [Fact]
    public void DataElementRejectsMismatchedEndAndTruncatedBody()
    {
        var element = NestedElement(1);
        element.Data![^1] = (byte)((int)StreamObjectTypeHeaderEnd.ObjectGroupData << 2 | 1);
        var wire = new BinaryWriterEx();
        element.Serialize(wire);
        Assert.Throws<InvalidDataException>(() => DataElement.Deserialize(new(wire.ToArray())));

        var body = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgentGUID, 64).Serialize(body);
        element.Data = body.ToArray();
        wire = new BinaryWriterEx();
        element.Serialize(wire);
        var error = Assert.Throws<InvalidDataException>(() => DataElement.Deserialize(new(wire.ToArray())));
        Assert.Contains("remaining payload", error.Message);
    }

    [Fact]
    public void DataElementRejectsHugeMetadataLengthBeforeOffsetArithmetic()
    {
        var wire = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.DataElement, int.MaxValue).Serialize(wire);
        var error = Assert.Throws<InvalidDataException>(() => DataElement.Deserialize(new(wire.ToArray())));
        Assert.Contains("metadata length", error.Message);
    }

    [Fact]
    public void DiagnosticParserReportsExcessiveNestingWithoutLosingLaterElements()
    {
        var response = new FsshttpbResponse
        {
            DataElementPackage = new() { DataElements = { NestedElement(1000), NestedElement(1) } },
        };
        var inspected = FsshttpbResponseInspector.Inspect(response.ToByteArray());
        Assert.Equal(2, inspected.DataElements.Count);
        Assert.Contains(inspected.Issues, issue => issue.Contains("nesting limit"));
        Assert.Single(inspected.DataElements[1].Objects);
    }

    private static DataElement NestedElement(int levels)
    {
        var payload = new BinaryWriterEx();
        for (int i = 0; i < levels; i++)
            new StreamObjectHeaderStart16Bit(StreamObjectTypeHeaderStart.ObjectGroupDeclarations, 0).Serialize(payload);
        for (int i = 0; i < levels; i++)
            new StreamObjectHeaderEnd8Bit(StreamObjectTypeHeaderEnd.ObjectGroupDeclarations).Serialize(payload);
        return new((DataElementType)99, new(1, Guid.NewGuid()), SerialNumber.Null) { Data = payload.ToArray() };
    }

    private static byte[] PutChangesWithAuthors(ulong declaredCount, IEnumerable<string> authors)
    {
        var payload = new BinaryWriterEx();
        ExGuid.Null.Serialize(payload);
        ExGuid.Null.Serialize(payload);
        payload.WriteByte(0);
        new BinaryItem().Serialize(payload);
        new Compact64bitInt(declaredCount).Serialize(payload);
        foreach (string author in authors) new StringItem(author).Serialize(payload);
        payload.WriteByte(0);

        var wire = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(
            StreamObjectTypeHeaderStart.PutChangesRequest, payload.Length).Serialize(wire);
        wire.WriteBytes(payload.ToArray());
        return wire.ToArray();
    }
}
