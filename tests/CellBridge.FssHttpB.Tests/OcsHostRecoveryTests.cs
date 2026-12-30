using System.Text;
using CellBridge.FssHttpB;

namespace CellBridge.FssHttpB.Tests;

public sealed class OcsHostRecoveryTests
{
    private const int QueryChangesOperation = 2;
    private const int VectorClockOperation = 26;
    private const ulong RequestId = 7;
    private const string Session = "124e4567-e89b-12d3-a456-426614174000";

    [Theory]
    [InlineData(0x00)]
    [InlineData(0xF0)]
    [InlineData(0xB8)]
    [InlineData(0x04)]
    [InlineData(0xC0)]
    [InlineData(0x38)]
    [InlineData(0x14)]
    [InlineData(0x88)]
    public void QueryChangesReadsNativeSessionProperties(int prefix)
    {
        byte[] payload = QueryPayload();
        Assert.Equal(136, payload.Length - 1); // The extension follows the QueryChanges flags.
        payload[1] = (byte)prefix;
        byte[] wire = Request(QueryChangesOperation, QueryChild(payload));

        var reader = new BinaryReaderEx(wire);
        var request = FsshttpbCellRequest.Deserialize(reader);

        Assert.Equal(0, reader.Remaining);
        Assert.Equal((ushort)14, request.ProtocolVersion);
        var subRequest = Assert.Single(request.SubRequests);
        Assert.Equal(RequestId, subRequest.RequestId);
        Assert.Equal(RequestTypes.QueryChanges, subRequest.RequestType);
        var query = Assert.IsType<QueryChangesSubRequestData>(subRequest.Data);
        Assert.Equal(Guid.Parse(Session), query.CollaborationSessionId);
        Assert.Equal(Request(QueryChangesOperation, QueryChild(QueryPayload())), request.ToByteArray());
    }

    [Theory]
    [InlineData(2, 0x03)] // One property instead of two.
    [InlineData(3, 0x11)] // Unknown property ID.
    [InlineData(4, 0x89)] // First Binary Item claims 68 bytes instead of 69.
    [InlineData(5, 0x0F)] // Unknown property set GUID.
    [InlineData(21, (byte)'X')] // Unknown property name.
    [InlineData(38, (byte)'z')] // Malformed session GUID in HostOcsWaterline.
    [InlineData(101, (byte)'2')] // Different session GUID in OcsMatch.
    public void QueryChangesRejectsInvalidSessionProperties(int offset, byte value)
    {
        byte[] payload = QueryPayload();
        payload[1] = 0xF0;
        payload[offset] = value;
        var reader = new BinaryReaderEx(Request(QueryChangesOperation, QueryChild(payload)));

        Assert.Throws<InvalidDataException>(() => FsshttpbCellRequest.Deserialize(reader));
    }

    [Fact]
    public void QueryChangesRejectsTruncatedAndTrailingPropertyBytes()
    {
        byte[] payload = QueryPayload();
        payload[1] = 0xF0;
        var truncated = new BinaryReaderEx(Request(QueryChangesOperation, QueryChild(payload[..^1])));
        var trailing = new BinaryReaderEx(Request(QueryChangesOperation, QueryChild([..payload, 0x00])));

        var error = Record.Exception(() => FsshttpbCellRequest.Deserialize(truncated));
        Assert.True(error is InvalidDataException or EndOfStreamException, $"Unexpected truncation result: {error}");
        Assert.Throws<InvalidDataException>(() => FsshttpbCellRequest.Deserialize(trailing));
    }

    [Fact]
    public void VectorClockRequestRoundTripsAnEmptyChild()
    {
        byte[] wire = Request(VectorClockOperation, [0x02, 0x05, 0x00, 0x00]);

        var reader = new BinaryReaderEx(wire);
        var request = FsshttpbCellRequest.Deserialize(reader);

        Assert.Equal(0, reader.Remaining);
        var subRequest = Assert.Single(request.SubRequests);
        Assert.Equal(RequestId, subRequest.RequestId);
        Assert.Equal(RequestTypes.GetCollabVectorClock, subRequest.RequestType);
        Assert.IsType<GetCollabVectorClockRequestData>(subRequest.Data);
        Assert.Equal(wire, request.ToByteArray());
    }

    [Theory]
    [InlineData("0A050000")] // Wrong child tag, with a zero-length payload.
    [InlineData("06050000")] // Compound request child.
    [InlineData("0205020000")] // Unexpected one-byte payload.
    public void VectorClockRequestRejectsMalformedChild(string childHex)
    {
        var reader = new BinaryReaderEx(Request(VectorClockOperation, Convert.FromHexString(childHex)));

        Assert.Throws<InvalidDataException>(() => FsshttpbCellRequest.Deserialize(reader));
    }

    [Fact]
    public void VectorClockResponseRoundTripsAnEmptyBinaryItem()
    {
        byte[] wire = Response([0x0A, 0x05, 0x02, 0x00, 0x00]);

        var reader = new BinaryReaderEx(wire);
        var response = FsshttpbResponse.Deserialize(reader);

        Assert.Equal(0, reader.Remaining);
        Assert.False(response.Status);
        var subResponse = Assert.Single(response.SubResponses);
        Assert.Equal(RequestId, subResponse.RequestId);
        Assert.Equal(RequestTypes.GetCollabVectorClock, subResponse.RequestType);
        Assert.False(subResponse.Status);
        Assert.IsType<GetCollabVectorClockResponseData>(subResponse.Data);
        Assert.Equal(wire, response.ToByteArray());
    }

    [Theory]
    [InlineData("0205020000")] // Wrong child tag, with an empty Binary Item.
    [InlineData("0E05020000")] // Compound response child.
    [InlineData("0A050000")] // Missing Binary Item.
    [InlineData("0A0504000000")] // Extra byte after the empty Binary Item.
    [InlineData("0A05020003")] // Binary Item declares a nonzero length.
    public void VectorClockResponseRejectsMalformedChild(string childHex)
    {
        var reader = new BinaryReaderEx(Response(Convert.FromHexString(childHex)));

        Assert.Throws<InvalidDataException>(() => FsshttpbResponse.Deserialize(reader));
    }

    private static byte[] QueryPayload()
    {
        byte[] propertySet = Convert.FromHexString("0E9E665154E1E64585C90432C2762295");
        return
        [
            0x00, 0x00, 0x05,
            0x10, 0x8B, ..propertySet, ..Encoding.ASCII.GetBytes("HostOcsWaterline_" + Session),
            0x10, 0x7B, ..propertySet, ..Encoding.ASCII.GetBytes("OcsMatch_" + Session),
        ];
    }

    private static byte[] QueryChild(byte[] payload)
    {
        var writer = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit((StreamObjectTypeHeaderStart)0x51, payload.Length) { Compound = 0 }
            .Serialize(writer);
        writer.WriteBytes(payload);
        return writer.ToArray();
    }

    private static byte[] Request(int operation, byte[] child)
    {
        var writer = new BinaryWriterEx();
        writer.WriteUInt16(14);
        writer.WriteUInt16(11);
        writer.WriteUInt64(FsshttpbCellRequest.RequestSignature);
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.Request, 0).Serialize(writer);
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgent, 0).Serialize(writer);
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgentGUID, 16).Serialize(writer);
        writer.WriteBytes(Guid.Empty.ToByteArray());
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.UserAgentVersion, 4).Serialize(writer);
        writer.WriteUInt32(0);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.UserAgent).Serialize(writer);

        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.SubRequest, 3).Serialize(writer);
        new Compact64bitInt(RequestId).Serialize(writer);
        new Compact64bitInt((ulong)operation).Serialize(writer);
        writer.WriteByte(0); // Compact zero priority.
        writer.WriteBytes(child);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.SubRequest).Serialize(writer);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.Request).Serialize(writer);
        return writer.ToArray();
    }

    private static byte[] Response(byte[] child)
    {
        var writer = new BinaryWriterEx();
        writer.WriteUInt16(12);
        writer.WriteUInt16(11);
        writer.WriteUInt64(FsshttpbResponse.ResponseSignature);
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.FsshttpbResponse, 1).Serialize(writer);
        writer.WriteByte(0); // Response status.

        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.FsshttpbSubResponse, 3).Serialize(writer);
        new Compact64bitInt(RequestId).Serialize(writer);
        new Compact64bitInt(VectorClockOperation).Serialize(writer);
        writer.WriteByte(0); // Subresponse status.
        writer.WriteBytes(child);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.SubResponse).Serialize(writer);
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.Response).Serialize(writer);
        return writer.ToArray();
    }
}
