using System.Text;
using CellBridge.FssHttpB;

namespace CellBridge.FssHttpB.Tests;

public sealed class ResponseCodecTests
{
    [Fact]
    public void QueryAccessPreservesChainedStatusesIncludingSuccessfulHResults()
    {
        var access = new QueryAccessSubResponseData
        {
            ReadAccessError = new(ErrorType.HResult, 0) { ChainedError = new(ErrorType.HResult, 0) },
            WriteAccessError = new(ErrorType.HResult, 0x80070005, "Denied")
            {
                ChainedError = new(ErrorType.Win32, 5, "Access denied"),
            },
        };
        var writer = new BinaryWriterEx();
        access.Serialize(writer);
        var wire = writer.ToArray();
        var reader = new BinaryReaderEx(wire);
        var parsed = QueryAccessSubResponseData.Deserialize(reader);
        Assert.Equal(0, reader.Remaining);
        Assert.Null(parsed.ReadAccessError);
        Assert.Equal(0x80070005UL, parsed.WriteAccessError!.ErrorCode);
        Assert.Equal("Denied", parsed.WriteAccessError.ErrorMessage);
        Assert.Equal(ErrorType.Win32, parsed.WriteAccessError.ChainedError!.Type);
        Assert.Equal("Access denied", parsed.WriteAccessError.ChainedError.ErrorMessage);
        var roundTrip = new BinaryWriterEx();
        parsed.Serialize(roundTrip);
        Assert.Equal(wire, roundTrip.ToArray());
    }

    [Fact]
    public void ResponseErrorRejectsExcessiveDepthCyclesAndIncompleteChains()
    {
        var error = new ResponseError(ErrorType.HResult, 0);
        var writer = new BinaryWriterEx();
        error.Serialize(writer);
        var wire = writer.ToArray();
        var open = wire[..^2];
        var deep = Enumerable.Repeat(open, 32).SelectMany(b => b).Concat(wire)
            .Concat(Enumerable.Repeat(wire[^2..], 32).SelectMany(b => b)).ToArray();
        Assert.Throws<InvalidDataException>(() => ResponseError.Deserialize(new BinaryReaderEx(deep)));
        Assert.Throws<EndOfStreamException>(() => ResponseError.Deserialize(new BinaryReaderEx([..open, ..wire])));
        error.ChainedError = error;
        Assert.Throws<InvalidDataException>(() => error.Serialize(new BinaryWriterEx()));
    }

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void CompleteBufferRoundTripsTypedOperationsAndPackage(FsshttpbSerializationProfile profile)
    {
        var owner = Guid.NewGuid();
        var index = new ExGuid(77, owner);
        var response = EditorsTablePartitionBuilder.BuildQueryChangesResponse(1, [], knowledgeSequence: 19);
        var accessError = new ResponseError(ErrorType.HResult, 0x80070005, "Read only");
        response.SubResponses.AddRange([
            new FsshttpbSubResponse
            {
                RequestId = 2, RequestType = RequestTypes.QueryAccess,
                Data = new QueryAccessSubResponseData { WriteAccessError = accessError },
            },
            new FsshttpbSubResponse
            {
                RequestId = 3, RequestType = RequestTypes.PutChanges,
                Data = new PutChangesSubResponseData
                {
                    PutChangesResponse = new PutChangesResponse { AppliedStorageIndexID = index, DataElementAdded = { index } },
                    KnowledgeBytes = BinaryKnowledgeBuilder.FromElements([], index, 5),
                },
            },
            new FsshttpbSubResponse
            {
                RequestId = 4, RequestType = RequestTypes.AllocateExtendedGuidRange,
                Data = new AllocateExtendedGuidRangeSubResponseData { GuidComponent = owner, IntegerRangeMin = 5, IntegerRangeMax = 1008 },
            },
            new FsshttpbSubResponse
            {
                RequestId = 5, RequestType = RequestTypes.PutChanges,
                Status = true, Error = new ResponseError(ErrorType.Cell, (ulong)CellErrorCode.CoherencyFailure),
            },
        ]);

        byte[] wire = response.ToByteArray(profile);
        var decoded = FsshttpbResponse.FromBytes(wire);
        Assert.Equal(wire, decoded.ToByteArray(profile));
        Assert.Equal(response.DataElementPackage!.DataElements.Count, decoded.DataElementPackage!.DataElements.Count);
        Assert.Equal(new ulong[] { 1, 2, 3, 4, 5 }, decoded.SubResponses.Select(s => s.RequestId));
        Assert.Equal(19UL, Assert.IsType<QueryChangesSubResponseData>(decoded.SubResponses[0].Data).CellKnowledgeTo);
        var access = Assert.IsType<QueryAccessSubResponseData>(decoded.SubResponses[1].Data);
        Assert.Null(access.ReadAccessError);
        Assert.Equal(accessError.ErrorCode, access.WriteAccessError!.ErrorCode);
        var put = Assert.IsType<PutChangesSubResponseData>(decoded.SubResponses[2].Data);
        Assert.Equal(index, put.PutChangesResponse!.AppliedStorageIndexID);
        Assert.Equal(index, Assert.Single(put.PutChangesResponse.DataElementAdded));
        var allocation = Assert.IsType<AllocateExtendedGuidRangeSubResponseData>(decoded.SubResponses[3].Data);
        Assert.Equal(owner, allocation.GuidComponent);
        Assert.Equal(1008UL, allocation.IntegerRangeMax);
        Assert.True(decoded.SubResponses[4].Status);
        Assert.Equal((ulong)CellErrorCode.CoherencyFailure, decoded.SubResponses[4].Error!.ErrorCode);
    }

    [Fact]
    public void CompleteBufferRejectsTrailingBytesAndIncorrectResponseLength()
    {
        byte[] wire = new FsshttpbResponse().ToByteArray();
        byte[] padded = [..wire, 0xFF];
        Assert.Throws<InvalidDataException>(() => FsshttpbResponse.FromBytes(padded));

        var reader = new BinaryReaderEx(padded);
        FsshttpbResponse.Deserialize(reader);
        Assert.Equal(1, reader.Remaining);

        wire[14] ^= 0b00000010; // Change the length in the 32-bit response header.
        Assert.Throws<InvalidDataException>(() => FsshttpbResponse.FromBytes(wire));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(127)]
    [InlineData(128)]
    [InlineData(16382)]
    [InlineData(16383)]
    public void ResponseErrorPreservesSupplementalUtf16WireBytes(int length)
    {
        const uint code = 0x80070005;
        // Include a surrogate pair and an unpaired surrogate to exercise UTF-16 fallback.
        string message = length == 0 ? "" : "\U0001F4C4\uD800" + new string('é', length - 3);
        var item = new BinaryWriterEx();
        new Compact64bitInt((ulong)message.Length).Serialize(item);
        item.WriteBytes(Encoding.Unicode.GetBytes(message));
        var expected = new BinaryWriterEx();
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ResponseError, 16).Serialize(expected);
        expected.WriteBytes(new Guid("8454C8F2-E401-405A-A198-A10B6991B56E").ToByteArray());
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.HRESULTError, 4).Serialize(expected);
        expected.WriteUInt32(code);
        new StreamObjectHeaderStart32Bit(StreamObjectTypeHeaderStart.ErrorStringSupplementalInfo, item.Length).Serialize(expected);
        expected.WriteBytes(item.ToArray());
        new StreamObjectHeaderEnd16Bit(StreamObjectTypeHeaderEnd.Error).Serialize(expected);

        var actual = new BinaryWriterEx();
        new ResponseError(ErrorType.HResult, code, message).Serialize(actual);
        Assert.Equal(expected.ToArray(), actual.ToArray());
    }
}
