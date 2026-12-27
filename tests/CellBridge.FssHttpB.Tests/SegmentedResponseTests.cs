using CellBridge.FssHttpB;

public sealed class SegmentedResponseTests
{
    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public async Task SegmentsReusePayloadsAndPreserveBothWireProfiles(FsshttpbSerializationProfile profile)
    {
        var response = new FsshttpbResponse
        {
            DataElementPackage = new(),
            SubResponses = { new() { RequestId = 300, RequestType = RequestTypes.QueryChanges, Status = true,
                Error = new ResponseError(ErrorType.Cell, (ulong)CellErrorCode.RequestNotSupported, "Error") } },
        };
        var random = new Random(9123);
        foreach (var size in new[] { 0, 1, 120_000, 32, 1_000_000 })
        {
            var bytes = new byte[size];
            random.NextBytes(bytes);
            response.DataElementPackage.DataElements.Add(StorageManifestBuilder.BuildObjectDataBlobDataElement(
                new(13, Guid.NewGuid()), new(Guid.NewGuid(), 1234), bytes));
        }
        var expected = response.ToByteArray(profile);
        var segments = response.PrepareSegments(profile);
        foreach (var element in response.DataElementPackage.DataElements.Where(e => e.Data!.Length > 1024))
            Assert.Contains((ReadOnlyMemory<byte>)element.Data!, segments);
        using var output = new MemoryStream();
        await response.WriteToAsync(output, profile);
        Assert.True(output.GetBuffer().AsSpan(0, (int)output.Length).SequenceEqual(expected));

        response.DataElementPackage.DataElements.Clear();
        response.SubResponses.Clear();
        output.SetLength(0);
        foreach (var segment in segments) output.Write(segment.Span);
        Assert.True(output.GetBuffer().AsSpan(0, (int)output.Length).SequenceEqual(expected));
    }

    [Fact]
    public async Task FailureAndPrecancelledResponsesDoNotWriteAnElementPackage()
    {
        var response = new FsshttpbResponse
        {
            Status = true,
            Error = new ResponseError(ErrorType.Cell, (ulong)CellErrorCode.RequestStreamSchemaError, "Invalid"),
            DataElementPackage = new(),
        };
        using var stream = new MemoryStream();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            response.WriteToAsync(stream, cancellationToken: new(true)).AsTask());
        Assert.Empty(stream.ToArray());
        await response.WriteToAsync(stream);
        Assert.Equal(response.ToByteArray(), stream.ToArray());
    }

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public async Task StreamedPackageMatchesRegularFramingAndHonorsCancellation(FsshttpbSerializationProfile profile)
    {
        var response = new FsshttpbResponse
        {
            DataElementPackage = new(),
            SubResponses = { new() { RequestId = 1, RequestType = RequestTypes.QueryChanges, Data = new QueryChangesSubResponseData() },
                new() { RequestId = 2, RequestType = RequestTypes.QueryAccess, Data = new QueryAccessSubResponseData() } },
        };
        var payloads = new Dictionary<DataElement, byte[]>();
        foreach (int size in new[] { 0, 7, 120_000 })
        {
            var element = StorageManifestBuilder.BuildObjectDataBlobDataElement(new((uint)size, Guid.NewGuid()),
                new(Guid.NewGuid(), (ulong)size), new byte[size]);
            if (size == 0) element.Data = [];
            response.DataElementPackage.DataElements.Add(element);
            payloads.Add(element, element.Data!);
        }
        var expected = response.ToByteArray(profile);
        foreach (var element in payloads.Keys) element.Data = null;
        using var output = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        var (length, write) = response.PrepareStreamedPackage(profile, element => payloads[element].LongLength,
            async (element, destination, token) =>
            {
                await destination.WriteAsync(payloads[element], token);
                if (token.CanBeCanceled) await cancellation.CancelAsync();
            }, CancellationToken.None);
        await write(output, CancellationToken.None);
        Assert.Equal(expected.LongLength, length);
        Assert.Equal(expected, output.ToArray());

        output.SetLength(0);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => write(output, cancellation.Token).AsTask());
        Assert.InRange(output.Length, 1, expected.LongLength - 1);
    }
}
