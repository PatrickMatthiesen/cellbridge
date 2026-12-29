namespace CellBridge.FssHttpB.Tests;

public sealed class StreamingFileGraphTests
{
    [Fact]
    public async Task StreamsDistinctGroupsInOrderAndPreservesTheBufferedGraph()
    {
        var identity = RetentionAndKnowledgeTests.Identity(Guid.NewGuid());
        byte[] bytes = "abcd1234abcd"u8.ToArray();
        int[] boundaries = [4, 8];
        var expected = FileContentPartitionBuilder.BuildChunkedQueryChangesResponse(
            1, bytes, identity, 1, validatedBoundaries: boundaries);
        using var source = new MemoryStream(bytes, writable: false);
        var emitted = new List<DataElement>();

        var response = await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(
            1, source, identity, 1, boundaries, default, async (group, ct) =>
            {
                await Task.Yield();
                Assert.Equal(4L * (emitted.Count + 1), source.Position);
                emitted.Add(group);
            });

        var metadata = response.DataElementPackage!.DataElements;
        Assert.Equal(2, emitted.Count);
        Assert.Single(metadata, e => e.DataElementType == DataElementType.ObjectGroupDataElementData);
        var all = metadata.Concat(emitted).ToDictionary(e => e.DataElementExtendedGuid);
        Assert.Equal(expected.DataElementPackage!.DataElements.Count, all.Count);
        foreach (var before in expected.DataElementPackage.DataElements)
        {
            var after = all[before.DataElementExtendedGuid];
            Assert.Equal(before.DataElementType, after.DataElementType);
            Assert.Equal(before.SerialNumber, after.SerialNumber);
            Assert.Equal(before.Data, after.Data);
        }
        Assert.Equal(bytes, PartitionGraphSnapshot.Create(all.Values, identity.ObjectDataBlobGuid).Materialize());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(64)]
    public async Task SingleChunkRetainsTheCompleteLegacyGroup(int size)
    {
        var identity = RetentionAndKnowledgeTests.Identity(Guid.NewGuid());
        var bytes = new byte[size];
        using var source = new MemoryStream(bytes, writable: false);
        var response = await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(
            1, source, identity, 1, [], default, (_, _) => throw new InvalidOperationException("Unexpected chunk"));
        var graph = PartitionGraphSnapshot.Create(response.DataElementPackage!.DataElements, identity.ObjectDataBlobGuid);
        Assert.Equal(bytes, graph.Materialize());
    }

    [Fact]
    public async Task PlansTenGiBWithoutNarrowingAndStopsOnSinkCancellation()
    {
        const long length = 10L << 30;
        var lengths = ZipChunking.ChunkLengths(length, []).ToArray();
        Assert.Equal(10_240, lengths.Length);
        Assert.All(lengths, n => Assert.Equal(FsshttpdChunker.DefaultChunkSize, n));
        Assert.Equal(length, lengths.Sum(n => (long)n));

        var identity = RetentionAndKnowledgeTests.Identity(Guid.NewGuid());
        using var source = new FirstChunkStream(length);
        using var abort = new CancellationTokenSource();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
            await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(1, source, identity, 1, [], abort.Token,
                (_, ct) =>
                {
                    Assert.Equal(abort.Token, ct);
                    abort.Cancel();
                    return ValueTask.CompletedTask;
                }));
        Assert.Equal(FsshttpdChunker.DefaultChunkSize, source.Position);
    }

    private sealed class FirstChunkStream(long length) : MemoryStream(new byte[FsshttpdChunker.DefaultChunkSize])
    {
        public override long Length => length;
    }
}
