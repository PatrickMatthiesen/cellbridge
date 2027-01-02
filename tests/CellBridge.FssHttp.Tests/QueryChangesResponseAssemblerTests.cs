using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;

namespace CellBridge.FssHttp.Tests;

public sealed class QueryChangesResponseAssemblerTests
{
    private static readonly Guid ElementGuid = new("1380607f-92b7-4030-b8eb-4bc7c13fd321");
    private static readonly ProtocolHashingOptions Hashing = new(new byte[32]);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EmptyPackagesKeepTheCurrentResponsePackage(bool hasEmptyPackage)
    {
        var response = new FsshttpbResponse();
        var element = Blob(1, [1]);
        var assembler = new QueryChangesResponseAssembler(response, element.GetSerializedLength());
        var controls = new QueryChangesSubRequestData { MaxDataElements = 1 };
        var empty = hasEmptyPackage ? new DataElementPackage() : null;

        var firstQuery = Query(1);
        firstQuery.DataElementPackage = empty;
        Assert.False(await assembler.AppendAsync(firstQuery, controls));
        if (hasEmptyPackage)
            Assert.Empty(Assert.IsType<DataElementPackage>(response.DataElementPackage).DataElements);
        else
            Assert.Null(response.DataElementPackage);

        Assert.True(await assembler.AppendAsync(Query(2, element), controls));
        var accepted = Assert.IsType<DataElementPackage>(response.DataElementPackage);
        using IEnumerator<DataElement> elements = accepted.DataElements.GetEnumerator();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        var laterQuery = Query(3);
        laterQuery.DataElementPackage = empty;
        Assert.False(await assembler.AppendAsync(laterQuery, controls, cancellation.Token));
        var save = Result(4, RequestTypes.PutChanges);
        save.DataElementPackage = empty;
        Assert.True(assembler.CanAppend(save.DataElementPackage));
        assembler.AppendSave(save);

        Assert.Same(accepted, response.DataElementPackage);
        Assert.True(elements.MoveNext());
        Assert.Same(element, elements.Current);
        Assert.False(elements.MoveNext());
        Assert.Equal(new ulong[] { 1, 2, 3, 4 }, response.SubResponses.Select(sub => sub.RequestId));
        Assert.All(response.SubResponses, sub => Assert.False(sub.Status));
    }

    [Fact]
    public async Task DisjointPagesFillTheAggregateBudgetInPublicationOrder()
    {
        var elements = Enumerable.Range(1, 200).Select(i => Blob((uint)i, [(byte)i])).ToArray();
        long maximum = elements.Sum(element => element.GetSerializedLength());
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, maximum);
        var controls = new QueryChangesSubRequestData { MaxDataElements = ulong.MaxValue };
        foreach (var element in elements)
            Assert.True(await assembler.AppendAsync(Query(element.DataElementExtendedGuid.Value, element), controls));

        AssertRejected(await assembler.AppendAsync(Query(201, Blob(201, [0]))), response,
            "The combined response payload exceeds the server data-element budget.");
        Assert.Equal(elements, response.DataElementPackage!.DataElements);
        Assert.All(response.SubResponses.Take(elements.Length), sub => Assert.False(sub.Status));
    }

    [Fact]
    public async Task IndexMergesChargeOnlyTheGrowthAndRespectAllOverlappingPages()
    {
        var firstMapping = Mapping(1);
        var secondMapping = Mapping(2);
        var thirdMapping = Mapping(3);
        var first = Index(1, firstMapping);
        var second = Index(2, firstMapping);
        var firstPatch = Index(1, secondMapping);
        var firstMerged = Index(1, firstMapping, secondMapping);
        var secondPatch = Index(2, thirdMapping);
        ulong allowance = (ulong)(firstMerged.GetSerializedLength() + second.GetSerializedLength());
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, long.MaxValue);

        Assert.True(await assembler.AppendAsync(Query(1, first, second), new() { MaxDataElements = allowance }));
        Assert.True(await assembler.AppendAsync(Query(2, firstPatch, firstPatch, second),
            new() { MaxDataElements = ulong.MaxValue }));
        var admitted = response.DataElementPackage!.DataElements.ToArray();
        Assert.Equal(2, admitted.Length);
        Assert.Equal(firstMerged.Data, admitted[0].Data);
        Assert.Same(second, admitted[1]);

        var rejectedSave = Result(3, RequestTypes.PutChanges, secondPatch);
        Assert.False(assembler.CanAppend(rejectedSave.DataElementPackage));
        Assert.Equal(2, response.SubResponses.Count);
        AssertRejected(await assembler.AppendAsync(Query(3, firstPatch, secondPatch)), response,
            "The projected response exceeds an admitted QueryChanges page allowance.");
        Assert.Equal(admitted, response.DataElementPackage.DataElements);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(1024)]
    public async Task SavePreflightLeavesProjectionAndAcknowledgmentForCommit(int rawLength)
    {
        var raw = RawGroup(rawLength);
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, long.MaxValue, new(HashesInsteadOfData: true), Hashing);
        var save = Result(2, RequestTypes.PutChanges, raw);

        Assert.True(assembler.CanAppend(save.DataElementPackage));
        Assert.Null(response.DataElementPackage);
        Assert.Empty(response.SubResponses);
        Assert.True(await assembler.AppendAsync(Query(1, raw), new() { MaxDataElements = ulong.MaxValue }));
        var projected = Assert.Single(response.DataElementPackage!.DataElements);
        Assert.Equal(StreamObjectTypeHeaderStart.DataElementHash, StreamObjectHeaderStart.Parse(new(projected.Data!)).Type);

        Assert.True(assembler.CanAppend(save.DataElementPackage));
        Assert.Same(projected, Assert.Single(response.DataElementPackage.DataElements));
        Assert.Single(response.SubResponses);
        assembler.AppendSave(save);

        Assert.Same(raw, Assert.Single(response.DataElementPackage.DataElements));
        Assert.Equal(new[] { RequestTypes.QueryChanges, RequestTypes.PutChanges }, response.SubResponses.Select(sub => sub.RequestType));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ConflictingImmutableElementRejectsTheWholeIncomingPackage(bool conflictingSerial)
    {
        var original = Blob(1, [1]);
        original.SerialNumber = new(ElementGuid, 1);
        var conflicting = Blob(1, [conflictingSerial ? (byte)1 : (byte)2]);
        conflicting.SerialNumber = new(ElementGuid, conflictingSerial ? 2UL : 1UL);
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, long.MaxValue);
        Assert.True(await assembler.AppendAsync(Query(1, original)));
        var extra = Blob(2, [3]);
        AssertRejected(await assembler.AppendAsync(Query(2, extra, conflicting)), response,
            "Response results contain conflicting immutable data-element identities.");
        Assert.Same(original, Assert.Single(response.DataElementPackage!.DataElements));
        Assert.True(await assembler.AppendAsync(Query(3, extra)));
        Assert.Same(extra, response.DataElementPackage.DataElements[1]);
    }

    [Fact]
    public async Task InlineBudgetKeepsSharedBytesUntilTheLastReferenceIsReplaced()
    {
        var firstMapping = Mapping(1);
        var extraMapping = Mapping(2);
        var original = Index(1, firstMapping);
        var duplicate = Index(2, firstMapping);
        var merged = Index(1, firstMapping, extraMapping);
        byte[] retained = [42];
        long maximum = retained.Length + original.Data!.LongLength + merged.Data!.LongLength;
        await using var spool = new QueryResponseSpool(maximum);
        spool.RetainInline(new() { DataElements = { Blob(3, retained) } });
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, long.MaxValue, spool: spool);

        Assert.True(await assembler.AppendAsync(Query(1, original, duplicate, Blob(4, [42]))));
        Assert.True(await assembler.AppendAsync(Query(2, Index(1, extraMapping))));
        var extra = Blob(5, new byte[original.Data!.Length]);
        var save = Result(3, RequestTypes.PutChanges, extra);
        Assert.False(assembler.CanAppend(save.DataElementPackage));
        AssertRejected(await assembler.AppendAsync(Query(3, extra)), response,
            "The request exceeds the server inline data-element budget.");

        Assert.True(await assembler.AppendAsync(Query(4, Index(2, extraMapping))));
        Assert.Equal(merged.Data, response.DataElementPackage!.DataElements[1].Data);
        Assert.True(assembler.CanAppend(save.DataElementPackage));
        assembler.AppendSave(save);
        Assert.Same(extra, response.DataElementPackage.DataElements[3]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SpilledHashProjectionReadsAsynchronouslyAndMatchesInMemoryOutput(bool hashesInsteadOfData)
    {
        var raw = RawGroup(QueryResponseSpool.MemoryBytes + 10000);
        var diskElement = new DataElement(raw.DataElementType, raw.DataElementExtendedGuid, raw.SerialNumber);
        var content = new StreamedContent();
        using var source = new MemoryStream(raw.Data!);
        var handle = await content.WriteAsync(source);
        var path = Path.Combine(Path.GetTempPath(), $"cellbridge-hash-test-{Guid.NewGuid():N}.tmp");
        TrackingScratch? scratch = null;
        await using var spool = new QueryResponseSpool(openFile: () => scratch = new(path));
        await spool.StageAsync(content, [(diskElement, handle)], int.MaxValue, default);
        Assert.True(spool.IsOnDisk);
        var file = Assert.IsType<TrackingScratch>(scratch);

        var options = new RequestHashOptions(IncludeHashes: true, HashesInsteadOfData: hashesInsteadOfData);
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, long.MaxValue, options, Hashing, spool);
        var query = Query(1, diskElement);

        using var cancellation = new CancellationTokenSource();
        file.BeforeRead = token =>
        {
            Assert.Equal(cancellation.Token, token);
            cancellation.Cancel();
        };
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => assembler.AppendAsync(query,
            cancellationToken: cancellation.Token).AsTask());
        Assert.Equal(1, file.AsyncReads);
        Assert.Null(response.DataElementPackage);
        Assert.Empty(response.SubResponses);

        file.BeforeRead = null;
        Assert.True(await assembler.AppendAsync(query));
        Assert.True(file.AsyncReads > 1);
        Assert.Null(diskElement.Data);

        var inMemory = new FsshttpbResponse();
        var direct = new QueryChangesResponseAssembler(inMemory, long.MaxValue, options, Hashing);
        Assert.True(await direct.AppendAsync(Query(1, raw)));
        var expected = Assert.Single(inMemory.DataElementPackage!.DataElements);
        Assert.Equal(StreamObjectTypeHeaderStart.DataElementHash, StreamObjectHeaderStart.Parse(new(expected.Data!)).Type);
        var part = Assert.IsType<MtomResponseMessage.Part>(spool.PrepareAttachment(response, default));
        using var wire = new MemoryStream();
        await part.WriteToAsync(wire, default);
        Assert.Equal(inMemory.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11), wire.ToArray());
    }

    private static FsshttpbResponse Query(ulong id, params DataElement[] elements) => Result(id, RequestTypes.QueryChanges, elements);

    private static FsshttpbResponse Result(ulong id, RequestTypes type, params DataElement[] elements) => new()
    {
        DataElementPackage = new() { DataElements = elements.ToList() },
        SubResponses = { new() { RequestId = id, RequestType = type } },
    };

    private static DataElement Blob(uint id, byte[] payload) =>
        new(DataElementType.ObjectDataBLOBDataElementData, new(id, ElementGuid), SerialNumber.Null) { Data = payload };

    private static DataElement Index(uint id, params StorageIndexMapping[] mappings) =>
        new(DataElementType.StorageIndexDataElementData, new(id, ElementGuid), SerialNumber.Null)
        { Data = StorageIndexPatch.Serialize(mappings) };

    private static StorageIndexMapping Mapping(uint id) => new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping,
        new(id, ElementGuid), null, new(id + 10, ElementGuid), SerialNumber.Null);

    private static DataElement RawGroup(int length) =>
        Assert.Single(StorageManifestBuilder.BuildQueryChangesResponse(1, new byte[length]).DataElementPackage!.DataElements,
            element => element.DataElementType == DataElementType.ObjectGroupDataElementData);

    private static void AssertRejected(bool admitted, FsshttpbResponse response, string message)
    {
        Assert.False(admitted);
        var sub = response.SubResponses[^1];
        Assert.True(sub.Status);
        Assert.Equal((ulong)CellErrorCode.RequestNotSupported, sub.Error!.ErrorCode);
        Assert.Equal(message, sub.Error.ErrorMessage);
    }

    private sealed class StreamedContent : IContentStore
    {
        private readonly InMemoryContentStore _inner = new();
        public bool Durable => false;
        public bool Shared => false;

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            _inner.WriteAsync(source, cancellationToken);

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) =>
            _inner.OpenReadAsync(handle, cancellationToken);
    }

    private sealed class TrackingScratch(string path) :
        FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 0, FileOptions.Asynchronous | FileOptions.DeleteOnClose)
    {
        internal Action<CancellationToken>? BeforeRead { get; set; }
        internal int AsyncReads { get; private set; }

        public override int Read(Span<byte> buffer) => throw new InvalidOperationException("The spool read synchronously.");

        public override int Read(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("The spool read synchronously.");

        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            AsyncReads++;
            BeforeRead?.Invoke(cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            int read = await RandomAccess.ReadAsync(SafeFileHandle, buffer, Position, cancellationToken);
            Position += read;
            return read;
        }
    }
}
