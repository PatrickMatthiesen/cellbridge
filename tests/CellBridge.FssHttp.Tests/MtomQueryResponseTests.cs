using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using CellBridge.TestFixtures;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.TestHost;
using Microsoft.Extensions.DependencyInjection;

namespace CellBridge.FssHttp.Tests;

public sealed class MtomQueryResponseTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task LargeQueryMatchesDirectExecutionAndCaptureWithoutRereadingPayloads(bool negotiateHashing)
    {
        using var capture = new CaptureDirectory();
        var content = new BatchContent();
        await using var app = BuildApp(content, capture.Path, hashing: negotiateHashing);
        var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var state = await service.CreateAsync("/shared/stream.bin", DocumentBytes(seed: 1, chunks: 3), TestActor.Value);
        Assert.NotNull(state);
        var partition = (await service.Provider.Documents.ReadPartitionAsync(state.ResourceId, new(0)))!.Partition;
        var cell = new CellId(new(partition.Identity.CellLong.Value, partition.Identity.CellLong.Guid),
            new(partition.Identity.CellShort.Value, partition.Identity.CellShort.Guid));
        var request = new CellStorageRequest
        {
            SoapNamespace = CellStorageRequest.Soap12Namespace,
            Requests = { FileRequest(state.Path, 1,
                CellRequest(1, negotiateHashing ? new RequestHashOptions(IncludeHashes: true) : null,
                    Query(1), new(RequestTypes.QueryAccess) { RequestId = 2 }, Query(3), Query(4, cell: cell)),
                CellRequest(2, Query(5, maximum: 64 * 1024))) },
        };
        var direct = await app.Services.GetRequiredService<CellBridgeRequestProcessor>()
            .ExecuteAsync(request, "http://localhost", TestActor.Value);
        Assert.All(direct.Response.Responses.Single().SubResponses,
            sub => Assert.All(sub.BinaryResponse!.SubResponses, operation => Assert.False(operation.Status)));
        if (negotiateHashing)
            Assert.Contains(direct.Response.Responses.Single().SubResponses[0].BinaryResponse!.DataElementPackage!.DataElements,
                element => element.DataElementType == DataElementType.ObjectGroupDataElementData &&
                    StreamObjectHeaderStart.Parse(new(element.Data!)).Type == StreamObjectTypeHeaderStart.DataElementHash);
        var expected = direct.Response.PrepareMtomMessage();

        await app.StartAsync();
        content.TrackReads = true;
        using var client = TestActor.CreateClient(app.GetTestServer(), "writer");
        using var response = await SendAsync(client, request);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        var body = await response.Content.ReadAsByteArrayAsync();
        var mediaType = response.Content.Headers.ContentType!.ToString();
        Assert.Equal(expected.ContentLength, body.LongLength);
        Assert.Equal(body.LongLength, response.Content.Headers.ContentLength);
        var actualParts = MtomMessageParser.ParseViews(body, mediaType);
        var expectedBody = expected.ToArray();
        var expectedParts = MtomMessageParser.ParseViews(expectedBody, expected.ContentType);
        Assert.Equal(3, actualParts.Count);
        foreach (var (expectedPart, actualPart) in expectedParts.Zip(actualParts))
        {
            Assert.Equal(expectedPart.ContentId, actualPart.ContentId);
            Assert.True(expectedPart.ContentMemory.Span.SequenceEqual(actualPart.ContentMemory.Span));
        }
        // Only the randomly generated multipart boundary may differ. Compare
        // the complete envelope too, including headers and line endings.
        var original = Boundary(expected.ContentType);
        var actual = Boundary(mediaType);
        Assert.Equal(original.Length, actual.Length);
        int position = 0;
        for (int i = 0; i <= expected.PartCount; i++)
        {
            int relative = expectedBody.AsSpan(position).IndexOf(original);
            Assert.True(relative >= 0);
            position += relative;
            actual.CopyTo(expectedBody, position);
            position += actual.Length;
        }
        Assert.True(expectedBody.AsSpan().SequenceEqual(body));
        Assert.True(content.Batches.Count > 1);
        Assert.All(content.Batches, AssertBounded);
        Assert.Contains(content.StreamReads, handle => handle.Length > QueryResponseSpool.BatchBytes);
        var keys = content.Batches.SelectMany(batch => batch).Concat(content.StreamReads).Select(handle => handle.Key).ToArray();
        Assert.Equal(keys.Distinct().Count(), keys.Length);
        Assert.Equal(body, await File.ReadAllBytesAsync(Assert.Single(Directory.GetFiles(capture.Path, "*.response.bin"))));
        string captureType = await File.ReadAllTextAsync(Assert.Single(Directory.GetFiles(capture.Path, "*.response.content-type.txt")));
        Assert.Equal(mediaType, MediaTypeHeaderValue.Parse(captureType).ToString());

        static byte[] Boundary(string type) => Encoding.ASCII.GetBytes("\r\n--" +
            MediaTypeHeaderValue.Parse(type).Parameters.Single(parameter => parameter.Name == "boundary").Value!.Trim('"'));
    }

    [Fact]
    public async Task VerifiedInMemoryPayloadsCanBeReplayedWithoutCopyingThemToDisk()
    {
        var content = new InMemoryContentStore();
        var payload = DocumentBytes(seed: 29, chunks: 2);
        var handle = await content.WriteAsync(new MemoryStream(payload));
        var first = Element(1);
        var second = Element(2);
        await using var spool = new QueryResponseSpool();
        await spool.StageAsync(content, [(first, handle), (second, handle)], int.MaxValue, default);
        Assert.False(spool.IsOnDisk);
        Assert.True(spool.PayloadEquals(first, second, default));
        var copy = spool.Materialize(first);
        Assert.True(spool.PayloadEquals(second, copy, default));
        copy.Data![^1]++;
        Assert.False(spool.PayloadEquals(second, copy, default));
        Assert.Equal(payload, spool.Materialize(first).Data);
        Assert.Null(first.Data);
        Assert.Null(second.Data);

        var response = new FsshttpbResponse { DataElementPackage = new() { DataElements = { first, second } } };
        var part = Assert.IsType<MtomResponseMessage.Part>(spool.PrepareAttachment(response, default));
        using var capture = new MemoryStream();
        await part.WriteToAsync(capture, default);
        Assert.Equal(part.Length, capture.Length);
        Assert.False(spool.IsOnDisk);

        // A later file in the request can spill without invalidating either view.
        var staged = Element(3);
        await StagePayloadAsync(new BatchContent(), spool, staged, copy.Data!);
        Assert.True(spool.IsOnDisk);
        Assert.False(spool.PayloadEquals(second, staged, default));
        using var replay = new MemoryStream();
        await part.WriteToAsync(replay, default);
        Assert.True(capture.GetBuffer().AsSpan(0, (int)capture.Length).SequenceEqual(replay.ToArray()));
        Assert.Equal(payload, await content.ReadVerifiedAsync(handle));

        static DataElement Element(uint id) =>
            new(DataElementType.ObjectDataBLOBDataElementData, new(id, Guid.NewGuid()), new(Guid.NewGuid(), 1));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task DuplicateIndexesLeaveRoomForThePublishedSaveResponse(bool writableScratch)
    {
        var index = new DataElement(DataElementType.StorageIndexDataElementData, new(1, Guid.NewGuid()), SerialNumber.Null)
        {
            Data = StorageIndexPatch.Serialize(Enumerable.Range(1, 2300).Select(i => new StorageIndexMapping(
                StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, new(1, Guid.NewGuid()), null,
                new(2, Guid.NewGuid()), new(Guid.NewGuid(), (ulong)i)))),
        };
        var ack = Payload(2);
        ack.Data = new byte[80];
        using var scratch = new CaptureDirectory();
        Directory.CreateDirectory(scratch.Path);
        string path = Path.Combine(scratch.Path, "test");
        long limit = 3L * index.Data.Length;
        await using var spool = new QueryResponseSpool(limit, () => OpenScratch(path, writableScratch));
        var response = new FsshttpbResponse();
        var assembler = new QueryChangesResponseAssembler(response, limit, spool: spool);

        for (ulong i = 1; i <= 2; i++)
            AppendQuery(i);
        var save = Result(ack, RequestTypes.PutChanges, 3);
        Assert.True(assembler.CanAppend(save.DataElementPackage));
        assembler.AppendSave(save);
        for (ulong i = 4; i <= 8; i++)
            AppendQuery(i);

        Assert.Equal(8, response.SubResponses.Count);
        Assert.All(response.SubResponses, sub => Assert.False(sub.Status));
        Assert.Equal(2, response.DataElementPackage!.DataElements.Count);
        Assert.False(File.Exists(path));
        Assert.Equal(index.Data, response.DataElementPackage.DataElements[0].Data);
        Assert.Same(ack.Data, response.DataElementPackage.DataElements[1].Data);

        void AppendQuery(ulong id) => assembler.Append(Result(new(index.DataElementType, index.DataElementExtendedGuid,
            index.SerialNumber) { Data = index.Data }, RequestTypes.QueryChanges, id));

        static FsshttpbResponse Result(DataElement element, RequestTypes type, ulong id) => new()
        {
            DataElementPackage = new() { DataElements = { element } },
            SubResponses = { new() { RequestId = id, RequestType = type } },
        };
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task RejectedLargeQueriesReleaseScratchForLaterResponses(bool writableScratch)
    {
        using var scratch = new CaptureDirectory();
        Directory.CreateDirectory(scratch.Path);
        var content = new BatchContent();
        await using var app = BuildApp(content, scratch.Path);
        var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var oversized = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/oversized.bin",
            DocumentBytes(seed: 42, chunks: 3), TestActor.Value));
        var first = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/first.bin",
            DocumentBytes(seed: 44, chunks: 1), TestActor.Value));
        var valid = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/valid.bin",
            DocumentBytes(seed: 43, chunks: 1), TestActor.Value));
        content.TrackReads = true;
        string path = Path.Combine(scratch.Path, "spool");
        long limit = 2L * QueryResponseSpool.BatchBytes + 65536;
        await using var spool = new QueryResponseSpool(limit, () => OpenScratch(path, writableScratch));

        var initial = await Execute(first, spool, Query(1));
        Assert.False(Assert.Single(initial.Response.SubResponses).Status);
        var initialPart = Assert.IsType<MtomResponseMessage.Part>(spool.PrepareAttachment(initial.Response, default));
        using var initialWire = new MemoryStream();
        await initialPart.WriteToAsync(initialWire, default);
        long fileLength = writableScratch ? new FileInfo(path).Length : 0;
        int firstReads = content.StreamReads.Count;

        var small = Query(4);
        small.TargetPartitionId = StoredDocument.MetadataPartitionId;
        var overBudget = await Execute(oversized, spool, Query(1), Query(2), Query(3), small);
        Assert.Equal(4, overBudget.Response.SubResponses.Count);
        foreach (var rejected in overBudget.Response.SubResponses.Take(3))
        {
            Assert.True(rejected.Status);
            Assert.Equal((ulong)CellErrorCode.RequestNotSupported, rejected.Error!.ErrorCode);
        }
        Assert.False(overBudget.Response.SubResponses[3].Status);
        Assert.All(overBudget.Response.DataElementPackage!.DataElements, element => Assert.NotNull(element.Data));
        Assert.True(spool.ObservedQueries.ContainsKey(oversized.ResourceId));
        Assert.Contains(content.StreamReads.Skip(firstReads).GroupBy(handle => handle.Key), attempts => attempts.Count() == 3);
        if (writableScratch) Assert.Equal(fileLength, new FileInfo(path).Length);

        var later = await Execute(valid, spool, Query(1));
        Assert.False(Assert.Single(later.Response.SubResponses).Status);
        var part = Assert.IsType<MtomResponseMessage.Part>(spool.PrepareAttachment(later.Response, default));
        int reads = content.Batches.Count + content.StreamReads.Count;
        using var wire = new MemoryStream();
        await part.WriteToAsync(wire, default);
        using var capture = new MemoryStream();
        await part.WriteToAsync(capture, default);
        Assert.Equal(wire.ToArray(), capture.ToArray());
        Assert.Equal(part.Length, wire.Length);
        using var initialReplay = new MemoryStream();
        await initialPart.WriteToAsync(initialReplay, default);
        Assert.Equal(initialWire.ToArray(), initialReplay.ToArray());
        Assert.Equal(reads, content.Batches.Count + content.StreamReads.Count);
        var direct = await Execute(valid, null, Query(1));
        Assert.Equal(direct.Response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11), wire.ToArray());
        if (writableScratch) Assert.InRange(new FileInfo(path).Length, 1, limit);

        ValueTask<CellExecution> Execute(DocumentHead head, QueryResponseSpool? scratchSpool, params FsshttpbCellSubRequest[] operations) =>
            service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, new() { SubRequests = operations.ToList() },
                new Dictionary<string, string>(), TestActor.Value, null, default, head, ownsPackage: false, scratchSpool);
    }

    [Theory]
    [InlineData(DocumentPartitionKind.FileContents)]
    [InlineData(DocumentPartitionKind.Metadata)]
    [InlineData(DocumentPartitionKind.EditorsTable)]
    public async Task IdenticalGeneratedIndexesShareOneBufferAcrossCells(DocumentPartitionKind partition)
    {
        const long limit = 8192;
        var service = new CellBridgeDocumentService(TestStorage.Memory(new() { MaxGraphBytes = limit }));
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/repeated.bin", [1], TestActor.Value));
        await using var spool = new QueryResponseSpool(limit);
        var cells = Enumerable.Range(1, 64).Select(i => CellRequest((ulong)i, Query(1))).ToArray();
        if (partition != DocumentPartitionKind.FileContents)
        {
            var id = partition == DocumentPartitionKind.Metadata
                ? StoredDocument.MetadataPartitionId : StoredDocument.EditorsTablePartitionId;
            foreach (var cell in cells) cell.SubRequestDataAttributes["PartitionID"] = id.ToString("D");
        }
        var request = new CellStorageRequest { Requests = { FileRequest(head.Path, 1, cells) } };
        var processor = new CellBridgeRequestProcessor(service);
        var execution = await processor.ExecuteAsync(request, "http://localhost", TestActor.Value, default, "", spool);
        var responses = Assert.Single(execution.Response.Responses).SubResponses;
        Assert.Equal(cells.Length, responses.Count);
        var elements = responses[0].BinaryResponse!.DataElementPackage!.DataElements;
        if (partition == DocumentPartitionKind.Metadata) Assert.Single(elements);
        var index = Assert.Single(elements, element => element.DataElementType == DataElementType.StorageIndexDataElementData);
        Assert.NotEmpty(index.Data!);
        var mtom = execution.Response.PrepareMtomMessage();
        using var wire = new IndexCountingStream(index.Data!);
        await mtom.WriteToAsync(wire);
        Assert.Equal(mtom.ContentLength, wire.Length);
        Assert.Equal(cells.Length, wire.IndexWrites);
        var parts = MtomMessageParser.ParseViews(wire.ToArray(), mtom.ContentType);
        Assert.Equal(cells.Length + 1, parts.Count);
        foreach (var part in parts.Skip(2))
            Assert.True(parts[1].ContentMemory.Span.SequenceEqual(part.ContentMemory.Span));
        Assert.False(spool.IsOnDisk);
    }

    private sealed class IndexCountingStream(ReadOnlyMemory<byte> index) : MemoryStream
    {
        public int IndexWrites { get; private set; }

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> bytes, CancellationToken cancellationToken = default)
        {
            if (bytes.Equals(index)) IndexWrites++;
            return base.WriteAsync(bytes, cancellationToken);
        }
    }

    [Fact]
    public async Task DistinctGeneratedIndexesReachTheRequestLimitAndPreserveSaveReplay()
    {
        const long limit = 8192;
        var service = new CellBridgeDocumentService(TestStorage.Memory(new() { MaxGraphBytes = limit }));
        var head = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/save.docx", MinimalDocx.Create(), TestActor.Value));
        var query = new FsshttpbCellRequest { SubRequests = { Query(1) } };
        var direct = await ExecuteCellAsync(service, head, query, null);
        var graph = PartitionGraphSnapshot.Create(direct.Response.DataElementPackage!.DataElements, GetIndex(direct).DataElementExtendedGuid);
        var save = SyntheticWorkload.Save(graph, MinimalDocx.Create("Saved"), "full", 1, new Random(12));
        await using var spool = new QueryResponseSpool(limit);
        var first = await ExecuteCellAsync(service, head, query, spool);
        var firstWire = await ReadCellWireAsync(first, spool);
        long inlineBytes = GetIndex(first).Data!.LongLength;

        var saved = await ExecuteCellAsync(service, head, save, spool);
        Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        Assert.False(Assert.Single(saved.AcceptedSaves).IsReplay);
        var ackIndex = GetIndex(saved);
        inlineBytes += ackIndex.Data!.LongLength;
        var ackWire = await ReadCellWireAsync(saved, spool);

        var latest = await ExecuteCellAsync(service, saved.State, query, spool);
        var latestIndex = GetIndex(latest);
        Assert.Equal(ackIndex.DataElementExtendedGuid, latestIndex.DataElementExtendedGuid);
        Assert.False(ackIndex.Data.AsSpan().SequenceEqual(latestIndex.Data));
        inlineBytes += latestIndex.Data!.LongLength;

        int rejected = 0;
        for (int i = 0; i < 64; i++)
        {
            var distinct = Assert.IsType<DocumentHead>(await service.CreateAsync($"/shared/distinct-{i}.bin", [1], TestActor.Value));
            var directDistinct = await ExecuteCellAsync(service, distinct, query, null);
            long indexBytes = GetIndex(directDistinct).Data!.LongLength;
            var result = await ExecuteCellAsync(service, distinct, query, spool);
            if (indexBytes <= limit - inlineBytes)
            {
                Assert.Equal(GetIndex(directDistinct).Data, GetIndex(result).Data);
                inlineBytes += indexBytes;
            }
            else
            {
                var error = Assert.Single(result.Response.SubResponses);
                Assert.True(error.Status);
                Assert.Equal((ulong)CellErrorCode.RequestNotSupported, error.Error!.ErrorCode);
                Assert.Null(result.Response.DataElementPackage);
                rejected++;
            }
        }
        Assert.True(rejected > 0);
        Assert.False(spool.IsOnDisk);

        var current = await ExecuteCellAsync(service, saved.State, query, null);
        var currentGraph = PartitionGraphSnapshot.Create(current.Response.DataElementPackage!.DataElements,
            GetIndex(current).DataElementExtendedGuid);
        var nextSave = SyntheticWorkload.Save(currentGraph, MinimalDocx.Create("Try again"), "full", 2, new Random(13));
        var rejectedSave = await ExecuteCellAsync(service, saved.State, nextSave, spool);
        var saveError = Assert.Single(rejectedSave.Response.SubResponses);
        Assert.True(saveError.Status);
        Assert.Equal((ulong)CellErrorCode.RequestNotSupported, saveError.Error!.ErrorCode);
        Assert.Empty(rejectedSave.AcceptedSaves);

        var replay = await ExecuteCellAsync(service, saved.State, save, spool);
        Assert.True(Assert.Single(replay.AcceptedSaves).IsReplay);
        Assert.Equal(ackWire, await ReadCellWireAsync(replay, spool));
        Assert.Equal(firstWire, await ReadCellWireAsync(first, spool));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NegotiatedHashBuffersCountAgainstTheSharedInlineBudget(bool hashesInsteadOfData)
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory(), hashing: new(new byte[32]));
        var firstHead = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/first.bin", [1], TestActor.Value));
        var secondHead = Assert.IsType<DocumentHead>(await service.CreateAsync("/shared/second.bin", [2], TestActor.Value));
        var plain = new FsshttpbCellRequest { SubRequests = { Query(1) } };
        var hashing = new FsshttpbCellRequest
        {
            HashOptions = new(IncludeHashes: true, HashesInsteadOfData: hashesInsteadOfData),
            SubRequests = { Query(1) },
        };
        var expectedFirst = await ExecuteCellAsync(service, firstHead, hashing, null);
        var expectedSecond = await ExecuteCellAsync(service, secondHead, hashing, null);
        var plainFirst = await ExecuteCellAsync(service, firstHead, plain, null);
        var plainSecond = await ExecuteCellAsync(service, secondHead, plain, null);
        await using var spool = new QueryResponseSpool(InlineBytes(expectedFirst, plainFirst) + InlineBytes(expectedSecond, plainSecond) - 1);
        var first = await ExecuteCellAsync(service, firstHead, hashing, spool);
        var firstWire = expectedFirst.Response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
        Assert.Equal(firstWire, await ReadCellWireAsync(first, spool));

        var beforeRejection = spool.Mark();
        var rejected = await ExecuteCellAsync(service, secondHead, hashing, spool);
        var error = Assert.Single(rejected.Response.SubResponses);
        Assert.True(error.Status);
        Assert.Equal((ulong)CellErrorCode.RequestNotSupported, error.Error!.ErrorCode);
        Assert.Null(rejected.Response.DataElementPackage);
        Assert.Equal(beforeRejection, spool.Mark());

        var second = await ExecuteCellAsync(service, secondHead, plain, spool);
        Assert.Equal(plainSecond.Response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11), await ReadCellWireAsync(second, spool));
        var repeated = await ExecuteCellAsync(service, firstHead, hashing, spool);
        Assert.Equal(firstWire, await ReadCellWireAsync(repeated, spool));
        if (hashesInsteadOfData) Assert.Same(GetGroup(first).Data, GetGroup(repeated).Data);

        long InlineBytes(CellExecution projected, CellExecution raw) =>
            GetIndex(projected).Data!.LongLength + GetGroup(projected).Data!.LongLength -
            (hashesInsteadOfData ? 0 : GetGroup(raw).Data!.LongLength);

        static DataElement GetGroup(CellExecution result) => Assert.Single(result.Response.DataElementPackage!.DataElements,
            element => element.DataElementType == DataElementType.ObjectGroupDataElementData);
    }

    private static ValueTask<CellExecution> ExecuteCellAsync(CellBridgeDocumentService service, DocumentHead head,
        FsshttpbCellRequest request, QueryResponseSpool? spool) =>
        service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request, new Dictionary<string, string>(),
            TestActor.Value, null, default, head, ownsPackage: false, spool);

    private static DataElement GetIndex(CellExecution result)
    {
        Assert.False(Assert.Single(result.Response.SubResponses).Status);
        return Assert.Single(result.Response.DataElementPackage!.DataElements,
            element => element.DataElementType == DataElementType.StorageIndexDataElementData);
    }

    private static async Task<byte[]> ReadCellWireAsync(CellExecution result, QueryResponseSpool spool)
    {
        var part = spool.PrepareAttachment(result.Response, default);
        if (part is null) return result.Response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
        using var wire = new MemoryStream();
        await part.WriteToAsync(wire, default);
        Assert.Equal(part.Length, wire.Length);
        return wire.ToArray();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NegotiatedHashProjectionFitsWithReadOnlyScratch(bool hashesInsteadOfData)
    {
        var content = new BatchContent { TrackReads = true };
        var raw = Assert.Single(StorageManifestBuilder.BuildQueryChangesResponse(1,
            new byte[QueryResponseSpool.MemoryBytes + 10000]).DataElementPackage!.DataElements,
            element => element.DataElementType == DataElementType.ObjectGroupDataElementData);
        var options = new RequestHashOptions(IncludeHashes: true, HashesInsteadOfData: hashesInsteadOfData);
        var hashing = new ProtocolHashingOptions(new byte[32]);
        var expected = ObjectGroupWireHash.Project(raw, options, hashing);
        long limit = Math.Max(raw.Data!.LongLength, expected.GetSerializedLength());
        var handle = await content.WriteAsync(new MemoryStream(raw.Data));
        var staged = new DataElement(raw.DataElementType, raw.DataElementExtendedGuid, raw.SerialNumber);
        await using var spool = new QueryResponseSpool(limit, () => throw new UnauthorizedAccessException());
        await spool.StageAsync(content, [(staged, handle)], int.MaxValue, default);
        var query = new FsshttpbResponse
        {
            DataElementPackage = new() { DataElements = { staged } },
            SubResponses = { new() { RequestId = 1, RequestType = RequestTypes.QueryChanges } },
        };
        var response = new FsshttpbResponse();
        new QueryChangesResponseAssembler(response, limit, options, hashing, spool).Append(query);
        Assert.False(Assert.Single(response.SubResponses).Status);
        var projected = Assert.Single(response.DataElementPackage!.DataElements);
        Assert.Equal(expected.Data, spool.Materialize(projected).Data);
        var part = spool.PrepareAttachment(response, default);
        var expectedWire = new FsshttpbResponse
        {
            DataElementPackage = new() { DataElements = { expected } },
            SubResponses = { Assert.Single(query.SubResponses) },
        }.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
        using var wire = new MemoryStream();
        if (part is null)
            await response.WriteToAsync(wire, FsshttpbSerializationProfile.SharePoint13_11);
        else
            await part.WriteToAsync(wire, default);
        Assert.Equal(expectedWire, wire.ToArray());
        Assert.Single(content.Batches);
        Assert.Empty(content.StreamReads);
    }

    private static FileStream OpenScratch(string path, bool writable) => writable
        ? new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose)
        : throw new UnauthorizedAccessException();

    [Fact]
    public async Task ImmutableWrappersBorrowOnlyTheVerifiedBufferAndDetachTheParserCopy()
    {
        var content = new InMemoryContentStore();
        var bytes = DocumentBytes(seed: 9, chunks: 1);
        var handle = await content.WriteAsync(new MemoryStream(bytes));
        var first = Payload(1);
        var second = Payload(2);
        await using var spool = new QueryResponseSpool(openFile: () => throw new InvalidOperationException("unexpected spill"));
        await Assert.ThrowsAsync<StorageCorruptionException>(() => spool.ReadWrapperAsync(content, first,
            handle with { Sha256 = new string('0', 64) }, int.MaxValue, default).AsTask());
        var parsed = await spool.ReadWrapperAsync(content, first, handle, int.MaxValue, default);
        Assert.Equal(bytes, parsed.Data);
        parsed.Data![0]++;
        await spool.StageAsync(content, [(second, handle)], int.MaxValue, default);
        Assert.True(spool.PayloadEquals(first, second, default));
        Assert.Equal(bytes, spool.Materialize(first).Data);
        Assert.Equal(bytes, await content.ReadVerifiedAsync(handle));
        Assert.False(spool.IsOnDisk);
    }

    [Theory]
    [InlineData("read-only")]
    [InlineData("missing")]
    [InlineData("full")]
    public async Task UnavailableScratchStorageKeepsVerifiedBytesForCaptureAndWire(string failure)
    {
        var content = new BatchContent { TrackReads = true };
        var bytes = DocumentBytes(seed: 12, chunks: 2);
        var handle = await content.WriteAsync(new MemoryStream(bytes));
        int opened = 0;
        using var scratch = new CaptureDirectory();
        Directory.CreateDirectory(scratch.Path);
        // The three-byte prefix, payload and two-byte suffix fill the exact
        // fallback quota. The last page has room for only part of a batch.
        await using var spool = new QueryResponseSpool(bytes.LongLength + 5, openFile: () =>
        {
            opened++;
            return failure switch
            {
                "read-only" => throw new UnauthorizedAccessException(),
                "missing" => throw new DirectoryNotFoundException(),
                _ => new FullFile(Path.Combine(scratch.Path, "test")),
            };
        });
        var prefix = Payload(1);
        var body = Payload(2);
        var suffix = Payload(3);
        await StagePayloadAsync(content, spool, prefix, [1, 2, 3]);
        await spool.StageAsync(content, [(body, handle)], int.MaxValue, default);
        await StagePayloadAsync(content, spool, suffix, [4, 5]);
        if (failure != "full")
            await Assert.ThrowsAsync<StorageQuotaExceededException>(() => StagePayloadAsync(content, spool, Payload(4), [6]));
        await spool.FlushAsync(default);
        Assert.Equal(1, opened);
        Assert.Equal(failure == "full", spool.IsOnDisk);
        Assert.Equal(bytes, spool.Materialize(body).Data);
        Assert.Equal(new byte[] { 1, 2, 3 }, spool.Materialize(prefix).Data);
        Assert.Equal(new byte[] { 4, 5 }, spool.Materialize(suffix).Data);
        var response = new FsshttpbResponse { DataElementPackage = new() { DataElements = { prefix, body, suffix } } };
        var part = Assert.IsType<MtomResponseMessage.Part>(spool.PrepareAttachment(response, default));
        using var capture = new MemoryStream();
        await part.WriteToAsync(capture, default);
        prefix.Data = [1, 2, 3];
        body.Data = bytes;
        suffix.Data = [4, 5];
        var expected = response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
        Assert.Equal(expected.LongLength, part.Length);
        Assert.True(expected.AsSpan().SequenceEqual(capture.ToArray()));
        using var wire = new MemoryStream();
        var writer = System.IO.Pipelines.PipeWriter.Create(wire, new(leaveOpen: true));
        using var output = new MtomPipeStream(writer);
        await part.WriteToAsync(output, default);
        await output.FlushAsync();
        await writer.CompleteAsync();
        Assert.True(expected.AsSpan().SequenceEqual(wire.ToArray()));
        Assert.Single(content.StreamReads);
    }

    [Fact]
    public async Task MissingScratchStorageStillEnforcesTheMemoryLimit()
    {
        var content = new BatchContent();
        var handle = await content.WriteAsync(new MemoryStream(new byte[QueryResponseSpool.BatchBytes + 1]));
        var element = Payload(1);
        await using var spool = new QueryResponseSpool(QueryResponseSpool.BatchBytes, () => throw new IOException());
        await Assert.ThrowsAsync<StorageQuotaExceededException>(() =>
            spool.StageAsync(content, [(element, handle)], int.MaxValue, default).AsTask());
        Assert.Same(element, spool.Materialize(element));
    }

    private static DataElement Payload(uint id) =>
        new(DataElementType.ObjectDataBLOBDataElementData, new(id, Guid.NewGuid()), new(Guid.NewGuid(), 1));

    private static async Task StagePayloadAsync(IContentStore content, QueryResponseSpool spool,
        DataElement element, byte[] bytes)
    {
        using var source = new MemoryStream(bytes);
        var handle = await content.WriteAsync(source);
        await spool.StageAsync(content, [(element, handle)], int.MaxValue, default);
    }

    private sealed class FullFile(string path) :
        FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.Asynchronous)
    {
        private int _writes;

        public override async ValueTask WriteAsync(ReadOnlyMemory<byte> bytes, CancellationToken ct = default)
        {
            if (++_writes == 2)
            {
                await base.WriteAsync(bytes[..7], ct);
                throw new IOException("The temporary volume filled up during a write.");
            }
            await base.WriteAsync(bytes, ct);
        }
    }

    [Fact]
    public async Task BorrowedPayloadsMustPassLengthAndDigestChecksBeforePublication()
    {
        var content = new InMemoryContentStore();
        var payload = DocumentBytes(seed: 30, chunks: 1);
        var handle = await content.WriteAsync(new MemoryStream(payload));
        var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData, new(1, Guid.NewGuid()), SerialNumber.Null);
        await using var spool = new QueryResponseSpool();
        foreach (var invalid in new[] { handle with { Sha256 = new string('0', 64) }, handle with { Length = handle.Length - 1 } })
        {
            await Assert.ThrowsAsync<StorageCorruptionException>(() =>
                spool.StageAsync(content, [(element, invalid)], int.MaxValue, default).AsTask());
            Assert.Equal(0, spool.PayloadLength(element));
        }
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            spool.StageAsync(content, [(element, handle)], int.MaxValue, new CancellationToken(true)).AsTask());
        Assert.Equal(0, spool.PayloadLength(element));
        await spool.StageAsync(content, [(element, handle)], int.MaxValue, default);
        Assert.Equal(payload, spool.Materialize(element).Data);
    }

    [Fact]
    public async Task StagingBoundsBatchCountAndBytesAndSpillsWithoutPopulatingElements()
    {
        var content = new BatchContent();
        var elements = new List<(DataElement Element, ContentHandle Handle)>();
        foreach (int index in Enumerable.Range(0, 133))
        {
            var bytes = new byte[index < 130 ? 4 : QueryResponseSpool.BatchBytes * 3 / 5];
            BitConverter.TryWriteBytes(bytes, index);
            using var source = new MemoryStream(bytes);
            var handle = await content.WriteAsync(source);
            elements.Add((new(DataElementType.ObjectDataBLOBDataElementData, new((uint)index, Guid.NewGuid()),
                new(Guid.NewGuid(), 1)), handle));
        }

        content.TrackReads = true;
        await using var spool = new QueryResponseSpool();
        await spool.StageAsync(content, elements[..130], int.MaxValue, CancellationToken.None);
        Assert.False(spool.IsOnDisk);
        await spool.StageAsync(content, elements[130..], int.MaxValue, CancellationToken.None);
        Assert.True(spool.IsOnDisk);
        Assert.Equal(new[] { 64, 64, 2, 1, 1, 1 }, content.Batches.Select(batch => batch.Length));
        Assert.All(content.Batches, AssertBounded);
        Assert.All(elements, entry =>
        {
            Assert.Null(entry.Element.Data);
            Assert.Equal(entry.Handle.Length, spool.PayloadLength(entry.Element));
        });

        // A later subrequest can read an early wrapper and then stage more data.
        // The read must not move the append position.
        Assert.Equal(130, BitConverter.ToInt32(spool.Materialize(elements[130].Element).Data!));
        var indexElement = Payload(133);
        await StagePayloadAsync(content, spool, indexElement, [1, 2, 3]);
        Assert.Equal(131, BitConverter.ToInt32(spool.Materialize(elements[131].Element).Data!));
        Assert.Equal(new byte[] { 1, 2, 3 }, spool.Materialize(indexElement).Data);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(0)]
    [InlineData(1)]
    public async Task StreamedReadsRejectTruncationWrongDigestsAndExtraBytesBeforePublishingAnExtent(int extra)
    {
        var content = new BatchContent();
        var expected = new byte[QueryResponseSpool.BatchBytes + 1];
        var handle = await content.WriteAsync(new MemoryStream(expected));
        var actual = new byte[expected.Length + extra];
        if (extra == 0) actual[^1]++;
        content.StreamOverride = new MemoryStream(actual);
        var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData, new(1, Guid.NewGuid()), new(Guid.NewGuid(), 1));
        await using var spool = new QueryResponseSpool();
        await Assert.ThrowsAsync<StorageCorruptionException>(() =>
            spool.StageAsync(content, [(element, handle)], int.MaxValue, default).AsTask());
        Assert.False(content.StreamOverride.CanRead);
        Assert.Equal(0, spool.PayloadLength(element));
        content.StreamOverride = null;
        await spool.StageAsync(content, [(element, handle)], int.MaxValue, default);
        Assert.Equal(expected, spool.Materialize(element).Data);
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(true, false)]
    public async Task LateReadsPreserveAuthorizedResultsAndRedactRevokedResults(bool failRead, bool revoke)
    {
        using var capture = new CaptureDirectory();
        var content = new BatchContent();
        var authority = new MutableAuthority();
        await using var app = BuildApp(content, capture.Path, authority);
        var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var first = await CreateExternalAsync(service, "/shared/first.bin", 2);
        var second = await CreateExternalAsync(service, "/shared/second.bin", 3);
        int oversizedReads = 0;
        content.BeforeStreamRead = (handle, _) =>
        {
            if (handle.Length <= QueryResponseSpool.BatchBytes || ++oversizedReads != 2) return ValueTask.CompletedTask;
            if (revoke) authority.Allow = false;
            if (failRead) throw new StorageCorruptionException("Late content read failed.");
            return ValueTask.CompletedTask;
        };
        var request = new CellStorageRequest { Requests =
            { FileRequest(first.Path, 1, CellRequest(1, Query(1))), FileRequest(second.Path, 2, CellRequest(2, Query(2))) } };

        await app.StartAsync();
        content.TrackReads = true;
        using var client = TestActor.CreateClient(app.GetTestServer(), "writer");
        using var response = await SendAsync(client, request);
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(2, oversizedReads);
        var body = await response.Content.ReadAsByteArrayAsync();
        var parts = MtomMessageParser.ParseViews(body, response.Content.Headers.ContentType!.ToString());
        Assert.Equal(revoke ? 1 : 2, parts.Count);
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts[0].ContentMemory.Span));
        XNamespace protocol = CellStorageRequest.Namespace;
        Assert.Equal(revoke ? ["FileUnauthorizedAccess", "FileUnauthorizedAccess"] : new[] { "Success", "CellRequestFail" },
            xml.Descendants(protocol + "SubResponse").Select(sub => (string?)sub.Attribute("ErrorCode")));
        if (revoke)
        {
            Assert.Empty(xml.Descendants().Attributes("ResourceID"));
            Assert.Empty(xml.Descendants(protocol + "SubResponseData"));
        }
        Assert.Equal(body, await File.ReadAllBytesAsync(Assert.Single(Directory.GetFiles(capture.Path, "*.response.bin"))));
        using var summary = JsonDocument.Parse(await File.ReadAllBytesAsync(Assert.Single(Directory.GetFiles(capture.Path, "*.summary.json"))));
        Assert.Equal(revoke ? [JsonValueKind.Null, JsonValueKind.Null] : new[] { JsonValueKind.Object, JsonValueKind.Null },
            summary.RootElement.GetProperty("files").EnumerateArray()
                .Select(file => file.GetProperty("subResponses")[0].GetProperty("binary").ValueKind));
    }

    [Fact]
    public async Task QueryRechecksLifecycleAfterTheLastContentRead()
    {
        using var capture = new CaptureDirectory();
        var content = new BatchContent();
        await using var app = BuildApp(content, capture.Path);
        var service = app.Services.GetRequiredService<CellBridgeDocumentService>();
        var state = Assert.IsType<DocumentHead>(
            await service.CreateAsync("/shared/deleted.bin", DocumentBytes(seed: 5, chunks: 1), TestActor.Value));
        DocumentDeletionStatus? deletion = null;
        content.BeforeStreamRead = async (handle, token) =>
        {
            if (handle.Length <= QueryResponseSpool.BatchBytes) return;
            deletion = await service.DeleteDocumentAsync(state.ResourceId, state.LifecycleGeneration,
                state.StateVersion, TestActor.Value, token);
        };

        await app.StartAsync();
        content.TrackReads = true;
        using var client = TestActor.CreateClient(app.GetTestServer(), "writer");
        using var response = await SendAsync(client, new() { Requests = { FileRequest(state.Path, 1, CellRequest(1, Query(1))) } });
        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(DocumentDeletionStatus.Deleted, deletion);
        var body = await response.Content.ReadAsByteArrayAsync();
        var root = Assert.Single(MtomMessageParser.ParseViews(body, response.Content.Headers.ContentType!.ToString()));
        var xml = XDocument.Parse(Encoding.UTF8.GetString(root.ContentMemory.Span));
        XNamespace protocol = CellStorageRequest.Namespace;
        Assert.Equal("FileUnauthorizedAccess", (string?)Assert.Single(xml.Descendants(protocol + "SubResponse")).Attribute("ErrorCode"));
        Assert.Empty(xml.Descendants().Attributes("ResourceID"));
    }

    [Fact]
    public async Task CancellationWhileReadingLaterPayloadSendsNoHeadersOrCapture()
    {
        using var capture = new CaptureDirectory();
        var content = new BatchContent();
        await using var app = BuildApp(content, capture.Path);
        var state = await app.Services.GetRequiredService<CellBridgeDocumentService>()
            .CreateAsync("/shared/cancel.bin", DocumentBytes(seed: 4, chunks: 2), TestActor.Value);
        Assert.NotNull(state);
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var cancelled = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        int reads = 0;
        content.BeforeStreamRead = async (handle, token) =>
        {
            if (handle.Length <= QueryResponseSpool.BatchBytes || ++reads != 2) return;
            entered.SetResult();
            try { await Task.Delay(Timeout.InfiniteTimeSpan, token); }
            finally { cancelled.SetResult(); }
        };

        await app.StartAsync();
        content.TrackReads = true;
        using var client = TestActor.CreateClient(app.GetTestServer(), "writer");
        using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var sending = SendAsync(client, new() { Requests = { FileRequest(state.Path, 1, CellRequest(1, Query(1))) } },
            cancellation.Token);
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.False(sending.IsCompleted);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => sending);
        await cancelled.Task.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Empty(Directory.GetFiles(capture.Path, "*.response.bin"));
        Assert.Empty(Directory.GetFiles(capture.Path, "*.summary.json"));
    }

    private static void AssertBounded(ContentHandle[] batch)
    {
        Assert.InRange(batch.Length, 1, QueryResponseSpool.BatchElements);
        Assert.InRange(batch.Sum(handle => handle.Length), 1, QueryResponseSpool.BatchBytes);
    }

    private static WebApplication BuildApp(BatchContent content, string captureDirectory, MutableAuthority? authority = null,
        bool hashing = false)
    {
        var storage = new StorageProvider(new InMemoryDocumentRepository(content), content);
        var builder = WebApplication.CreateBuilder();
        builder.WebHost.UseTestServer();
        TestActor.Register(builder.Services);
        if (authority is null)
            builder.Services.AddCellBridge(storage, requireDurability: false, configure: options =>
            {
                options.CaptureDirectory = captureDirectory;
                if (hashing) options.Hashing = new(new byte[32]);
            });
        else
        {
            builder.Services.AddSingleton(authority);
            builder.Services.AddCellBridgeWithExternalAuthorization<MutableAuthority>(storage, requireDurability: false,
                configure: options => options.CaptureDirectory = captureDirectory);
        }
        var app = builder.Build();
        app.UseAuthentication();
        app.UseAuthorization();
        app.MapCellBridge();
        return app;
    }

    private static async Task<DocumentHead> CreateExternalAsync(CellBridgeDocumentService service, string path, int seed) =>
        Assert.IsType<DocumentHead>(await service.ImportExternalAsync(Guid.NewGuid(), path, DocumentBytes(seed, chunks: 1),
            new("test-tenant", "test-workspace"), TestActor.Value.Identity, TestActor.Value));

    private static byte[] DocumentBytes(int seed, int chunks)
    {
        var bytes = new byte[chunks * QueryResponseSpool.BatchBytes + 12345];
        new Random(seed).NextBytes(bytes);
        return bytes;
    }

    private static FsshttpbCellSubRequest Query(ulong id, ulong? maximum = null, CellId? cell = null) =>
        new(RequestTypes.QueryChanges)
        {
            RequestId = id,
            Data = new QueryChangesSubRequestData
                { IncludeStorageManifest = true, IncludeCellChanges = true, MaxDataElements = maximum, CellId = cell },
        };

    private static FssHttpSubRequest CellRequest(ulong token, params FsshttpbCellSubRequest[] operations) =>
        CellRequest(token, null, operations);

    private static FssHttpSubRequest CellRequest(ulong token, RequestHashOptions? hashing, params FsshttpbCellSubRequest[] operations)
    {
        var payload = new FsshttpbCellRequest { SubRequests = operations.ToList(), HashOptions = hashing }.ToByteArray();
        return new()
        {
            Type = SubRequestType.Cell,
            SubRequestToken = token,
            SubRequestDataBinary = payload,
            SubRequestDataAttributes = { ["BinaryDataSize"] = payload.Length.ToString(), ["GetFileProps"] = "true" },
        };
    }

    private static FssHttpRequest FileRequest(string path, ulong token, params FssHttpSubRequest[] subRequests) =>
        new() { Url = "http://localhost" + path, RequestToken = token, SubRequests = subRequests.ToList() };

    private static async Task<HttpResponseMessage> SendAsync(HttpClient client, CellStorageRequest request,
        CancellationToken cancellationToken = default)
    {
        var (type, body) = request.ToMtomMessage();
        using var message = new HttpRequestMessage(HttpMethod.Post, "/_vti_bin/cellstorage.svc")
            { Content = new ByteArrayContent(body) };
        message.Content.Headers.ContentType = MediaTypeHeaderValue.Parse(type);
        return await client.SendAsync(message, HttpCompletionOption.ResponseHeadersRead, cancellationToken);
    }

    private sealed class CaptureDirectory : IDisposable
    {
        public string Path { get; } = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "cellbridge-query-test-" + Guid.NewGuid().ToString("N"));
        public void Dispose()
        {
            if (Directory.Exists(Path)) Directory.Delete(Path, recursive: true);
        }
    }

    private sealed class MutableAuthority : IDocumentAuthorizationProvider
    {
        public string PolicyDomain => "tests:mtom-query";
        public bool Allow { get; set; } = true;
        public ValueTask<DocumentAuthorizationDecision> AuthorizeAsync(DocumentAuthorizationRequest request,
            CancellationToken cancellationToken = default)
        {
            var now = DateTimeOffset.UtcNow;
            return ValueTask.FromResult(new DocumentAuthorizationDecision(Allow, now, now.AddMinutes(1)));
        }
    }

    private sealed class BatchContent : IContentStore, IContentBatchReader
    {
        private readonly InMemoryContentStore _inner = new();
        public bool Durable => false;
        public bool Shared => false;
        public bool TrackReads { get; set; }
        public List<ContentHandle[]> Batches { get; } = [];
        public List<ContentHandle> StreamReads { get; } = [];
        public Func<ContentHandle, CancellationToken, ValueTask>? BeforeStreamRead { get; set; }
        public Stream? StreamOverride { get; set; }

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default) =>
            _inner.WriteAsync(source, cancellationToken);

        public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
        {
            if (TrackReads)
            {
                StreamReads.Add(handle);
                if (BeforeStreamRead is not null) await BeforeStreamRead(handle, cancellationToken);
            }
            return StreamOverride ?? await _inner.OpenReadAsync(handle, cancellationToken);
        }

        public async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(IReadOnlyCollection<ContentHandle> handles,
            CancellationToken cancellationToken = default)
        {
            if (TrackReads) Batches.Add(handles.ToArray());
            var results = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            foreach (var handle in handles)
                results.Add(handle.Key, await _inner.ReadVerifiedAsync(handle, cancellationToken: cancellationToken));
            return results;
        }
    }
}
