using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;

namespace CellBridge.FssHttp.Tests;

public sealed class IndexedSaveTests
{
    [Fact]
    public async Task IncrementalSavesHashTheResolvedChunksAndReplayTheOriginalReceipt()
    {
        var corpus = new IncrementalOfficeWorkload(256);
        var provider = TestStorage.Memory(new() { MaxDocumentBytes = 256 * 1024 });
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/shared/chunks.docx", corpus.CreateContent(), TestActor.Value))!;
        for (int revision = 1; revision <= 2; revision++)
        {
            var graph = await ReadGraphAsync(service, head);
            var save = corpus.CreateSave(graph, revision);
            var request = save.Request;
            var saved = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
                new Dictionary<string, string>(), TestActor.Value);
            Assert.False(Assert.Single(saved.Response.SubResponses).Status);
            Assert.False(Assert.Single(saved.AcceptedSaves).IsReplay);
            head = saved.State;
            Assert.Equal(save.Content.LongLength, head.Package.Length);
            Assert.Null(head.Package.ContentSha256);
            await using var opened = await provider.Packages.OpenReadAsync(head.Package);
            var map = Assert.IsType<ChunkMapStream>(opened).ChunkMap;
            Assert.Equal(ChunkTreeDigest.Compute(map.Slices.Select(slice => (slice.Length,
                Convert.ToHexStringLower(SHA256.HashData(save.Content.AsSpan((int)slice.StartOffset, slice.Length)))))), head.Package.PackageDigest);
            var receipt = saved.Response.ToByteArray();
            var replayRequest = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(request.ToByteArray()));
            foreach (var element in request.DataElementPackage!.DataElements)
                Array.Fill(element.Data!, (byte)0xA5);
            Assert.Equal(receipt, saved.Response.ToByteArray());
            Assert.Equal(save.Content, await TestStorage.ReadPackageAsync(provider, head.Package));

            var replay = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, replayRequest,
                new Dictionary<string, string>(), TestActor.Value);
            Assert.True(Assert.Single(replay.AcceptedSaves).IsReplay);
            Assert.Equal(receipt, replay.Response.ToByteArray());
        }
    }

    [Fact]
    public async Task MaterializableGraphWithInvalidZipDoesNotPublish()
    {
        var provider = TestStorage.Memory();
        var service = new CellBridgeDocumentService(provider);
        var head = (await service.CreateAsync("/shared/invalid.docx", MinimalDocx.Create(), TestActor.Value))!;
        var request = SyntheticWorkload.Save(await ReadGraphAsync(service, head), [1, 2, 3], "full", 1, new Random(42));
        var result = await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.True(Assert.Single(result.Response.SubResponses).Status);
        Assert.Empty(result.AcceptedSaves);
        Assert.Equal(head.Package, (await provider.Documents.ReadControlAsync(head.ResourceId))!.Head.Package);
    }

    private static async Task<PartitionGraphSnapshot> ReadGraphAsync(CellBridgeDocumentService service, DocumentHead head)
    {
        var query = new FsshttpbCellRequest { SubRequests = { new(RequestTypes.QueryChanges) { RequestId = 1,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true } } } };
        var response = (await service.ExecuteAsync(head.ResourceId, DocumentPartitionKind.FileContents, query,
            new Dictionary<string, string>(), TestActor.Value)).Response;
        var index = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(response.SubResponses).Data).StorageIndexExtendedGuid;
        return PartitionGraphSnapshot.Create(response.DataElementPackage!.DataElements, index);
    }
}
