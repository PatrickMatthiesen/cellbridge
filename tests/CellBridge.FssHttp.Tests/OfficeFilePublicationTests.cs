using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.FssHttp.Tests;

public sealed class OfficeFilePublicationTests
{
    private static readonly IReadOnlyDictionary<string, string> Attributes = new Dictionary<string, string>();

    [Fact]
    public async Task PutChangesPublishesTheCommittedFileOnceAndIgnoresReplayAndInvalidPackages()
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/test.docx", MinimalDocx.Create(), TestActor.Value));
        var publications = new OfficeFilePublicationProbe(service);
        var graph = await ReadFileGraphAsync(service, initial.ResourceId);
        var invalid = SyntheticWorkload.Save(graph, [1, 2, 3], "full", 0, new Random(1));
        var failed = await ExecuteAsync(service, initial.ResourceId, invalid);
        Assert.True(Assert.Single(failed.Response.SubResponses).Status);
        Assert.Equal(initial.Package, failed.State.Package);
        Assert.Empty(publications.Observed);

        var replacement = MinimalDocx.Create("PutChanges edit");
        var upload = SyntheticWorkload.Save(graph, replacement, "full", 1, new Random(2));
        var saved = await ExecuteAsync(service, initial.ResourceId, upload);
        Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        Assert.False(Assert.Single(saved.AcceptedSaves).IsReplay);
        Assert.Equal(initial.ContentVersion + 1, saved.State.ContentVersion);
        Assert.Equal(initial.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);
        Assert.Equal(replacement, await TestStorage.ReadPackageAsync(service.Provider, saved.State.Package));
        publications.AssertSingle(saved.State);

        var replay = await ExecuteAsync(service, initial.ResourceId, upload);
        Assert.True(Assert.Single(replay.AcceptedSaves).IsReplay);
        publications.AssertSingle(saved.State);
    }

    [Fact]
    public async Task WholeFileSaveAndRestorePublishOnlyNewFileVersions()
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var original = MinimalDocx.Create("Original file");
        var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/test.docx", original, TestActor.Value));
        var publications = new OfficeFilePublicationProbe(service);
        var locks = new SharedDocumentLocks(service);
        const string token = "host-lock";
        Assert.True((await locks.ApplyAsync(initial.ResourceId, HostLockOperation.Acquire, token, TestActor.Value)).Success);

        var noOp = await SaveAsync(original, "no-op");
        Assert.False(noOp.IsReplay);
        Assert.Equal(initial.LatestRevisionNumber, noOp.Revision.RevisionNumber);
        Assert.Equal(1, (await ReadHeadAsync(service, initial.ResourceId)).Counters.WholeFileSaveReceipts);
        Assert.Empty(publications.Observed);

        var replacement = MinimalDocx.Create("Whole file edit");
        using (var stale = new MemoryStream(replacement))
            await Assert.ThrowsAsync<WholeFileSaveConflictException>(async () => await service.SaveWholeFileIfCurrentAsync(
                initial.ResourceId, stale, "stale", TestActor.Value, initial.LifecycleGeneration + 1,
                initial.LatestRevisionNumber, token));
        Assert.Empty(publications.Observed);

        var saved = await SaveAsync(replacement, "save");
        Assert.False(saved.IsReplay);
        Assert.Equal(initial.ContentVersion + 1, saved.Revision.ContentVersion);
        var savedHead = await ReadHeadAsync(service, initial.ResourceId);
        var savePublication = publications.AssertSingle(savedHead);
        Assert.True((await SaveAsync(replacement, "save")).IsReplay);
        publications.AssertSingle(savedHead);
        Assert.True((await locks.ApplyAsync(initial.ResourceId, HostLockOperation.Release, token, TestActor.Value)).Success);

        publications.Observed.Clear();
        var restore = await service.RestoreRevisionAsync(initial.ResourceId, initial.LatestRevisionNumber,
            saved.Revision.RevisionNumber, "restore", TestActor.Value);
        Assert.False(restore.IsReplay);
        Assert.Equal(saved.Revision.ContentVersion + 1, restore.Revision.ContentVersion);
        Assert.Equal(saved.Revision.RevisionNumber + 1, restore.Revision.RevisionNumber);
        Assert.Equal(original, await TestStorage.ReadPackageAsync(service.Provider, restore.Revision.Package));
        var restoredHead = await ReadHeadAsync(service, initial.ResourceId);
        Assert.NotEqual(savePublication.Id, publications.AssertSingle(restoredHead).Id);

        var replay = await service.RestoreRevisionAsync(initial.ResourceId, initial.LatestRevisionNumber,
            saved.Revision.RevisionNumber, "restore", TestActor.Value);
        Assert.True(replay.IsReplay);
        publications.AssertSingle(restoredHead);

        async Task<WholeFileSaveResult> SaveAsync(byte[] bytes, string operation)
        {
            using var content = new MemoryStream(bytes);
            return await service.SaveWholeFileAsync(initial.ResourceId, content, operation, TestActor.Value, token);
        }
    }

    [Fact]
    public async Task MetadataPutChangesAppendsHistoryWithoutPublishingAFileVersion()
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var initial = Assert.IsType<DocumentHead>(await service.CreateAsync("/test.docx", MinimalDocx.Create(), TestActor.Value));
        var publications = new OfficeFilePublicationProbe(service);
        var graph = new GraphFixture("application metadata"u8.ToArray(), blob: true);
        var request = new FsshttpbCellRequest
        {
            DataElementPackage = new(),
            SubRequests =
            {
                new(RequestTypes.PutChanges)
                {
                    RequestId = 1,
                    Data = new PutChangesSubRequestData { StorageIndex = graph.Index, HasAdditionalFlags = true, AdditionalFlagsBits = 1 },
                },
            },
        };
        request.DataElementPackage.DataElements.AddRange(graph.Elements);

        var saved = await service.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.Metadata, request, Attributes, TestActor.Value);

        Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        Assert.Equal(initial.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);
        Assert.Equal(initial.ContentVersion, saved.State.ContentVersion);
        Assert.Equal(initial.Package.PackageDigest, saved.State.Package.PackageDigest);
        Assert.Empty(publications.Observed);

        var fileGraph = await ReadFileGraphAsync(service, initial.ResourceId);
        var upload = SyntheticWorkload.Save(fileGraph, MinimalDocx.Create("Edit after metadata"), "full", 0, new Random(3));
        var fileSave = await ExecuteAsync(service, initial.ResourceId, upload);
        Assert.False(Assert.Single(fileSave.Response.SubResponses).Status);
        Assert.Equal(saved.State.ContentVersion + 1, fileSave.State.ContentVersion);
        Assert.Equal(saved.State.LatestRevisionNumber + 1, fileSave.State.LatestRevisionNumber);
        var publication = publications.AssertSingle(fileSave.State);
        Assert.NotEqual((ulong)publication.ContentVersion, publication.RevisionNumber);
    }

    private static async Task<DocumentHead> ReadHeadAsync(CellBridgeDocumentService service, Guid id) =>
        Assert.IsType<DocumentControlRead>(await service.Provider.Documents.ReadControlAsync(id)).Head;

    private static ValueTask<CellExecution> ExecuteAsync(CellBridgeDocumentService service, Guid id, FsshttpbCellRequest request) =>
        service.ExecuteAsync(id, DocumentPartitionKind.FileContents, request, Attributes, TestActor.Value);

    private static async Task<PartitionGraphSnapshot> ReadFileGraphAsync(CellBridgeDocumentService service, Guid id)
    {
        var query = new FsshttpbCellRequest
        {
            SubRequests =
            {
                new(RequestTypes.QueryChanges)
                {
                    RequestId = 1,
                    Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true },
                },
            },
        };
        var response = (await ExecuteAsync(service, id, query)).Response;
        var index = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(response.SubResponses).Data).StorageIndexExtendedGuid;
        return PartitionGraphSnapshot.Create(response.DataElementPackage!.DataElements, index);
    }
}

internal sealed class OfficeFilePublicationProbe
{
    public OfficeFilePublicationProbe(CellBridgeDocumentService service)
    {
        service.FilePublished += publication =>
        {
            // The in-memory repository takes the same document guard for this read and for publication.
            using var cancellation = new CancellationTokenSource();
            var read = service.Provider.Documents.ReadRevisionAsync(publication.ResourceId, publication.RevisionNumber, cancellation.Token);
            Observed.Add((publication, read.IsCompletedSuccessfully ? read.Result : null));
            cancellation.Cancel();
        };
    }

    public List<(OfficeFilePublication Publication, DocumentRevisionSelection? Committed)> Observed { get; } = [];

    public OfficeFilePublication AssertSingle(DocumentHead expected)
    {
        var (publication, committed) = Assert.Single(Observed);
        Assert.Equal(expected.ResourceId, publication.ResourceId);
        Assert.Equal(expected.LifecycleGeneration, publication.LifecycleGeneration);
        Assert.Equal(expected.ContentVersion, publication.ContentVersion);
        Assert.Equal(expected.LatestRevisionNumber, publication.RevisionNumber);
        Assert.NotEqual(Guid.Empty, publication.Id);

        Assert.NotNull(committed);
        Assert.Equal(expected.ContentVersion, committed.Current.ContentVersion);
        Assert.Equal(expected.LatestRevisionNumber, committed.Current.LatestRevisionNumber);
        Assert.Equal(expected.Package, committed.Current.Package);
        Assert.NotNull(committed.Revision);
        Assert.Equal(expected.Package, committed.Revision.Package);
        return publication;
    }
}
