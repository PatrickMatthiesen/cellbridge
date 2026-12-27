using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.Tests;

public sealed class OneNoteSynchronizationTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task NativeQueriesReadOnlineRootsAfterPortabilityAndEnforceAccess(bool toc)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var book = Guid.NewGuid();
        var section = Guid.NewGuid();
        var name = toc ? "Open Notebook.onetoc2" : "Team.one";
        var source = toc ? OneNoteOnlineFactory.CreateTableOfContents(name, [new("Team.one", section)], book)
            : OneNoteOnlineFactory.CreateSection(name, section, book);
        var url = "/shared/Notes/" + Uri.EscapeDataString(name);
        var initial = Assert.IsType<DocumentHead>(await service.CreateOneNoteFileAsync(url, source, TestActor.Value));
        Assert.True(initial.Package.IsOneNoteOnline);
        Assert.Null(await service.CreateOneNoteFileAsync(url, source, TestActor.Value));
        var expected = OneNoteOnlineStore.Read(source);
        var header = source.Roots.Single(r => !r.Cell.Equals(expected.DataCell)).Cell;
        var query = await Query(service, initial, TestActor.Value, header);
        var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(query.SubResponses).Data);
        Assert.Equal(expected.Header, OneNoteOnlineStore.ReadHeaderCell(query.DataElementPackage!.DataElements, data.StorageIndexExtendedGuid));
        var stranger = new CellBridgeActor(new("tests:other", "other", "Other"));
        var denied = await Query(service, initial, stranger);
        Assert.True(Assert.Single(denied.SubResponses).Status);
        Assert.Empty(denied.DataElementPackage?.DataElements ?? []);
        var unsupported = await Query(service, initial, TestActor.Value, new(new(1, Guid.NewGuid()), new(1, Guid.NewGuid())));
        Assert.True(Assert.Single(unsupported.SubResponses).Status);
        using var files = new PortabilityTests.TemporaryFiles();
        var target = StorageTestDocuments.Memory();
        await new PortableArchive().MigrateAsync(provider, target, files.Path("online.zip"), PortabilityTests.Context);
        var reopened = await Query(new(target), initial, TestActor.Value);
        var result = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(reopened.SubResponses).Data);
        Assert.Equal(source.StorageIndex, result.StorageIndexExtendedGuid);
        var graph = GenericPartitionGraphSnapshot.Create(reopened.DataElementPackage!.DataElements, result.StorageIndexExtendedGuid);
        var actual = OneNoteOnlineStore.Read(graph);
        Assert.Equal(expected.Header, actual.Header);
        Assert.Equal(expected.DataCell, actual.DataCell);
        Assert.Equal(expected.ContentRoot, actual.ContentRoot);
        Assert.Equal(expected.Kind, actual.Kind);
    }

    [Fact]
    public async Task CreationRejectsCrossFormatAndMalformedOnlinePackages()
    {
        var service = new CellBridgeDocumentService(StorageTestDocuments.Memory());
        var section = OneNoteOnlineFactory.CreateSection("Notes.one");
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateOneNoteFileAsync("/Open%20Notebook.onetoc2", section, TestActor.Value).AsTask());
        await Assert.ThrowsAsync<ArgumentException>(() =>
            service.CreateOneNoteFileAsync("/notes.md", section, TestActor.Value).AsTask());
        var bytes = OneNoteOnlinePackage.Encode(section);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/wrong.one", [..bytes, 1], TestActor.Value).AsTask());
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            service.CreateAsync("/short.one", bytes[..^1], TestActor.Value).AsTask());
    }

    private static async Task<FsshttpbResponse> Query(CellBridgeDocumentService service, DocumentHead initial,
        CellBridgeActor actor, CellId? cell = null)
    {
        var request = new FsshttpbCellRequest();
        request.SubRequests.Add(new(RequestTypes.QueryChanges) { RequestId = 1,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true, CellId = cell } });
        var read = await service.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.FileContents, request,
            new Dictionary<string, string>(), actor);
        return read.Response;
    }
}
