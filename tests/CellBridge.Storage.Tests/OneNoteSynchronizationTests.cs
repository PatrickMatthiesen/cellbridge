using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NativePageCommitsSurviveReopenAndAreFencedByAccessLockRevisionAndRetryIdentity(bool postgreSql)
    {
        await using var scope = ProtocolExecutionTestProvider.Create(postgreSql);
        var service = new CellBridgeDocumentService(scope.Provider);
        var fixture = new SectionEdit(withHistory: true);
        var initial = (await service.CreateOneNoteFileAsync($"/shared/{Guid.NewGuid():N}/Notes.one",
            fixture.Before.Graph, TestActor.Value))!;
        var id = initial.ResourceId;
        var link = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);
        var page = Upload([fixture.PageMapping, fixture.PageRevisionMapping], [],
            fixture.PageRevision, fixture.PageGroup, fixture.PageHead);

        var stranger = new CellBridgeActor(new("tests:other", "other", "Other"));
        Assert.Empty((await Put(link, stranger)).AcceptedSaves);
        var locks = new SharedDocumentLocks(service);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Acquire, "other", TestActor.Value)).Success);
        var locked = await Put(link);
        Assert.Empty(locked.AcceptedSaves);
        Assert.NotNull(locked.LockError);
        Assert.True((await locks.ApplyAsync(id, HostLockOperation.Release, "other", TestActor.Value)).Success);
        Assert.Equal(initial.LatestRevisionNumber, (await service.GetDocumentMetadataAsync(id, TestActor.Value))!.LatestRevisionNumber);

        var first = await Put(link);
        Assert.False(Assert.Single(first.AcceptedSaves).IsReplay);
        var ack = Assert.IsType<PutChangesSubResponseData>(Assert.Single(first.Response.SubResponses).Data);
        Assert.NotNull(ack.KnowledgeBytes);
        Assert.NotNull(ack.SerialNumberReassignAllBytes);
        Assert.NotEmpty(ack.KnowledgeBytes);
        Assert.NotEmpty(ack.SerialNumberReassignAllBytes);
        Assert.Equal(initial.LatestRevisionNumber + 1, first.State.LatestRevisionNumber);
        service = new(scope.Provider);
        var retry = await Put(link);
        Assert.True(Assert.Single(retry.AcceptedSaves).IsReplay);
        Assert.Equal(first.State.LatestRevisionNumber, retry.State.LatestRevisionNumber);
        Assert.Equal(ack.KnowledgeBytes, Assert.IsType<PutChangesSubResponseData>(
            Assert.Single(retry.Response.SubResponses).Data).KnowledgeBytes);
        var paged = await Put(page);
        Assert.False(Assert.Single(paged.AcceptedSaves).IsReplay);
        Assert.Equal(first.State.LatestRevisionNumber + 1, paged.State.LatestRevisionNumber);
        Assert.Empty((await Put(link)).AcceptedSaves);
        var resource = new DocumentIdentity.Resource(id);
        var pending = await service.ReadOneNoteFileAsync(resource, null, TestActor.Value);
        Assert.Equal(fixture.History, Assert.Single(pending.PendingCells));
        var complete = await Put(fixture.HistoryUpload());
        Assert.False(Assert.Single(complete.AcceptedSaves).IsReplay);
        Assert.Equal(paged.State.LatestRevisionNumber + 1, complete.State.LatestRevisionNumber);
        await Assert.ThrowsAsync<InvalidOperationException>(() => service.RestoreRevisionAsync(id,
            paged.State.LatestRevisionNumber, complete.State.LatestRevisionNumber, "partial", TestActor.Value).AsTask());
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
            service.ReadOneNoteFileAsync(resource, null, stranger).AsTask());

        var saved = await Read();
        Assert.Equal(3, saved.DataCells.Count);
        Assert.Empty(saved.PendingCells);
        Assert.Contains(fixture.Page, saved.DataCells);
        var originalMapping = ReadMappings(saved.Graph).Single(m => fixture.Page.Equals(m.Cell));
        var edit = Edit("Saved edit");
        var competing = Edit("Concurrent edit");
        var edited = await Put(edit);
        Assert.False(Assert.Single(edited.AcceptedSaves).IsReplay);
        var conflict = await Put(competing);
        Assert.True(Assert.Single(conflict.Response.SubResponses).Status);
        Assert.Empty(conflict.AcceptedSaves);
        var updated = await Read();
        Assert.Equal(Properties([], [], (0x1C001C22, Atom("Saved edit"))), TextOf(updated));
        Assert.NotEqual(saved.Graph.StorageIndex, updated.Graph.StorageIndex);
        await Assert.ThrowsAsync<InvalidOperationException>(() => service.SaveWholeFileIfCurrentAsync(id,
            new MemoryStream(OneNoteOnlinePackage.Encode(saved.Graph)), "replace", TestActor.Value,
            edited.State.LifecycleGeneration, edited.State.LatestRevisionNumber).AsTask());
        var restored = await service.RestoreRevisionAsync(id, complete.State.LatestRevisionNumber,
            edited.State.LatestRevisionNumber, "restore", TestActor.Value);
        Assert.True(restored.Revision.Package.IsOneNoteOnline);
        Assert.Equal(TextOf(saved), TextOf(await Read()));
        Assert.Empty((await Put(edit)).AcceptedSaves);

        byte[] TextOf(OneNoteOnlineStore store) => store.Graph.GetObjectPartitions(fixture.Page, fixture.Text)
            .Single(p => p.Declaration.PartitionId == 1).Content;

        (PutChangesSubRequestData, DataElement[]) Edit(string text)
        {
            var group = Group(NewId(), new Item(fixture.Text, 1, Properties([], [], (0x1C001C22, Atom(text)))));
            var revision = NewId();
            var record = Revision(NewId(), revision, fixture.PageRevisionMapping.Revision!, group.DataElementExtendedGuid);
            var head = Cell(NewId(), revision);
            return Upload([CellMapping(fixture.Page, head), RevisionMapping(revision, record)],
                [originalMapping], record, group, head);
        }

        async Task<OneNoteOnlineStore> Read()
        {
            var result = await Query(new(scope.Provider), initial, TestActor.Value);
            var response = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(result.SubResponses).Data);
            return OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(
                result.DataElementPackage!.DataElements, response.StorageIndexExtendedGuid));
        }

        async Task<CellExecution> Put((PutChangesSubRequestData Put, DataElement[] Elements) upload, CellBridgeActor? actor = null)
        {
            var request = new FsshttpbCellRequest { DataElementPackage = new() { DataElements = [.. upload.Elements] } };
            request.SubRequests.Add(new(RequestTypes.PutChanges) { RequestId = 7, Data = upload.Put });
            return await service.ExecuteAsync(id, DocumentPartitionKind.FileContents, request,
                new Dictionary<string, string>(), actor ?? TestActor.Value);
        }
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
