using System.Collections.Concurrent;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.Storage.Tests;

public sealed class OneNoteConcurrentSynchronizationTests
{
    [Fact]
    public Task ConcurrentPageEditsRejectTheStaleWriterAndAllowRebase() => CheckAsync(postgreSql: false);

    internal static async Task CheckAsync(bool postgreSql)
    {
        await using var scope = ProtocolExecutionTestProvider.Create(postgreSql);
        var provider = scope.Provider;
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(45));
        var ct = timeout.Token;
        var owner = TestActor.Value;
        var firstActor = new CellBridgeActor(new("tests:onenote-first", "first", "First editor"), CanCreate: false);
        var secondActor = new CellBridgeActor(new("tests:onenote-second", "second", "Second editor"), CanCreate: false);
        var reader = new CellBridgeActor(new("tests:onenote-reader", "reader", "Reader"), CanCreate: false);
        var ownerService = new CellBridgeDocumentService(provider);
        var fixture = new SectionEdit();
        var section = Assert.IsType<DocumentHead>(await ownerService.CreateOneNoteFileAsync(
            $"/shared/{Guid.NewGuid():N}/Notes.one", fixture.Before.Graph, owner, ct));
        var id = section.ResourceId;
        var resource = new DocumentIdentity.Resource(id);
        ulong requestId = 0;
        var link = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);
        AssertAccepted(await PutAsync(ownerService, id, owner, ++requestId, link, ct));
        var page = Upload([fixture.PageMapping, fixture.PageRevisionMapping], [],
            fixture.PageRevision, fixture.PageGroup, fixture.PageHead);
        AssertAccepted(await PutAsync(ownerService, id, owner, ++requestId, page, ct));
        await GrantAsync(firstActor, DocumentAccess.Read | DocumentAccess.Write);
        await GrantAsync(secondActor, DocumentAccess.Read | DocumentAccess.Write);
        await GrantAsync(reader, DocumentAccess.Read);

        var gate = new ConcurrentPublication(provider.Documents);
        var gatedProvider = new StorageProvider(gate, provider.Content, provider.Limits);
        var first = new CellBridgeDocumentService(gatedProvider);
        var second = new CellBridgeDocumentService(gatedProvider);
        var firstView = await QueryAsync(first, id, firstActor, ++requestId, ct);
        var secondView = await QueryAsync(second, id, secondActor, ++requestId, ct);
        var originalMapping = PageMapping(firstView, fixture.Page);
        Assert.Equal(originalMapping, PageMapping(secondView, fixture.Page));
        AssertPage(firstView, fixture, fixture.PageRevisionMapping.Revision!, "First draft");
        AssertPage(secondView, fixture, fixture.PageRevisionMapping.Revision!, "First draft");

        var readOnlyView = await QueryAsync(ownerService, id, reader, ++requestId, ct);
        Assert.Equal(originalMapping, PageMapping(readOnlyView, fixture.Page));
        var readOnly = Edit(readOnlyView, "Read-only edit");
        AssertRejected(await PutAsync(ownerService, id, reader, ++requestId, readOnly.Upload, ct),
            ErrorType.HResult, CellBridgeAuthorization.AccessDeniedHResult);
        var before = Assert.IsType<NormalizedDocumentSnapshot>(await provider.Documents.ExportDocumentAsync(id, ct));
        var baseline = before.Current.Head;

        var firstEdit = Edit(firstView, "First editor's text");
        var secondEdit = Edit(secondView, "Second editor's text");
        var firstRequest = ++requestId;
        var secondRequest = ++requestId;
        var results = await Task.WhenAll(
            PutAsync(first, id, firstActor, firstRequest, firstEdit.Upload, ct),
            PutAsync(second, id, secondActor, secondRequest, secondEdit.Upload, ct)).WaitAsync(ct);

        var winningResult = Assert.Single(results, result => !result.AcceptedSaves.IsEmpty);
        var losingResult = Assert.Single(results, result => result.AcceptedSaves.IsEmpty);
        var firstWon = ReferenceEquals(winningResult, results[0]);
        var winningActor = firstWon ? firstActor : secondActor;
        var losingActor = firstWon ? secondActor : firstActor;
        var winningEdit = firstWon ? firstEdit : secondEdit;
        var losingEdit = firstWon ? secondEdit : firstEdit;
        var accepted = AssertAccepted(winningResult);
        AssertRejected(losingResult, ErrorType.Cell, (ulong)CellErrorCode.CoherencyFailure);
        Assert.Collection(gate.Attempts.OrderBy(attempt => attempt.Receipt.OwnerSubject, StringComparer.Ordinal),
            attempt => AssertPublication(attempt, firstActor),
            attempt => AssertPublication(attempt, secondActor));

        await using var reopened = postgreSql ? ProtocolExecutionTestProvider.Create(postgreSql: true) : null;
        var recoveredProvider = reopened?.Provider ?? provider;
        var recovered = new CellBridgeDocumentService(recoveredProvider);
        var winningRevision = baseline.LatestRevisionNumber + 1;
        var saved = await recovered.ReadOneNoteFileAsync(resource, null, reader, ct);
        AssertPage(saved, fixture, winningEdit.Revision, winningEdit.Text);
        AssertStandaloneText(saved, fixture, winningEdit.Text);

        var winningRequest = firstWon ? firstRequest : secondRequest;
        var replay = await PutAsync(recovered, id, winningActor, winningRequest, winningEdit.Upload, ct);
        Assert.Equal(accepted with { IsReplay = true }, AssertAccepted(replay, isReplay: true));
        Assert.Equal(winningResult.Response.ToByteArray(), replay.Response.ToByteArray());
        AssertRejected(await PutAsync(recovered, id, losingActor, winningRequest, winningEdit.Upload, ct),
            ErrorType.HResult, CellBridgeAuthorization.AccessDeniedHResult);

        var losingClient = new CellBridgeDocumentService(recoveredProvider);
        var refreshed = await QueryAsync(losingClient, id, losingActor, ++requestId, ct);
        Assert.NotEqual(originalMapping, PageMapping(refreshed, fixture.Page));
        Assert.Equal(PageMapping(saved, fixture.Page), PageMapping(refreshed, fixture.Page));
        AssertPage(refreshed, fixture, winningEdit.Revision, winningEdit.Text);
        var afterRace = await AssertPublishedAsync(before, accepted, winningActor);
        Assert.Equal(winningRevision, afterRace.Current.Head.LatestRevisionNumber);

        var retry = Edit(refreshed, losingEdit.Text);
        var retried = AssertAccepted(await PutAsync(losingClient, id, losingActor, ++requestId, retry.Upload, ct));
        var final = await AssertPublishedAsync(afterRace, retried, losingActor);
        Assert.Equal(winningRevision + 1, final.Current.Head.LatestRevisionNumber);
        var latest = await recovered.ReadOneNoteFileAsync(resource, null, reader, ct);
        AssertPage(latest, fixture, retry.Revision, retry.Text);
        var mappings = ReadMappings(latest.Graph);
        Assert.Contains(mappings, mapping => winningEdit.Revision.Equals(mapping.Revision));
        Assert.DoesNotContain(mappings, mapping => losingEdit.Revision.Equals(mapping.Revision));
        AssertStandaloneText(latest, fixture, retry.Text);
        var historical = await recovered.ReadOneNoteFileAsync(resource, winningRevision, reader, ct);
        AssertPage(historical, fixture, winningEdit.Revision, winningEdit.Text);

        async Task GrantAsync(CellBridgeActor actor, DocumentAccess access)
        {
            var sharing = Assert.IsType<DocumentSharingSnapshot>(
                await ownerService.GetSharingAsync(id, section.LifecycleGeneration, owner, ct));
            Assert.Equal(DocumentSharingUpdateStatus.Applied, await ownerService.SetRecipientGrantAsync(
                id, sharing.LifecycleGeneration, sharing.AuthorityGeneration, owner, actor.Identity, access, ct));
        }

        (ExGuid Revision, string Text, (PutChangesSubRequestData Put, DataElement[] Elements) Upload)
            Edit(OneNoteOnlineStore view, string content)
        {
            var group = Group(NewId(), new Item(fixture.Text, 1, TextProperties(content)));
            var revision = NewId();
            var record = Revision(NewId(), revision, view.Graph.GetCurrentRevision(fixture.Page),
                group.DataElementExtendedGuid);
            var head = Cell(NewId(), revision);
            return (revision, content, Upload([CellMapping(fixture.Page, head), RevisionMapping(revision, record)],
                [PageMapping(view, fixture.Page)], record, group, head));
        }

        void AssertPublication(PreparedDocumentPublication attempt, CellBridgeActor actor)
        {
            Assert.Equal(actor.Identity.Subject, attempt.Receipt.OwnerSubject);
            Assert.Equal(baseline.LatestRevisionNumber, attempt.Fence.ExpectedRevisionNumber);
            Assert.Equal(baseline.StateVersion, attempt.Fence.PreparedStateVersion);
        }

        async Task<NormalizedDocumentSnapshot> AssertPublishedAsync(NormalizedDocumentSnapshot prior,
            AcceptedSave save, CellBridgeActor actor)
        {
            var current = Assert.IsType<NormalizedDocumentSnapshot>(await recoveredProvider.Documents.ExportDocumentAsync(id, ct));
            Assert.Equal(prior.Current.Head.ContentVersion + 1, current.Current.Head.ContentVersion);
            Assert.Equal(save.Package, current.Current.Head.Package);
            var revision = Assert.Single(current.ApplicationRevisions.ExceptBy(
                prior.ApplicationRevisions.Select(revision => revision.RevisionNumber), revision => revision.RevisionNumber));
            Assert.Equal(prior.ApplicationRevisions.Length + 1, current.ApplicationRevisions.Length);
            Assert.Equal(current.Current.Head.LatestRevisionNumber, revision.RevisionNumber);
            Assert.Equal(actor.Identity.Subject, revision.Author.Subject);
            Assert.Equal(save.Package, revision.Package);
            var receipt = Assert.Single(current.Receipts.ExceptBy(
                prior.Receipts.Select(receipt => receipt.Operation), receipt => receipt.Operation));
            Assert.Equal(prior.Receipts.Length + 1, current.Receipts.Length);
            Assert.Equal(save.OperationKey, receipt.Operation.OperationKey);
            Assert.Equal(actor.Identity.Subject, receipt.OwnerSubject);
            Assert.Equal(revision.RevisionNumber, receipt.RevisionNumber);
            return current;
        }
    }

    private static StorageIndexMapping PageMapping(OneNoteOnlineStore store, CellId page) =>
        Assert.Single(ReadMappings(store.Graph), mapping => page.Equals(mapping.Cell));

    private static byte[] TextProperties(string text) => Properties([], [], (0x1C001C22, Atom(text)));

    private static void AssertPage(OneNoteOnlineStore store, SectionEdit fixture, ExGuid revision, string text)
    {
        Assert.Empty(store.PendingCells);
        Assert.Equal(fixture.Page, Assert.Single(store.DataCells, cell => !cell.Equals(store.DataCell)));
        Assert.Equal(revision, store.Graph.GetCurrentRevision(fixture.Page));
        Assert.Equal(TextProperties(text), PageText(store, fixture.Page, fixture.Text));
    }

    private static void AssertStandaloneText(OneNoteOnlineStore store, SectionEdit fixture, string text)
    {
        var exported = OneNoteStandaloneWriter.Write(store);
        var imported = OneNoteOnlineStore.Read(
            OneNoteStandaloneReader.Read(exported, "Notes.one"), OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(store.Header.FileId, imported.Header.FileId);
        Assert.Empty(imported.PendingCells);
        var page = Assert.Single(imported.DataCells, cell => !cell.Equals(imported.DataCell));
        var properties = new BinaryReaderEx(PageText(imported, page, fixture.Text));
        Assert.Equal(0x80000000u, properties.ReadUInt32());
        Assert.Equal(1, properties.ReadUInt16());
        Assert.Equal(0x1C001C22u, properties.ReadUInt32());
        int length = checked((int)properties.ReadUInt32());
        Assert.Equal(text, Encoding.Unicode.GetString(properties.ReadMemory(length).Span));
    }

    private static byte[] PageText(OneNoteOnlineStore store, CellId page, ExGuid text) =>
        Assert.Single(store.Graph.GetObjectPartitions(page, text), partition => partition.Declaration.PartitionId == 1).Content;

    private static async Task<OneNoteOnlineStore> QueryAsync(CellBridgeDocumentService service, Guid id,
        CellBridgeActor actor, ulong requestId, CancellationToken ct)
    {
        var execution = await ExecuteAsync(service, id, actor, new(RequestTypes.QueryChanges)
        {
            RequestId = requestId,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true, IncludeCellChanges = true },
        }, null, ct);
        var response = execution.Response;
        var data = Assert.IsType<QueryChangesSubResponseData>(Assert.Single(response.SubResponses).Data);
        return OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(
            response.DataElementPackage!.DataElements, data.StorageIndexExtendedGuid));
    }

    private static Task<CellExecution> PutAsync(CellBridgeDocumentService service, Guid id, CellBridgeActor actor,
        ulong requestId, (PutChangesSubRequestData Put, DataElement[] Elements) upload, CancellationToken ct) =>
        ExecuteAsync(service, id, actor, new(RequestTypes.PutChanges) { RequestId = requestId, Data = upload.Put },
            new() { DataElements = [.. upload.Elements] }, ct);

    private static async Task<CellExecution> ExecuteAsync(CellBridgeDocumentService service, Guid id,
        CellBridgeActor actor, FsshttpbCellSubRequest operation, DataElementPackage? package, CancellationToken ct)
    {
        var request = new FsshttpbCellRequest { DataElementPackage = package };
        request.SubRequests.Add(operation);
        var writer = new BinaryWriterEx();
        request.Serialize(writer);
        var decoded = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(writer.ToArray()));
        var result = await service.ExecuteAsync(id, DocumentPartitionKind.FileContents, decoded,
            new Dictionary<string, string>(), actor, ct);
        Assert.False(result.IsCancelled);
        Assert.Null(result.LockError);
        var response = FsshttpbResponse.FromBytes(result.Response.ToByteArray());
        Assert.False(response.Status);
        var reply = Assert.Single(response.SubResponses);
        Assert.Equal(operation.RequestId, reply.RequestId);
        Assert.Equal(operation.RequestType, reply.RequestType);
        return result with { Response = response };
    }

    private static AcceptedSave AssertAccepted(CellExecution result, bool isReplay = false)
    {
        var response = Assert.Single(result.Response.SubResponses);
        Assert.False(response.Status, response.Error?.ErrorMessage);
        var ack = Assert.IsType<PutChangesSubResponseData>(response.Data);
        Assert.NotEmpty(ack.KnowledgeBytes!);
        Assert.NotEmpty(ack.SerialNumberReassignAllBytes!);
        var save = Assert.Single(result.AcceptedSaves);
        Assert.Equal(isReplay, save.IsReplay);
        return save;
    }

    private static void AssertRejected(CellExecution result, ErrorType type, ulong code)
    {
        Assert.Empty(result.AcceptedSaves);
        var response = Assert.Single(result.Response.SubResponses);
        Assert.True(response.Status);
        var error = Assert.IsType<ResponseError>(response.Error);
        Assert.Equal(type, error.Type);
        Assert.Equal(code, error.ErrorCode);
    }

    // Both service calls finish preparing against the original head before either reaches the real publisher.
    private sealed class ConcurrentPublication(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        private readonly TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int arrivals;
        public ConcurrentQueue<PreparedDocumentPublication> Attempts { get; } = new();

        public override async ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication,
            CancellationToken ct = default)
        {
            Attempts.Enqueue(publication);
            if (Interlocked.Increment(ref arrivals) == 2) release.TrySetResult();
            await release.Task.WaitAsync(ct);
            return await base.PublishAsync(publication, ct);
        }
    }
}
