using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Tests;
using static CellBridge.Mcp.AspNetCore.Tests.McpWorkbookTests;

namespace CellBridge.Mcp.AspNetCore.Tests;

public sealed class McpHostPackageFenceTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WordReviewRejectsRedirectedFileWithUnchangedManifestAndCellMappings(bool atPublication)
    {
        await using var scenario = await ReviewScenario.StartAsync();
        DocumentHead? redirected = null;
        async Task RedirectAsync()
        {
            redirected = await scenario.RedirectRevisionAsync();
            Assert.NotEqual(scenario.Selected.Package.PackageDigest, redirected.Package.PackageDigest);
            Assert.NotEqual(scenario.Selected.Package.Root.StorageIndex, redirected.Package.Root.StorageIndex);
            var root = scenario.Selected.Package.Root;
            foreach (var key in new IndexedMappingKey[] { new(IndexedMappingKind.Manifest), new(IndexedMappingKind.Cell, root.Cell) })
            {
                var previous = await scenario.Repository.FindMappingAsync(root.Scope, root.StorageIndex, key);
                var current = await scenario.Repository.FindMappingAsync(root.Scope, redirected.Package.Root.StorageIndex, key);
                Assert.NotNull(previous);
                Assert.Equal(previous.Target, current?.Target);
            }
        }

        if (atPublication) scenario.Repository.BeforePublish = RedirectAsync;
        else scenario.Repository.BeforePrepare = RedirectAsync;

        AssertWriteStatus(await scenario.ReviewAsync(), "Conflict");

        Assert.NotNull(redirected);
        Assert.Equal(redirected.Package, (await scenario.ReadHeadAsync()).Package);
        Assert.Equal(scenario.Selected.ContentVersion + 1, redirected.ContentVersion);
        Assert.Equal(atPublication ? [PublicationStatus.Reprepare] : Array.Empty<PublicationStatus>(),
            scenario.Repository.HostPublicationResults);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WordReviewCommitsAcrossMetadataOnlyRevisions(bool atPublication)
    {
        await using var scenario = await ReviewScenario.StartAsync();
        DocumentHead? metadata = null;
        async Task UpdateMetadataAsync() => metadata = await scenario.PublishMetadataAsync();
        if (atPublication) scenario.Repository.BeforePublish = UpdateMetadataAsync;
        else scenario.Repository.BeforePrepare = UpdateMetadataAsync;

        AssertWriteStatus(await scenario.ReviewAsync(), "Success");

        Assert.NotNull(metadata);
        Assert.Equal(scenario.Selected.Package.Root, metadata.Package.Root);
        Assert.Equal(scenario.Selected.LifecycleGeneration, metadata.LifecycleGeneration);
        Assert.Equal(scenario.Selected.ContentVersion, metadata.ContentVersion);
        var saved = await scenario.ReadHeadAsync();
        Assert.Equal(scenario.Selected.LatestRevisionNumber + 2, saved.LatestRevisionNumber);
        Assert.Equal(scenario.Selected.ContentVersion + 1, saved.ContentVersion);
        Assert.Equal(atPublication ? [PublicationStatus.Reprepare, PublicationStatus.Accepted] : [PublicationStatus.Accepted],
            scenario.Repository.HostPublicationResults);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WordReviewReplaysAcceptedSaveAfterLosingAcknowledgement(bool metadataDuringReplay)
    {
        await using var scenario = await ReviewScenario.StartAsync();
        scenario.Repository.DropAcknowledgement = true;
        AssertWriteStatus(await scenario.ReviewAsync(), "OutcomeUnknown");
        var accepted = await scenario.ReadHeadAsync();
        Assert.Equal(scenario.Selected.ContentVersion + 1, accepted.ContentVersion);
        Assert.NotEqual(scenario.Selected.Package.Root.StorageIndex, accepted.Package.Root.StorageIndex);

        scenario.Repository.DropAcknowledgement = false;
        if (metadataDuringReplay)
            scenario.Repository.AfterReceiptRead = async () => await scenario.PublishMetadataAsync();
        var replay = await scenario.ReviewAsync();

        AssertWriteStatus(replay, "Success");
        Assert.True(JsonElement.DeepEquals(replay, await scenario.ReviewAsync()));
        var saved = await scenario.ReadHeadAsync();
        Assert.Equal(accepted.ContentVersion, saved.ContentVersion);
        Assert.Equal(accepted.Package.Root, saved.Package.Root);
        Assert.Equal(accepted.LatestRevisionNumber + (metadataDuringReplay ? 1UL : 0UL), saved.LatestRevisionNumber);
        Assert.Equal(accepted.Counters.SaveReceipts + (metadataDuringReplay ? 1 : 0), saved.Counters.SaveReceipts);
        Assert.Equal([PublicationStatus.Accepted], scenario.Repository.HostPublicationResults);
    }

    private sealed class ReviewScenario(McpTestHost host, HttpClient http, McpHttpSession client, object arguments,
        DocumentHead selected, SaveRepository repository, CellBridgeDocumentService competitor) : IAsyncDisposable
    {
        public DocumentHead Selected => selected;
        public SaveRepository Repository => repository;

        public static async Task<ReviewScenario> StartAsync()
        {
            SaveRepository? repository = null;
            IContentStore? content = null;
            var host = await McpTestHost.StartAsync(wrapRepository: inner => repository = new(inner),
                wrapContent: inner => content = inner);
            var http = host.CreateHttp("owner");
            try
            {
                var selected = await host.CreateOfficeDocumentAsync("/shared/review.docx", McpOfficeTests.WordReviewPackage());
                var client = new McpHttpSession(http);
                await client.InitializeAsync();
                var opened = await SuccessAsync(client, "open_word_document", new { resourceId = selected.ResourceId });
                var documentHandle = opened.GetProperty("documentHandle").GetString();
                var revisions = await SuccessAsync(client, "list_word_revisions", new { documentHandle });
                var insertion = Assert.Single(revisions.GetProperty("revisions").EnumerateArray(),
                    item => item.GetProperty("kind").GetString() == "insert");
                return new(host, http, client, new
                {
                    documentHandle,
                    baseRevision = Revision(revisions),
                    source = insertion.GetProperty("source").GetInt32(),
                    id = insertion.GetProperty("id").GetString(),
                    operationId = "review",
                }, selected, repository!, new(new(repository!.Underlying, content!)));
            }
            catch
            {
                http.Dispose();
                await host.DisposeAsync();
                throw;
            }
        }

        public Task<JsonElement> ReviewAsync() => SuccessAsync(client, "accept_word_revision", arguments);

        public async Task<DocumentHead> ReadHeadAsync() => (await host.ReadControlAsync(selected.ResourceId)).Head;

        public async Task<DocumentHead> RedirectRevisionAsync()
        {
            var root = selected.Package.Root;
            var old = Assert.IsType<IndexedStorageMapping>(await repository.FindMappingAsync(root.Scope, root.StorageIndex,
                new(IndexedMappingKind.Revision, Revision: root.Revision)));
            var ns = Guid.NewGuid();
            ExGuid Id(uint value) => new(value, ns);
            var revision = IndexedDocumentGraph.Restore(root.Revision);
            var identity = new StorageManifestBuilder.StableIdentity(Id(2), Id(3), Id(4), Id(5), Id(6), Id(7),
                revision, IndexedDocumentGraph.Restore(root.Cell), ns);
            var alternate = FileContentPartitionBuilder.BuildQueryChangesResponse(1,
                OfficeDocumentTemplates.CreateWordDocument(), identity, 100);
            var expected = Index(IndexedDocumentGraph.Restore(root.StorageIndex),
                new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null,
                    IndexedDocumentGraph.Restore(old.Target), new(old.Serial.Guid, old.Serial.Value)));
            var proposed = Index(Id(1),
                new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, identity.RevisionManifestGuid, new(ns, 200)));
            var elements = alternate.DataElementPackage!.DataElements.Where(element => element.DataElementType is
                DataElementType.RevisionManifestDataElementData or DataElementType.ObjectGroupDataElementData);
            return await PublishAsync(DocumentPartitionKind.FileContents, proposed, expected, elements);
        }

        public Task<DocumentHead> PublishMetadataAsync() => PublishAsync(DocumentPartitionKind.Metadata,
            StorageManifestBuilder.BuildStorageIndexDataElement(new(1, Guid.NewGuid()), SerialNumber.Null,
                emitNullManifestMapping: false));

        private async Task<DocumentHead> PublishAsync(DocumentPartitionKind partition, DataElement proposed,
            DataElement? expected = null, IEnumerable<DataElement>? elements = null)
        {
            var control = await host.ReadControlAsync(selected.ResourceId);
            var attributes = new Dictionary<string, string>();
            if (control.Coordination.SchemaOwners is [var schema])
                attributes["SchemaLockID"] = schema.Id;
            var package = new DataElementPackage { DataElements = { proposed } };
            if (expected is not null) package.DataElements.Add(expected);
            if (elements is not null) package.DataElements.AddRange(elements);
            var saved = await competitor.ExecuteAsync(selected.ResourceId, partition, new()
            {
                DataElementPackage = package,
                SubRequests = { new(RequestTypes.PutChanges) { RequestId = 1, Data = new PutChangesSubRequestData
                {
                    StorageIndex = proposed.DataElementExtendedGuid,
                    ExpectedStorageIndex = expected?.DataElementExtendedGuid ?? ExGuid.Null,
                    Flags = 1,
                } } },
            }, attributes, McpTestHost.Owner);
            Assert.Null(saved.LockError);
            var result = Assert.Single(saved.Response.SubResponses);
            Assert.False(result.Status, result.Error?.ErrorMessage);
            return saved.State;
        }

        private static DataElement Index(ExGuid index, StorageIndexMapping mapping) =>
            new(DataElementType.StorageIndexDataElementData, index, SerialNumber.Null)
                { Data = StorageIndexPatch.Serialize([mapping]) };

        public async ValueTask DisposeAsync()
        {
            http.Dispose();
            await host.DisposeAsync();
        }
    }

    private sealed class SaveRepository(IDocumentRepository inner) : RepositoryTestProxy(inner)
    {
        private bool _accepted;
        public IDocumentRepository Underlying => Inner;
        public Func<Task>? BeforePrepare { get; set; }
        public Func<Task>? BeforePublish { get; set; }
        public Func<Task>? AfterReceiptRead { get; set; }
        public bool DropAcknowledgement { get; set; }
        public List<PublicationStatus> HostPublicationResults { get; } = [];

        public override async ValueTask<SavePreparationRead?> PrepareSaveAsync(Guid id, SavePreparationRequest request,
            CancellationToken ct = default)
        {
            if (DropAcknowledgement && _accepted)
                throw new IOException("The accepted save response was lost.");
            if (BeforePrepare is { } before)
            {
                BeforePrepare = null;
                await before();
            }
            return await base.PrepareSaveAsync(id, request, ct);
        }

        public override async ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication,
            CancellationToken ct = default)
        {
            if (BeforePublish is { } before)
            {
                BeforePublish = null;
                await before();
            }
            var result = await base.PublishAsync(publication, ct);
            HostPublicationResults.Add(result.Status);
            if (DropAcknowledgement && result.Status == PublicationStatus.Accepted)
            {
                _accepted = true;
                throw new IOException("The accepted save response was lost.");
            }
            return result;
        }

        public override async ValueTask<SaveReceiptRead?> ReadReceiptAsync(Guid id, SaveOperationIdentity operation,
            CancellationToken ct = default)
        {
            var result = await base.ReadReceiptAsync(id, operation, ct);
            if (result?.Receipt is not null && AfterReceiptRead is { } after)
            {
                AfterReceiptRead = null;
                await after();
            }
            return result;
        }
    }
}
