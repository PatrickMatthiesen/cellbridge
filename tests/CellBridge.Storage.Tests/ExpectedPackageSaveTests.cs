using System.Globalization;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using CellBridge.Tests;

namespace CellBridge.Storage.Tests;

public sealed class ExpectedPackageSaveTests
{
    [Theory]
    [InlineData(DocumentPartitionKind.Metadata, false)]
    [InlineData(DocumentPartitionKind.FileContents, false)]
    [InlineData(DocumentPartitionKind.Metadata, true)]
    [InlineData(DocumentPartitionKind.FileContents, true)]
    public async Task OneNoteSchemaIsRejectedWithoutPublishing(DocumentPartitionKind partition, bool toc)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var initial = await CreateAsync(service);
        var fixture = new GraphFixture(MinimalDocx.Create("replacement"), blob: true);
        // Even data otherwise valid for this existing profile cannot be published under a OneNote schema.
        var manifest = fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(fixture.Manifest));
        var schema = new BinaryReaderEx(manifest.Data!);
        Assert.Equal(StreamObjectTypeHeaderStart.StorageManifestSchemaGUID, StreamObjectHeaderStart.Parse(schema).Type);
        var oneNoteSchema = toc ? OneNoteOnlineStore.TableOfContentsSchema : OneNoteOnlineStore.SectionSchema;
        Assert.True(oneNoteSchema.TryWriteBytes(manifest.Data!.AsSpan(schema.Position, 16)));
        var request = StorageTestDocuments.MetadataRequest(fixture);
        if (partition == DocumentPartitionKind.FileContents)
        {
            Assert.IsType<PutChangesSubRequestData>(request.SubRequests[0].Data).Flags = 1;
            StorageTests.Rebase(request, await StorageTestDocuments.GraphAsync(service, initial));
        }

        var result = await service.ExecuteAsync(initial.ResourceId, partition, request, new Dictionary<string, string>(), TestActor.Value);

        var operation = Assert.Single(result.Response.SubResponses);
        Assert.True(operation.Status);
        Assert.Equal((ulong)CellErrorCode.RequestNotSupported, operation.Error!.ErrorCode);
        Assert.Empty(result.AcceptedSaves);
        Assert.Empty((await provider.Documents.ExportDocumentAsync(initial.ResourceId))!.Receipts);
        Assert.Equal(initial, await provider.Documents.FindAsync(new DocumentIdentity.Resource(initial.ResourceId)));
    }

    [Theory]
    [InlineData("resource")]
    [InlineData("lifecycle")]
    [InlineData("storage index")]
    public async Task PackageIdentityMustMatchTheSelectedFile(string mismatch)
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var initial = await CreateAsync(service);
        var package = initial.Package;
        var bytes = MinimalDocx.Create("proposed file");
        var request = await SaveRequestAsync(service, initial, bytes);
        request.ExpectedPackage = mismatch switch
        {
            "resource" => package with { ResourceId = Guid.NewGuid() },
            "lifecycle" => package with { LifecycleGeneration = package.LifecycleGeneration + 1 },
            "storage index" => package with { Root = package.Root with { StorageIndex = new(1, Guid.NewGuid()) } },
            _ => throw new ArgumentOutOfRangeException(nameof(mismatch)),
        };

        AssertConflict(await ExecuteAsync(service, request));
        Assert.Equal(initial.Package, await ReadPackageAsync(provider, initial.ResourceId));
    }

    [Fact]
    public async Task MetadataRevisionMakesPackageStaleEvenWhenTheFileIndexIsUnchanged()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var initial = await CreateAsync(service);
        var bytes = MinimalDocx.Create("proposed file");
        var request = await SaveRequestAsync(service, initial, bytes);
        var current = await AdvanceMetadataAsync(service, initial);

        AssertConflict(await ExecuteAsync(service, request));
        Assert.Equal(current.Package, await ReadPackageAsync(provider, initial.ResourceId));

        request.ExpectedPackage = current.Package;
        var saved = await ExecuteAsync(service, request);
        var accepted = Assert.Single(saved.AcceptedSaves);
        Assert.False(accepted.IsReplay);
        Assert.Equal(current.LatestRevisionNumber + 1, accepted.Package.RevisionNumber);
        Assert.Equal(bytes, await StorageTestDocuments.PackageAsync(provider, accepted.Package));

        AssertConflict(await ExecuteAsync(service, request));
        Assert.Equal(accepted.Package, await ReadPackageAsync(provider, initial.ResourceId));
    }

    [Fact]
    public async Task WriterBetweenPreparationAndPublicationInvalidatesTheOriginalPackage()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var initial = await CreateAsync(service);
        var request = await SaveRequestAsync(service, initial, MinimalDocx.Create("proposed file"));
        var repository = new InterveningWriterRepository(provider.Documents,
            () => AdvanceMetadataAsync(service, initial));

        var rejected = await ExecuteAsync(new(new(repository, provider.Content)), request);

        AssertConflict(rejected);
        var attempted = Assert.Single(repository.PublicationAttempts);
        Assert.Equal(initial.LatestRevisionNumber, attempted.Fence.ExpectedRevisionNumber);
        Assert.Equal(2, repository.PreparationCount);
        Assert.Equal(repository.InterveningHead!.Package, await ReadPackageAsync(provider, initial.ResourceId));
    }

    [Fact]
    public async Task MatchingPackageKeepsItsRevisionFenceWhenPreparationRepeats()
    {
        var provider = StorageTestDocuments.Memory();
        var service = new CellBridgeDocumentService(provider);
        var initial = await CreateAsync(service);
        var request = await SaveRequestAsync(service, initial, MinimalDocx.Create("proposed file"));
        var repository = new InterveningWriterRepository(provider.Documents, async () =>
        {
            var result = await provider.Documents.UpdateDeliveryAsync(new DocumentDeliveryCommand.Bind(initial.ResourceId,
                initial.LifecycleGeneration, initial.StateVersion, new(Guid.NewGuid(), "external", "baseline", 1)));
            Assert.True(result.Applied);
            var changed = (await provider.Documents.ReadControlAsync(initial.ResourceId))!.Head;
            Assert.NotEqual(initial.StateVersion, changed.StateVersion);
            Assert.Equal(initial.Package, changed.Package);
            return changed;
        });

        var saved = await ExecuteAsync(new(new(repository, provider.Content)), request);

        Assert.Single(saved.AcceptedSaves);
        Assert.Equal(2, repository.PublicationAttempts.Count);
        Assert.All(repository.PublicationAttempts,
            attempt => Assert.Equal(initial.LatestRevisionNumber, attempt.Fence.ExpectedRevisionNumber));
    }

    [Fact]
    public async Task SoapAndMtomDoNotCarryTheTrustedPackage()
    {
        var service = new CellBridgeDocumentService(StorageTestDocuments.Memory());
        var initial = await CreateAsync(service);
        var request = await SaveRequestAsync(service, initial, MinimalDocx.Create("proposed file"));
        var soap = request.ToSoapEnvelope();
        var mtom = request.ToMtomMessage();

        Assert.DoesNotContain(nameof(CellStorageRequest.ExpectedPackage), soap, StringComparison.Ordinal);
        Assert.DoesNotContain(nameof(CellStorageRequest.ExpectedPackage), Encoding.UTF8.GetString(mtom.Body), StringComparison.Ordinal);
        var injected = soap.Replace("</RequestCollection>", "<ExpectedPackage />\n</RequestCollection>", StringComparison.Ordinal);
        Assert.NotEqual(soap, injected);
        Assert.Null(CellStorageRequestParser.Parse(injected).ExpectedPackage);
    }

    private static async Task<DocumentHead> CreateAsync(CellBridgeDocumentService service) =>
        (await service.CreateAsync("/expected-package.docx", MinimalDocx.Create("original file"), TestActor.Value))!;

    private static async Task<CellStorageRequest> SaveRequestAsync(CellBridgeDocumentService service, DocumentHead head, byte[] bytes)
    {
        var binary = (await StorageTestDocuments.SaveRequestAsync(service, head, bytes)).ToByteArray();
        var file = new FssHttpRequest
        {
            Url = "https://host.test" + head.Path, RequestToken = 1,
            UseResourceId = true, ResourceId = head.ResourceId.ToString("D"),
            SubRequests =
            {
                new()
                {
                    Type = SubRequestType.Cell, SubRequestToken = 1, SubRequestDataBinary = binary,
                    SubRequestDataAttributes = { ["BinaryDataSize"] = binary.Length.ToString(CultureInfo.InvariantCulture) },
                },
            },
        };
        return new() { Requests = { file }, ExpectedPackage = head.Package };
    }

    private static async Task<DocumentHead> AdvanceMetadataAsync(CellBridgeDocumentService service, DocumentHead initial)
    {
        var request = StorageTestDocuments.MetadataRequest(new GraphFixture([1], blob: true));
        var saved = await service.ExecuteAsync(initial.ResourceId, DocumentPartitionKind.Metadata, request,
            new Dictionary<string, string>(), TestActor.Value);
        Assert.False(Assert.Single(saved.Response.SubResponses).Status);
        Assert.Equal(initial.ContentVersion, saved.State.ContentVersion);
        Assert.Equal(initial.Package.Root, saved.State.Package.Root);
        Assert.Equal(initial.LatestRevisionNumber + 1, saved.State.LatestRevisionNumber);
        return saved.State;
    }

    private static Task<CellStorageExecution> ExecuteAsync(CellBridgeDocumentService service, CellStorageRequest request) =>
        new CellBridgeRequestProcessor(service).ExecuteAsync(request, "https://host.test", TestActor.Value);

    private static async Task<DocumentPackage> ReadPackageAsync(StorageProvider provider, Guid id) =>
        (await provider.Documents.FindAsync(new DocumentIdentity.Resource(id)))!.Package;

    private static void AssertConflict(CellStorageExecution execution)
    {
        Assert.Empty(execution.AcceptedSaves);
        var cell = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
        Assert.Equal("Success", cell.ErrorCode);
        var response = FsshttpbResponse.Deserialize(new(cell.SubResponseDataBase64!));
        var operation = Assert.Single(response.SubResponses);
        Assert.True(operation.Status);
        Assert.Equal((ulong)CellErrorCode.CoherencyFailure, operation.Error!.ErrorCode);
    }

    private sealed class InterveningWriterRepository(IDocumentRepository inner, Func<Task<DocumentHead>> write) : RepositoryTestProxy(inner)
    {
        public DocumentHead? InterveningHead { get; private set; }
        public int PreparationCount { get; private set; }
        public List<PreparedDocumentPublication> PublicationAttempts { get; } = [];

        public override ValueTask<SavePreparationRead?> PrepareSaveAsync(Guid id, SavePreparationRequest request, CancellationToken ct = default)
        {
            PreparationCount++;
            return base.PrepareSaveAsync(id, request, ct);
        }

        public override async ValueTask<PublicationResult> PublishAsync(PreparedDocumentPublication publication, CancellationToken ct = default)
        {
            PublicationAttempts.Add(publication);
            InterveningHead ??= await write();
            return await base.PublishAsync(publication, ct);
        }
    }
}
