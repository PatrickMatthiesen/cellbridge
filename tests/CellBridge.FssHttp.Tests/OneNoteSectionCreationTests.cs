using System.Globalization;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.FssHttp.Tests;

public sealed class OneNoteSectionCreationTests
{
    private const string Origin = "https://notes.example.test:8443";
    private const string Mount = "/office portal";
    private const string PublicBase = Origin + "/office%20portal";
    private const string Folder = "/library/Research%20Notebook/";
    private const string TocName = "Open Notebook.onetoc2";
    private const string FileName = "Field notes.one";
    private const string SectionPath = "/library/Research Notebook/" + FileName;
    private const string SectionUrl = PublicBase + Folder + "Field%20notes.one";
    private const string Missing = "FileNotExistsOrCannotBeCreated";
    private static readonly CellBridgeActor Owner = TestActor.Value;
    private static readonly CellBridgeActor Editor = new(new("tests:editor", "editor", "Editor"), CanCreate: true);

    [Fact]
    public async Task InitialPutCreatesAnOwnerOnlySectionAndReplaysRevisionOne()
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var (toc, ancestor) = await SeedNotebookAsync(service);
        Assert.Equal(DocumentAccess.Read | DocumentAccess.Write, service.Access(Editor, toc));
        var graph = OneNoteOnlineFactory.CreateSection(FileName, ancestorFileId: ancestor);
        var header = OneNoteOnlineStore.Read(graph).Header;
        var upload = InitialPut(graph);
        var put = Assert.IsType<PutChangesSubRequestData>(Assert.Single(upload.SubRequests).Data);
        string soap = Request(upload).ToSoapEnvelope();

        var request = CellStorageRequestParser.ParseForExecution(soap);
        var created = await ExecuteAsync(service, request);
        var accepted = Assert.Single(created.AcceptedSaves);
        Assert.False(accepted.IsReplay);
        Assert.Equal(1UL, accepted.Package.RevisionNumber);
        Assert.NotEqual(Guid.Empty, accepted.ResourceId);
        Assert.NotEqual(header.FileId, accepted.ResourceId);
        Assert.NotEqual(toc.ResourceId, accepted.ResourceId);
        var ack = AssertAcknowledged(created, request, accepted.ResourceId);

        var section = await service.Provider.Documents.FindAsync(new DocumentIdentity.Path(StorageIds.PathKey(SectionPath)));
        Assert.NotNull(section);
        Assert.Equal(SectionPath, section.Path);
        Assert.Equal(accepted.ResourceId, section.ResourceId);
        Assert.Equal(accepted.Package, section.Package);
        Assert.Equal(DocumentSecurity.Create(Owner.Identity), section.Security);
        Assert.Equal(DocumentAccess.None, service.Access(Editor, section));
        var resource = new DocumentIdentity.Resource(section.ResourceId);
        var published = await service.ReadOneNoteFileAsync(resource, 1, Owner);
        Assert.Equal(OneNoteOnlineKind.Section, published.Kind);
        Assert.Equal(header, published.Header);
        Assert.Empty(published.PendingCells);
        Assert.NotEqual(put.StorageIndex, published.Graph.StorageIndex);

        var assignments = ReadAssignments(ack);
        var submitted = upload.DataElementPackage!.DataElements;
        Assert.Equal(submitted.Count - 1, assignments.Count);
        var persisted = published.Graph.Elements.ToDictionary(element => element.DataElementExtendedGuid);
        Assert.DoesNotContain(put.ExpectedStorageIndex, assignments.Keys);
        Assert.DoesNotContain(put.ExpectedStorageIndex, persisted.Keys);
        foreach (var element in submitted.Where(element => !element.DataElementExtendedGuid.Equals(put.ExpectedStorageIndex)))
        {
            var serial = assignments[element.DataElementExtendedGuid];
            Assert.False(serial.IsNull);
            Assert.Equal(persisted[element.DataElementExtendedGuid].SerialNumber, serial);
        }
        Assert.Contains(submitted, element => element.SerialNumber.IsNull &&
            assignments.TryGetValue(element.DataElementExtendedGuid, out var serial) && !serial.IsNull);

        Assert.NotNull(ack.KnowledgeBytes);
        var knowledge = ClientKnowledge.Deserialize(new(ack.KnowledgeBytes));
        Assert.All(persisted.Values, element => Assert.True(knowledge.Contains(element.SerialNumber)));
        Assert.All(ReadMappings(published.Graph), mapping => Assert.True(knowledge.Contains(mapping.Serial)));

        var reopenedService = new CellBridgeDocumentService(service.Provider);
        var retry = CellStorageRequestParser.ParseForExecution(soap);
        var replay = await ExecuteAsync(reopenedService, retry);
        Assert.Equal(accepted with { IsReplay = true }, Assert.Single(replay.AcceptedSaves));
        var replayAck = AssertAcknowledged(replay, retry, section.ResourceId);
        Assert.Equal(ack.SerialNumberReassignAllBytes, replayAck.SerialNumberReassignAllBytes);
        Assert.Equal(ack.KnowledgeBytes, replayAck.KnowledgeBytes);
        Assert.Equal(section, await service.Provider.Documents.FindAsync(resource));
        Assert.Equal(1UL, Assert.Single(await service.ListRevisionsAsync(section.ResourceId, Owner)).RevisionNumber);
        await AssertCatalogAsync(service, toc, expectedCount: 2);
    }

    [Fact]
    public async Task CompetingInitialPutsPublishOnlyOneSectionAtThePath()
    {
        var content = new TwoUploadContentStore();
        var service = new CellBridgeDocumentService(new(new InMemoryDocumentRepository(content), content));
        var (toc, ancestor) = await SeedNotebookAsync(service);
        var firstFile = Guid.NewGuid();
        var secondFile = Guid.NewGuid();
        var first = Request(InitialPut(OneNoteOnlineFactory.CreateSection(FileName, firstFile, ancestor)));
        var second = Request(InitialPut(OneNoteOnlineFactory.CreateSection(FileName, secondFile, ancestor)));
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(15));

        content.WaitForTwoUploads();
        var results = await Task.WhenAll(ExecuteAsync(service, first, ct: deadline.Token),
            ExecuteAsync(service, second, ct: deadline.Token));

        var winner = Assert.Single(results, result => !result.AcceptedSaves.IsEmpty);
        var loser = Assert.Single(results, result => result.AcceptedSaves.IsEmpty);
        var accepted = Assert.Single(winner.AcceptedSaves);
        Assert.False(accepted.IsReplay);
        bool firstWon = ReferenceEquals(winner, results[0]);
        AssertAcknowledged(winner, firstWon ? first : second, accepted.ResourceId);
        AssertCompetingPutRejected(loser, accepted.ResourceId, allowMissing: true);

        var resource = new DocumentIdentity.Resource(accepted.ResourceId);
        var stored = await service.ReadOneNoteFileAsync(resource, 1, Owner);
        Assert.Equal(firstWon ? firstFile : secondFile, stored.Header.FileId);
        var retry = await ExecuteAsync(service, firstWon ? second : first);
        AssertCompetingPutRejected(retry, accepted.ResourceId);
        Assert.Equal(1UL, Assert.Single(await service.ListRevisionsAsync(accepted.ResourceId, Owner)).RevisionNumber);
        Assert.Equal(accepted.Package, (await service.Provider.Documents.FindAsync(resource))!.Package);
        await AssertCatalogAsync(service, toc, expectedCount: 2);
    }

    [Theory]
    [InlineData("missing index")]
    [InlineData("parent directory index")]
    [InlineData("different index filename")]
    [InlineData("missing ancestor identity")]
    [InlineData("wrong ancestor identity")]
    [InlineData("wrong section filename")]
    [InlineData("discovery disabled")]
    [InlineData("no create permission")]
    [InlineData("read-write access limit")]
    [InlineData("nonowner with write grant")]
    [InlineData("custom access evaluator")]
    public async Task InitialPutRequiresAnEnabledStoredGrantNotebookOwnedByTheCreator(string condition)
    {
        var storage = TestStorage.Memory();
        var service = new CellBridgeDocumentService(storage);
        var (toc, ancestor) = condition == "missing index"
            ? (null, Guid.NewGuid())
            : await SeedNotebookAsync(service, condition switch
            {
                "parent directory index" => "/library/" + TocName,
                "different index filename" => Folder + "Notebook.onetoc2",
                _ => Folder + TocName,
            });
        var actor = condition switch
        {
            "no create permission" => Owner with { CanCreate = false },
            "read-write access limit" => Owner with { AccessLimit = new(toc!.ResourceId, DocumentAccess.Read | DocumentAccess.Write) },
            "nonowner with write grant" => Editor,
            _ => Owner,
        };
        if (condition == "custom access evaluator")
            service = new CellBridgeDocumentService(storage, new StoredDocumentAccessEvaluator());
        if (condition == "missing ancestor identity")
            ancestor = Guid.Empty;
        if (condition == "wrong ancestor identity")
            ancestor = Guid.NewGuid();
        var name = condition == "wrong section filename" ? "Other notes.one" : FileName;
        var request = Request(InitialPut(OneNoteOnlineFactory.CreateSection(name, ancestorFileId: ancestor)));

        var result = await ExecuteAsync(service, request, actor, enabled: condition != "discovery disabled");

        AssertMissing(result);
        await AssertCatalogAsync(service, toc, expectedCount: toc is null ? 0 : 1);
    }

    [Theory]
    [InlineData("Coalesce", null)]
    [InlineData("Coalesce", "false")]
    [InlineData("BinaryDataSize", "1")]
    [InlineData("BinaryDataSize", "9223372036854775807")]
    [InlineData("PartitionID", "00000000-0000-0000-0000-000000000001")]
    [InlineData("ExpectNoFileExists", "true")]
    public async Task RejectsIneligibleSoapUploadAttributes(string attribute, string? value)
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var (toc, ancestor) = await SeedNotebookAsync(service);
        var request = Request(InitialPut(OneNoteOnlineFactory.CreateSection(FileName, ancestorFileId: ancestor)));
        var soap = XElement.Parse(request.ToSoapEnvelope());
        soap.Descendants(XName.Get("SubRequestData", CellStorageRequest.Namespace)).Single().SetAttributeValue(attribute, value);

        var result = await ExecuteAsync(service, CellStorageRequestParser.ParseForExecution(soap.ToString()));

        AssertMissing(result);
        await AssertCatalogAsync(service, toc, expectedCount: 1);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("0")]
    public async Task RejectsMissingOrZeroBinaryLengthBeforeResolvingThePath(string? length)
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var (toc, ancestor) = await SeedNotebookAsync(service);
        var request = Request(InitialPut(OneNoteOnlineFactory.CreateSection(FileName, ancestorFileId: ancestor)));
        var data = Assert.Single(Assert.Single(request.Requests).SubRequests).SubRequestDataAttributes;
        if (length is null)
            data.Remove("BinaryDataSize");
        else
            data["BinaryDataSize"] = length;

        var result = await ExecuteAsync(service, request);

        Assert.Empty(result.AcceptedSaves);
        var file = Assert.Single(result.Response.Responses);
        Assert.Equal("InvalidArgument", file.ErrorCode);
        Assert.Null(file.ResourceId);
        await AssertCatalogAsync(service, toc, expectedCount: 1);
    }

    [Theory]
    [InlineData("unsupported flags")]
    [InlineData("no expected index")]
    [InlineData("client author")]
    [InlineData("other target partition")]
    [InlineData("query changes")]
    [InlineData("metadata lookup")]
    [InlineData("multiple binary operations")]
    [InlineData("multiple SOAP subrequests")]
    [InlineData("multiple file requests")]
    public async Task OnlyOneCreatePutCanPublishAMissingSection(string condition)
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var (toc, ancestor) = await SeedNotebookAsync(service);
        var upload = InitialPut(OneNoteOnlineFactory.CreateSection(FileName, ancestorFileId: ancestor));
        var operation = Assert.Single(upload.SubRequests);
        var put = Assert.IsType<PutChangesSubRequestData>(operation.Data);
        var query = new FsshttpbCellSubRequest(RequestTypes.QueryChanges) { RequestId = 2,
            Data = new QueryChangesSubRequestData { IncludeStorageManifest = true } };
        switch (condition)
        {
            case "unsupported flags": put.Flags |= 1; break;
            case "no expected index": put.ExpectedStorageIndex = ExGuid.Null; break;
            case "client author": put.AuthorLogins.Add("claimed-author"); break;
            case "other target partition": operation.TargetPartitionId = StoredDocument.MetadataPartitionId; break;
            case "query changes":
                upload.SubRequests = [query];
                upload.DataElementPackage = null;
                break;
            case "multiple binary operations": upload.SubRequests.Add(query); break;
        }
        var request = Request(upload);
        var metadata = new FssHttpSubRequest { Type = SubRequestType.GetDocMetaInfo, SubRequestToken = 12 };
        switch (condition)
        {
            case "metadata lookup": Assert.Single(request.Requests).SubRequests = [metadata]; break;
            case "multiple SOAP subrequests": Assert.Single(request.Requests).SubRequests.Add(metadata); break;
        }
        if (condition == "multiple file requests")
            request.Requests.Add(new() { Url = PublicBase + Folder + "Missing.docx", RequestToken = 8,
                SubRequests = [new() { Type = SubRequestType.GetDocMetaInfo, SubRequestToken = 11 }] });

        var result = await ExecuteAsync(service, request);

        Assert.Equal(request.Requests.Count, result.Response.Responses.Count);
        AssertMissing(result);
        await AssertCatalogAsync(service, toc, expectedCount: 1);
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, true)]
    public async Task ResourceIdRequestCannotPublishAMissingSection(bool useResourceId, bool supplyResourceId)
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var (toc, ancestor) = await SeedNotebookAsync(service);
        var request = Request(InitialPut(OneNoteOnlineFactory.CreateSection(FileName, ancestorFileId: ancestor)));
        var soap = XElement.Parse(request.ToSoapEnvelope());
        var file = soap.Descendants(XName.Get("Request", CellStorageRequest.Namespace)).Single();
        file.SetAttributeValue("UseResourceID", useResourceId);
        if (supplyResourceId)
            file.SetAttributeValue("ResourceID", Guid.NewGuid().ToString("N"));

        var result = await ExecuteAsync(service, CellStorageRequestParser.ParseForExecution(soap.ToString()));

        AssertMissing(result);
        await AssertCatalogAsync(service, toc, expectedCount: 1);
    }

    [Theory]
    [InlineData(Origin + Folder + "Field%20notes.one")]
    [InlineData("https://different.example.test:8443/office%20portal" + Folder + "Field%20notes.one")]
    [InlineData("https://notes.example.test/office%20portal" + Folder + "Field%20notes.one")]
    [InlineData("http://notes.example.test:8443/office%20portal" + Folder + "Field%20notes.one")]
    [InlineData("/office%20portal" + Folder + "Field%20notes.one")]
    [InlineData(PublicBase + "/library%2FResearch%20Notebook/Field%20notes.one")]
    [InlineData(PublicBase + "/library/skip/%2e%2e/Research%20Notebook/Field%20notes.one")]
    [InlineData(SectionUrl + "?edit=1")]
    [InlineData(SectionUrl + "#section")]
    [InlineData(PublicBase + "/Field%20notes.one")]
    [InlineData(PublicBase + Folder + "Field%20notes.docx")]
    public async Task InitialPutRejectsInvalidOrUnrelatedUrls(string url)
    {
        var service = new CellBridgeDocumentService(TestStorage.Memory());
        var (toc, ancestor) = await SeedNotebookAsync(service);
        var request = Request(InitialPut(OneNoteOnlineFactory.CreateSection(FileName, ancestorFileId: ancestor)), url);

        var result = await ExecuteAsync(service, request);

        AssertMissing(result);
        await AssertCatalogAsync(service, toc, expectedCount: 1);
    }

    private static FsshttpbCellRequest InitialPut(GenericPartitionGraphSnapshot graph)
    {
        var proposed = ReadMappings(graph).Select((mapping, index) =>
            index == 0 ? mapping : mapping with { Serial = SerialNumber.Null }).ToArray();
        var expected = proposed.Where(mapping => mapping.Revision is null)
            .Select(mapping => mapping with { Target = ExGuid.Null, Serial = SerialNumber.Null }).ToArray();
        var records = graph.Elements.Where(element => !element.DataElementExtendedGuid.Equals(graph.StorageIndex)).ToArray();
        foreach (var record in records.Skip(1))
            record.SerialNumber = SerialNumber.Null;
        var (put, supplied) = Upload(proposed, expected, records);
        return new()
        {
            ProtocolVersion = 14,
            SubRequests = { new(RequestTypes.PutChanges) { RequestId = 1, Data = put } },
            DataElementPackage = new() { DataElements = supplied.ToList() },
        };
    }

    private static CellStorageRequest Request(FsshttpbCellRequest binary, string url = SectionUrl)
    {
        var bytes = binary.ToByteArray();
        return new()
        {
            MinorVersion = 2,
            Requests = { new() { Url = url, RequestToken = 7, RequestAttributes = { ["UserAgentClient"] = "OneNote" },
                SubRequests = { new() { Type = SubRequestType.Cell, SubRequestToken = 11, SubRequestDataBinary = bytes,
                    SubRequestDataAttributes = { ["Coalesce"] = "true", ["BinaryDataSize"] =
                        bytes.Length.ToString(CultureInfo.InvariantCulture) } } } } },
        };
    }

    private static async Task<(DocumentHead Head, Guid FileId)> SeedNotebookAsync(CellBridgeDocumentService service,
        string tocPath = Folder + TocName)
    {
        var fileId = Guid.NewGuid();
        var graph = OneNoteOnlineFactory.CreateTableOfContents(TocName, fileId: fileId);
        var head = await service.CreateOneNoteFileAsync(tocPath, graph, Owner);
        Assert.NotNull(head);
        await TestStorage.SetPermissionsAsync(service.Provider, head.ResourceId, head.Security with
        {
            Grants = head.Security.Grants.Add(Editor.Identity.Subject, DocumentAccess.Write),
        });
        var current = await service.Provider.Documents.FindAsync(new DocumentIdentity.Resource(head.ResourceId));
        Assert.NotNull(current);
        return (current, fileId);
    }

    private static Task<CellStorageExecution> ExecuteAsync(CellBridgeDocumentService service, CellStorageRequest request,
        CellBridgeActor? actor = null, bool enabled = true, CancellationToken ct = default) =>
        new CellBridgeRequestProcessor(service, options: new() { EnableOneNoteDiscovery = enabled })
            .ExecuteAsync(request, Origin, actor ?? Owner, ct, Mount);

    private static PutChangesSubResponseData AssertAcknowledged(CellStorageExecution execution, CellStorageRequest request, Guid id)
    {
        var wire = CellStorageResponseParser.Parse(execution.Response.ToSoapEnvelope(), request);
        var file = Assert.Single(wire.Responses);
        Assert.Equal(7UL, file.RequestToken);
        Assert.Null(file.ErrorCode);
        Assert.Equal(SectionUrl, file.Url);
        Assert.Equal(id.ToString("N"), file.ResourceId);
        var sub = Assert.Single(file.SubResponses);
        Assert.Equal(11UL, sub.SubRequestToken);
        Assert.Equal("Success", sub.ErrorCode);
        Assert.Equal("0", sub.HResult);
        Assert.NotNull(sub.BinaryResponse);
        Assert.False(sub.BinaryResponse.Status);
        var put = Assert.Single(sub.BinaryResponse.SubResponses);
        Assert.False(put.Status);
        Assert.Equal(1UL, put.RequestId);
        Assert.Equal(RequestTypes.PutChanges, put.RequestType);
        var ack = Assert.IsType<PutChangesSubResponseData>(put.Data);
        Assert.True(ack.PutChangesResponse!.AppliedStorageIndexID.IsNull);
        return ack;
    }

    private static Dictionary<ExGuid, SerialNumber> ReadAssignments(PutChangesSubResponseData ack)
    {
        Assert.NotNull(ack.SerialNumberReassignAllBytes);
        var reader = new BinaryReaderEx(ack.SerialNumberReassignAllBytes);
        var header = StreamObjectHeaderStart.Parse(reader);
        Assert.Equal(StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassignAll, header.Type);
        Assert.Equal(1, header.Length);
        Assert.True(SerialNumber.Deserialize(reader).IsNull);
        var assignments = new Dictionary<ExGuid, SerialNumber>();
        while (reader.Remaining > 0)
        {
            header = StreamObjectHeaderStart.Parse(reader);
            Assert.Equal(StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassign, header.Type);
            var assignment = new BinaryReaderEx(reader.ReadMemory(header.Length));
            Assert.True(assignments.TryAdd(ExGuid.Deserialize(assignment), SerialNumber.Deserialize(assignment)));
            Assert.Equal(0, assignment.Remaining);
        }
        return assignments;
    }

    private static void AssertMissing(CellStorageExecution result)
    {
        Assert.Empty(result.AcceptedSaves);
        Assert.All(result.Response.Responses, file =>
        {
            Assert.Equal(Missing, file.ErrorCode);
            Assert.Null(file.ResourceId);
            Assert.Empty(file.SubResponses);
        });
    }

    private static void AssertCompetingPutRejected(CellStorageExecution result, Guid winningId, bool allowMissing = false)
    {
        Assert.Empty(result.AcceptedSaves);
        var file = Assert.Single(result.Response.Responses);
        if (allowMissing && file.ErrorCode == Missing)
        {
            Assert.Null(file.ResourceId);
            Assert.Empty(file.SubResponses);
            return;
        }
        Assert.Null(file.ErrorCode);
        Assert.Equal(winningId.ToString("N"), file.ResourceId);
        var sub = Assert.Single(file.SubResponses);
        Assert.NotNull(sub.BinaryResponse);
        var put = Assert.Single(sub.BinaryResponse.SubResponses);
        Assert.True(put.Status);
        Assert.Equal((ulong)CellErrorCode.CoherencyFailure, put.Error?.ErrorCode);
    }

    private static async Task AssertCatalogAsync(CellBridgeDocumentService service, DocumentHead? toc, int expectedCount)
    {
        var catalog = await service.Provider.Documents.ListAsync(0, 10);
        Assert.Equal(expectedCount, catalog.Count);
        if (toc is not null)
            Assert.Equal(toc, Assert.Single(catalog, head => head.ResourceId == toc.ResourceId));
    }

    private sealed class TwoUploadContentStore : IContentStore
    {
        private readonly InMemoryContentStore _inner = new();
        private readonly TaskCompletionSource _bothWriting = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private bool _armed;
        private int _writes;

        public bool Durable => _inner.Durable;
        public bool Shared => _inner.Shared;

        public void WaitForTwoUploads() => _armed = true;

        public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default)
        {
            if (_armed)
            {
                // The first upload cannot finish staging while the second checks whether the path exists.
                if (Interlocked.Increment(ref _writes) == 2)
                    _bothWriting.TrySetResult();
                await _bothWriting.Task.WaitAsync(cancellationToken);
            }
            return await _inner.WriteAsync(source, cancellationToken);
        }

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default) =>
            _inner.OpenReadAsync(handle, cancellationToken);
    }
}
