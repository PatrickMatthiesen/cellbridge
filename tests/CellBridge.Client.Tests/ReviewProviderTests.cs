using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using CellBridge.Client.Word;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.Client.Tests;

public sealed class ReviewProviderTests
{
    private const string DocumentPath = "/shared/review-providers.docx";
    private static readonly Uri Origin = new("https://cellbridge.example");
    private static readonly Guid DocumentId = Guid.Parse("cc1d6885-ffd1-4f66-9a9b-99d8d1d93d13");
    private static readonly WordTrackedChange NativeChange = new("insert:8", 2, "insert", "Draft", "Author", null, 0, 5, true);
    private static readonly CellBridgeDocumentSessionOptions Writer = new() { Mode = CellBridgeDocumentSessionMode.LazyWriter };

    [Fact]
    public async Task OfficeRefreshesAfterPeerAcceptsAndRejectsOnlyAtTheFreshVersion()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        IWordReviewSession review = new OfficeWordReviewSession(document);
        IWordReviewSession peer = new OfficeWordReviewSession(peerDocument);
        var original = await review.ListAsync();
        var peerList = await peer.ListAsync();
        Assert.Equal(WordReviewStatus.Success, original.Status);
        Assert.Null(original.CanReview);
        Assert.Equal(2, original.Revisions!.Count);
        Assert.Empty((await host.ReadControlAsync(head.ResourceId)).Coordination.SchemaOwners);
        var accepted = Assert.Single(peerList.Revisions!, change => change.Id == "insert:7");
        var peerResult = await peer.DecideAsync(peerList.Version!, accepted.Source, accepted.Id, WordReviewDecision.Accept);
        Assert.Equal(WordReviewStatus.Success, peerResult.Status);

        var refreshed = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, refreshed.Status);
        Assert.Equal(peerResult.Version, refreshed.Version);
        Assert.NotEqual(original.Version, refreshed.Version);
        var remaining = Assert.Single(refreshed.Revisions!);
        Assert.Equal("insert:8", remaining.Id);

        var stale = await review.DecideAsync(original.Version!, remaining.Source, remaining.Id, WordReviewDecision.Reject);
        Assert.Equal(WordReviewStatus.BaseRevisionUnavailable, stale.Status);
        Assert.Equal(refreshed.Version, stale.Version);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        var rejected = await review.DecideAsync(refreshed.Version!, remaining.Source, remaining.Id, WordReviewDecision.Reject);
        Assert.Equal(WordReviewStatus.Success, rejected.Status);
        var final = await peer.ListAsync();
        Assert.Equal(rejected.Version, final.Version);
        Assert.Empty(final.Revisions!);
        using var package = new MemoryStream(peerDocument.GetSnapshot().Package, writable: false);
        using var saved = WordprocessingDocument.Open(package, false);
        var body = Assert.IsType<Body>(saved.MainDocumentPart?.Document?.Body);
        Assert.Equal("Accepted", body.InnerText);
        Assert.Equal(head.ContentVersion + 2, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task OfficeReaderCanListButCannotWrite()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl);
        IWordReviewSession review = new OfficeWordReviewSession(document);

        var list = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, list.Status);
        Assert.False(list.CanReview);
        var change = Assert.Single(list.Revisions!, item => item.Id == "insert:7");
        Assert.False(change.CanReview);

        var denied = await review.DecideAsync(list.Version!, change.Source, change.Id, WordReviewDecision.Accept);

        Assert.Equal(WordReviewStatus.Unsupported, denied.Status);
        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task OfficeLazyWriterLeavesPermissionUnknownAndReportsDeniedDecision(bool overHttp)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        IWordReviewSession review = new OfficeWordReviewSession(document);

        var list = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, list.Status);
        Assert.Null(list.CanReview);
        var change = Assert.Single(list.Revisions!, item => item.Id == "insert:7");
        Assert.True(change.CanReview);

        var denied = await review.DecideAsync(list.Version!, change.Source, change.Id, WordReviewDecision.Accept);
        Assert.Equal(WordReviewStatus.AccessDenied, denied.Status);

        var refreshed = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, refreshed.Status);
        Assert.Null(refreshed.CanReview);
        Assert.Equal(list.Version, refreshed.Version);
        Assert.Equal(list.Revisions!, refreshed.Revisions!);
        var control = await host.ReadControlAsync(head.ResourceId);
        Assert.Empty(control.Coordination.SchemaOwners);
        Assert.Equal(head.ContentVersion, control.Head.ContentVersion);
    }

    [Fact]
    public async Task OfficeReportsSaveDenialAfterWriteAccessIsRevoked()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        IWordReviewSession review = new OfficeWordReviewSession(document);

        var list = await review.ListAsync();
        var first = Assert.Single(list.Revisions!, item => item.Id == "insert:7");
        var saved = await review.DecideAsync(list.Version!, first.Source, first.Id, WordReviewDecision.Accept);
        Assert.Equal(WordReviewStatus.Success, saved.Status);
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read);

        var refreshed = await review.ListAsync();
        Assert.Null(refreshed.CanReview);
        var remaining = Assert.Single(refreshed.Revisions!);
        var denied = await review.DecideAsync(refreshed.Version!, remaining.Source, remaining.Id, WordReviewDecision.Reject);
        Assert.Equal(WordReviewStatus.AccessDenied, denied.Status);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(WordReviewDecision.Accept, "accept")]
    [InlineData(WordReviewDecision.Reject, "reject")]
    public async Task NativeRefreshesAfterPeerCommitAndPostsTheExactDecision(WordReviewDecision decision, string action)
    {
        const string reviewPath = "/demo/editors/api/word/cc1d6885-ffd1-4f66-9a9b-99d8d1d93d13/revisions";
        var version = "initial";
        WordTrackedChange[] revisions = [NativeChange with { Id = "insert:7" }, NativeChange];
        int posts = 0;
        int gets = 0;
        using var client = new NativeWordReviewClient(Origin, "/demo", "/editors", new Respond(async (request, ct) =>
        {
            Assert.Equal(new Uri(Origin, reviewPath), request.RequestUri);
            if (request.Method == HttpMethod.Get)
            {
                gets++;
                return Snapshot(version, true, revisions);
            }

            Assert.Equal(HttpMethod.Post, request.Method);
            posts++;
            Assert.Equal("test-csrf", Assert.Single(request.Headers.GetValues("X-CellBridge-CSRF")));
            var body = await request.Content!.ReadFromJsonAsync<JsonElement>(ct);
            if (posts == 1)
            {
                Assert.Equal("initial", body.GetProperty("version").GetString());
                return new(HttpStatusCode.Conflict);
            }
            Assert.Equal("peer", body.GetProperty("version").GetString());
            Assert.Equal(NativeChange.Source, body.GetProperty("source").GetInt32());
            Assert.Equal(NativeChange.Id, body.GetProperty("id").GetString());
            Assert.Equal(action, body.GetProperty("decision").GetString());
            version = "saved";
            revisions = [];
            return Snapshot(version, true, revisions);
        }));
        IWordReviewSession review = client.ForDocument(DocumentId);
        var original = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, original.Status);
        Assert.True(original.CanReview);
        Assert.Equal(2, original.Revisions!.Count);
        version = "peer";
        revisions = [NativeChange];

        var stale = await review.DecideAsync(original.Version!, NativeChange.Source, NativeChange.Id, decision);
        Assert.Equal(WordReviewStatus.Conflict, stale.Status);
        Assert.Null(stale.Version);
        Assert.Equal(1, gets);
        Assert.Equal(1, posts);

        var refreshed = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, refreshed.Status);
        Assert.Equal("peer", refreshed.Version);
        var remaining = Assert.Single(refreshed.Revisions!);
        Assert.Equal(NativeChange, remaining);
        var saved = await review.DecideAsync(refreshed.Version!, remaining.Source, remaining.Id, decision);
        Assert.Equal(WordReviewStatus.Success, saved.Status);
        Assert.Equal("saved", saved.Version);
        Assert.Equal(2, gets);
        Assert.Empty((await review.ListAsync()).Revisions!);
        Assert.Equal(3, gets);
        Assert.Equal(2, posts);
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public async Task NativeDoesNotPostWhenReviewIsDenied(bool canReviewDocument, bool canReviewChange)
    {
        using var client = new NativeWordReviewClient(Origin, "", "", new Respond((request, _) =>
        {
            Assert.Equal(HttpMethod.Get, request.Method);
            return Task.FromResult(Snapshot("initial", canReviewDocument, [NativeChange with { CanReview = canReviewChange }]));
        }));
        IWordReviewSession review = client.ForDocument(DocumentId);
        var list = await review.ListAsync();
        Assert.Equal(canReviewDocument, list.CanReview);
        var change = Assert.Single(list.Revisions!);
        Assert.Equal(canReviewChange, change.CanReview);

        var denied = await review.DecideAsync(list.Version!, change.Source, change.Id, WordReviewDecision.Accept);

        Assert.Equal(WordReviewStatus.Unsupported, denied.Status);
    }

    [Fact]
    public async Task NativeReportsLostWriteResponseAndRefreshesWithoutReplaying()
    {
        int posts = 0;
        using var client = new NativeWordReviewClient(Origin, "", "", new Respond((request, _) =>
        {
            if (request.Method == HttpMethod.Get)
                return Task.FromResult(posts == 0 ? Snapshot("initial", true, [NativeChange]) : Snapshot("saved", true, []));

            Assert.Equal(HttpMethod.Post, request.Method);
            posts++;
            throw new HttpRequestException("The response was lost.");
        }));
        IWordReviewSession review = client.ForDocument(DocumentId);
        var list = await review.ListAsync();
        var change = Assert.Single(list.Revisions!);

        var unknown = await review.DecideAsync(list.Version!, change.Source, change.Id, WordReviewDecision.Accept);

        Assert.Equal(WordReviewStatus.OutcomeUnknown, unknown.Status);
        Assert.Null(unknown.Version);
        var refreshed = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, refreshed.Status);
        Assert.Equal("saved", refreshed.Version);
        Assert.Empty(refreshed.Revisions!);
        Assert.Equal(1, posts);
    }

    private static HttpResponseMessage Snapshot(string version, bool canReview, WordTrackedChange[] revisions) =>
        new(HttpStatusCode.OK) { Content = JsonContent.Create(new { version, canReview, revisions, csrfToken = "test-csrf" }) };

    private static byte[] CreatePackage()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = new Document(new Body(
                new Paragraph(new InsertedRun(new Run(new Text("Accepted"))) { Id = "7", Author = "Author" }),
                new Paragraph(new InsertedRun(new Run(new Text("Draft"))) { Id = "8", Author = "Author" })));
        }
        return stream.ToArray();
    }

    private sealed class Respond(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> send) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            send(request, cancellationToken);
    }
}
