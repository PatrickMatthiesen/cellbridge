using System.IO.Packaging;
using System.Net;
using CellBridge.AspNetCore;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.Client.Tests;

public sealed class WordReviewSessionTests
{
    private const string DocumentPath = "/shared/word-review.docx";
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static readonly CellBridgeDocumentSessionOptions Writer = new()
    {
        Mode = CellBridgeDocumentSessionMode.LazyWriter,
    };

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReviewsTrackedChangesByBodyBlockAndPersistsTheDecisions(bool overHttp)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var baseRevision = session.Revision;
        var changes = session.ListTrackedChanges();
        Assert.Collection(changes,
            item => Assert.Equal(new("insert:7", 2, "insert", "new", "Author", "2026-12-01T10:00:00Z", 5, 3, true), item),
            item => Assert.Equal(new("delete:8", 2, "delete", " draft", "Author", null, 8, 0, true), item));

        var copy = Assert.IsAssignableFrom<IList<WordTrackedChange>>(session.ListTrackedChanges());
        copy[0] = changes[1];
        Assert.Equal(changes, session.ListTrackedChanges());

        var wrongSource = await session.ReviewAsync(1, changes[0].Id, WordReviewDecision.Accept, baseRevision);
        Assert.Equal(OfficeWriteStatus.Conflict, wrongSource.Status);
        var unknownBase = await session.ReviewAsync(2, changes[0].Id, WordReviewDecision.Accept, "unretained");
        Assert.Equal(OfficeWriteStatus.BaseRevisionUnavailable, unknownBase.Status);

        var accepted = await session.ReviewAsync(2, changes[0].Id, WordReviewDecision.Accept, baseRevision);
        Assert.Equal(OfficeWriteStatus.Success, accepted.Status);
        var oldTarget = await session.ReviewAsync(2, changes[1].Id, WordReviewDecision.Reject, baseRevision);
        Assert.Equal(OfficeWriteStatus.Conflict, oldTarget.Status);
        var rejected = await session.ReviewAsync(2, changes[1].Id, WordReviewDecision.Reject, accepted.Revision);
        Assert.Equal(OfficeWriteStatus.Success, rejected.Status);

        await using var freshDocument = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl);
        Assert.Empty(new WordDocumentSession(freshDocument).ListTrackedChanges());
        using var savedPackage = new MemoryStream(freshDocument.GetSnapshot().Package, writable: false);
        using var package = WordprocessingDocument.Open(savedPackage, false);
        var body = Assert.IsType<Body>(package.MainDocumentPart?.Document?.Body);
        Assert.Equal("Table cell", Assert.Single(body.Elements<Table>()).InnerText);
        var reviewed = body.Elements<Paragraph>().Last();
        Assert.Equal("Keep new draft.", reviewed.InnerText);
        Assert.NotNull(reviewed.Elements<Run>().Single(run => run.InnerText == "new").RunProperties?.Bold);
        Assert.NotNull(reviewed.Elements<Run>().Single(run => run.InnerText == " draft").RunProperties?.Italic);
        Assert.Equal(head.ContentVersion + 2, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ChangesInProtectedOrSignedDocumentsCannotBeReviewed(bool signed)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage(protectedDocument: !signed, signed: signed));
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var change = Assert.Single(session.ListTrackedChanges(), item => item.Kind == "insert");
        Assert.False(change.CanReview);

        var result = await session.ReviewAsync(change.Source, change.Id, WordReviewDecision.Accept, session.Revision);

        Assert.Equal(OfficeWriteStatus.Conflict, result.Status);
        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RejectsAStaleTargetBeforeOrDuringCommitWithoutRebasing(bool advanceDuringCommit)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new WordDocumentSession(peerDocument);

        async Task AdvanceAsync()
        {
            var change = Assert.Single(peer.ListTrackedChanges(), item => item.Kind == "delete");
            var save = await peer.ReviewAsync(change.Source, change.Id, WordReviewDecision.Accept, peer.Revision);
            Assert.Equal(OfficeWriteStatus.Success, save.Status);
        }

        var transport = new ObserveSaves(host.Transport, async (_, send) =>
        {
            if (advanceDuringCommit)
                await AdvanceAsync();
            return await send();
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var baseRevision = session.Revision;
        var target = Assert.Single(session.ListTrackedChanges(), item => item.Kind == "insert");
        if (!advanceDuringCommit)
            await AdvanceAsync();

        var result = await session.ReviewAsync(target.Source, target.Id, WordReviewDecision.Accept, baseRevision);

        Assert.Equal(OfficeWriteStatus.Conflict, result.Status);
        Assert.Equal(peer.Revision, result.Revision);
        Assert.Equal(target, Assert.Single(session.ListTrackedChanges()));
        Assert.Equal(advanceDuringCommit ? 1 : 0, transport.Proposals.Count);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData("transport", "The HTTP request failed.")]
    [InlineData("timeout", "The Office request timed out.")]
    [InlineData("malformed", "The response was malformed or incomplete.")]
    public async Task LostReviewResponseRetainsAndReplaysTheExactProposal(string failure, string expectedDetail)
    {
        const string privateMessage = "Untrusted response detail.";
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        var transport = new ObserveSaves(host.Transport, async (attempt, send) =>
        {
            var response = await send();
            if (attempt <= 2)
                throw failure switch
                {
                    "timeout" => new HttpRequestException(privateMessage, new TaskCanceledException(privateMessage)),
                    "malformed" => new InvalidDataException(privateMessage),
                    _ => new HttpRequestException(privateMessage),
                };
            return response;
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var baseRevision = session.Revision;
        var target = Assert.Single(session.ListTrackedChanges(), item => item.Kind == "insert");

        var unknown = await session.ReviewAsync(target.Source, target.Id, WordReviewDecision.Reject, baseRevision);

        Assert.Equal(OfficeWriteStatus.OutcomeUnknown, unknown.Status);
        Assert.Equal($"The original upload may have been applied. {expectedDetail} The proposal is still pending. " +
            "Use RetryPendingCommitAsync() to retry it. A new edit could duplicate the change.", unknown.Detail);
        Assert.True(session.HasPendingCommit);
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.ReviewAsync(target.Source, target.Id,
            WordReviewDecision.Reject, baseRevision));
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.SyncAsync());

        var saved = await session.RetryPendingCommitAsync();
        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.False(session.HasPendingCommit);
        Assert.Equal("delete:8", Assert.Single(session.ListTrackedChanges()).Id);
        Assert.Equal(3, transport.Proposals.Count);
        Assert.All(transport.Proposals, proposal =>
        {
            Assert.Equal(transport.Proposals[0].RequestId, proposal.RequestId);
            Assert.Equal(transport.Proposals[0].Payload, proposal.Payload);
        });
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(HttpStatusCode.Unauthorized, false)]
    [InlineData(HttpStatusCode.Forbidden, false)]
    [InlineData(HttpStatusCode.Forbidden, true)]
    public async Task OfficeReviewDistinguishesUploadDenialFromDenialAfterLostResponse(HttpStatusCode denial,
        bool loseFirstResponse)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        var transport = new ObserveSaves(host.Transport, async (attempt, send) =>
        {
            if (loseFirstResponse && attempt == 1)
            {
                await send();
                throw new HttpRequestException("The response was lost.");
            }
            throw new HttpRequestException("The upload was denied.", null, denial);
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var review = new OfficeWordReviewSession(document);
        var list = await review.ListAsync();
        var target = Assert.Single(list.Revisions!, item => item.Kind == "insert");

        var result = await review.DecideAsync(list.Version!, target.Source, target.Id, WordReviewDecision.Accept);

        Assert.Equal(loseFirstResponse ? WordReviewStatus.OutcomeUnknown : WordReviewStatus.AccessDenied, result.Status);
        Assert.Equal(loseFirstResponse ? 2 : 1, transport.Proposals.Count);
        if (loseFirstResponse)
        {
            Assert.Equal(transport.Proposals[0].RequestId, transport.Proposals[1].RequestId);
            Assert.Equal(transport.Proposals[0].Payload, transport.Proposals[1].Payload);
        }
        var refreshed = await review.ListAsync();
        Assert.Equal(loseFirstResponse ? WordReviewStatus.OutcomeUnknown : WordReviewStatus.Success, refreshed.Status);
        Assert.Equal(list.Version, refreshed.Version);
        Assert.Equal(head.ContentVersion + (loseFirstResponse ? 1 : 0),
            (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(WordReviewStatus.AcknowledgedButUnverified)]
    [InlineData(WordReviewStatus.ContentMismatch)]
    public async Task AcknowledgedDecisionRetainsItsVerificationOutcomeUntilRelisted(WordReviewStatus expected)
    {
        bool mismatch = expected == WordReviewStatus.ContentMismatch;
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var transport = new ObserveSaves(host.Transport, async (_, send) =>
        {
            var response = await send();
            if (mismatch)
            {
                await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport,
                    host.DocumentUrl, Writer);
                var peer = new WordDocumentSession(peerDocument);
                var deletion = Assert.Single(peer.ListTrackedChanges(), item => item.Kind == "delete");
                var edit = await peer.ReviewAsync(deletion.Source, deletion.Id, WordReviewDecision.Accept, peer.Revision);
                Assert.Equal(OfficeWriteStatus.Success, edit.Status);
            }
            Assert.Single(Assert.Single(response.Response.Responses).SubResponses)
                .SubResponseDataAttributes["ContainsHotboxData"] = "True";
            return response;
        }) { PostUploadQueryContainsHotboxData = !mismatch };
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var review = new OfficeWordReviewSession(document);
        var listed = await review.ListAsync();
        var target = Assert.Single(listed.Revisions!, item => item.Kind == "insert");

        var result = await review.DecideAsync(listed.Version!, target.Source, target.Id, WordReviewDecision.Accept);

        Assert.Equal(expected, result.Status);
        Assert.Contains("Sync and inspect", result.Message);
        if (mismatch)
            Assert.Matches(@"returned \d+ bytes|first differ at byte offset", result.Message!);
        else
            Assert.Contains("ContainsHotboxData", result.Message);
        Assert.Equal(result, await review.DecideAsync(listed.Version!, target.Source, target.Id, WordReviewDecision.Accept));
        Assert.Single(transport.Proposals);

        var refreshed = await review.ListAsync();
        Assert.Equal(WordReviewStatus.Success, refreshed.Status);
        Assert.NotEqual(listed.Version, refreshed.Version);
        Assert.DoesNotContain(refreshed.Revisions!, item => item.Kind == "insert");
        if (mismatch)
            Assert.Empty(refreshed.Revisions!);
        Assert.Equal(WordReviewStatus.BaseRevisionUnavailable,
            (await review.DecideAsync(listed.Version!, target.Source, target.Id, WordReviewDecision.Accept)).Status);
        Assert.Single(transport.Proposals);
        Assert.Equal(head.ContentVersion + (mismatch ? 2 : 1),
            (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task AllowsListingButDeniesReviewWhenTheTransportHasNoCapability()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(CreatePackage());
        await using var document = await CellBridgeDocumentSession.OpenAsync(new UnadvertisedTransport(host.Transport),
            host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var target = Assert.Single(session.ListTrackedChanges(), item => item.Kind == "insert");

        await Assert.ThrowsAsync<NotSupportedException>(() => session.ReviewAsync(target.Source, target.Id,
            WordReviewDecision.Accept, session.Revision));

        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    internal static byte[] CreatePackage(bool protectedDocument = false, bool signed = false)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body($"""
                <w:body xmlns:w="{WordNamespace}">
                  <w:p><w:r><w:t>Heading</w:t></w:r></w:p>
                  <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>
                    <w:tr><w:tc><w:p><w:r><w:t>Table cell</w:t></w:r></w:p></w:tc></w:tr>
                  </w:tbl>
                  <w:p>
                    <w:r><w:t xml:space="preserve">Keep </w:t></w:r>
                    <w:ins w:id="7" w:author="Author" w:date="2026-12-01T10:00:00Z">
                      <w:r><w:rPr><w:b/></w:rPr><w:t>new</w:t></w:r>
                    </w:ins>
                    <w:del w:id="8" w:author="Author">
                      <w:r><w:rPr><w:i/></w:rPr><w:delText xml:space="preserve"> draft</w:delText></w:r>
                    </w:del>
                    <w:r><w:t>.</w:t></w:r>
                  </w:p>
                  <w:sectPr/>
                </w:body>
                """));
            if (protectedDocument)
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings(
                    new DocumentProtection { Edit = DocumentProtectionValues.ReadOnly, Enforcement = true });
        }

        if (signed)
        {
            using var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite);
            var origin = new Uri("/_xmlsignatures/origin.sigs", UriKind.Relative);
            package.CreatePart(origin, "application/vnd.openxmlformats-package.digital-signature-origin");
            package.CreateRelationship(origin, TargetMode.Internal,
                "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin");
        }

        return stream.ToArray();
    }

    private sealed class ObserveSaves(ICellBridgeClientTransport inner,
        Func<int, Func<Task<CellStorageExecution>>, Task<CellStorageExecution>> intercept) : ICellBridgeClientTransport
    {
        public bool SupportsConditionalReview => inner.SupportsConditionalReview;
        public List<(Guid RequestId, byte[] Payload)> Proposals { get; } = [];
        public bool? PostUploadQueryContainsHotboxData { get; init; }

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            foreach (var subrequest in request.Requests.SelectMany(file => file.SubRequests))
            {
                if (subrequest.Type != SubRequestType.Cell || subrequest.SubRequestDataBinary is not { } payload)
                    continue;
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(payload));
                if (!binary.SubRequests.Any(item => item.Data is PutChangesSubRequestData))
                    continue;

                Proposals.Add((request.CorrelationId, payload));
                return await intercept(Proposals.Count, () => inner.ExecuteAsync(request, cancellationToken));
            }
            var execution = await inner.ExecuteAsync(request, cancellationToken);
            if (Proposals.Count > 0 && PostUploadQueryContainsHotboxData is { } cached)
            {
                foreach (var response in Assert.Single(execution.Response.Responses).SubResponses
                    .Where(item => item.Type == SubRequestType.Cell))
                    response.SubResponseDataAttributes["ContainsHotboxData"] = cached ? "True" : "False";
            }
            return execution;
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }

    private sealed class UnadvertisedTransport(ICellBridgeClientTransport inner) : ICellBridgeClientTransport
    {
        public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default) =>
            inner.ExecuteAsync(request, cancellationToken);

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }
}
