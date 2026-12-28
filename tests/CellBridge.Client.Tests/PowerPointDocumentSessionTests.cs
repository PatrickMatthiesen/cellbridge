using System.IO.Compression;
using System.Net;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Client.PowerPoint;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client.Tests;

public sealed class PowerPointDocumentSessionTests
{
    private const string DocumentPath = "/shared/powerpoint-commands.pptx";
    private static readonly CellBridgeDocumentSessionOptions Writer = new()
    {
        Mode = CellBridgeDocumentSessionMode.LazyWriter,
        EnableRealTime = false,
    };

    [Fact]
    public async Task SharePointReaderOpensOneSlideWhenAFileChunkLooksLikeAMalformedLeafNode()
    {
        using var buffer = new MemoryStream();
        buffer.Write(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string name = "ppt/media/image.bin";
            using var image = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
            // The stored ZIP record begins at a chunk boundary. After the local header
            // and ASCII name, pad to the next chunk and mimic a leaf with a type 3 body.
            image.Write(new byte[FsshttpdChunker.DefaultChunkSize - 30 - name.Length]);
            image.Write([0xfc, 0x02, 0x03]);
        }

        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(true, documentPath: DocumentPath);
        var package = buffer.ToArray();
        await host.CreateAsync(package);
        using var http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false });
        var transport = HttpCellBridgeTransport.ForSharePoint(http, new Uri(host.DocumentUrl.GetLeftPart(UriPartial.Authority)));
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.Reader, EnableRealTime = false });
        Assert.Equal(package, document.GetSnapshot().Package);
        Assert.Single(new PowerPointPresentationSession(document).ListSlides());
    }

    [Fact]
    public async Task CommandsAndLocalReadsShareOnlyTheCurrentPresentation()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var list = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Same(list.Slides, session.ListSlides());
        var slide = Assert.Single(list.Slides!);
        var read = await session.ExecuteAsync(new(PowerPointDocumentOperation.ReadSlide, SlideId: slide.Id));
        Assert.Same(slide, read.Slide);
        var saved = await session.ExecuteAsync(new(PowerPointDocumentOperation.SetSlideNotes, list.Version, slide.Id,
            Text: "Updated"));
        Assert.Equal(PowerPointDocumentStatus.Success, saved.Status);
        Assert.Equal("Updated", session.ReadSlide(slide.Id).Notes);
        Assert.Null(slide.Notes);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReopenAcceptsTheCurrentVersionAndRejectsAnUnavailableBase(bool overHttp)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp, documentPath: DocumentPath);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await using var original = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        IPowerPointDocumentSession source = new PowerPointPresentationSession(original);
        var listed = await source.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(PowerPointDocumentStatus.Success, listed.Status);
        Assert.Null(listed.CanEdit);
        var version = Assert.IsType<string>(listed.Version);
        Assert.DoesNotContain(original.GetSnapshot().Revision, version);
        var slideId = Assert.Single(listed.Slides!).Id;

        await using var second = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        IPowerPointDocumentSession reopened = new PowerPointPresentationSession(second);
        var write = await reopened.ExecuteAsync(new(PowerPointDocumentOperation.SetSlideNotes, version, slideId,
            Text: "First line\r\nSecond line"));
        Assert.Equal(PowerPointDocumentStatus.Success, write.Status);
        Assert.True(write.CanEdit);
        Assert.NotEqual(version, write.Version);

        var stale = await reopened.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, version));
        Assert.Equal(PowerPointDocumentStatus.Conflict, stale.Status);
        Assert.Equal(write.Version, stale.Version);

        await using var latest = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        IPowerPointDocumentSession fresh = new PowerPointPresentationSession(latest);
        var unavailable = await fresh.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, version));
        Assert.Equal(PowerPointDocumentStatus.BaseRevisionUnavailable, unavailable.Status);
        Assert.Equal(write.Version, unavailable.Version);
        var read = await fresh.ExecuteAsync(new(PowerPointDocumentOperation.ReadSlide, SlideId: slideId));
        Assert.Equal(PowerPointDocumentStatus.Success, read.Status);
        Assert.Equal("First line\nSecond line", read.Slide?.Notes);

        var unchanged = await fresh.ExecuteAsync(new(PowerPointDocumentOperation.SetSlideNotes, read.Version, slideId,
            Text: "First line\nSecond line"));
        Assert.Equal(PowerPointDocumentStatus.Success, unchanged.Status);
        Assert.Equal(read.Version, unchanged.Version);

        var added = await fresh.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, read.Version,
            LayoutFromSlideId: slideId));
        Assert.Equal(PowerPointDocumentStatus.Success, added.Status);
        Assert.IsType<uint>(added.AddedSlideId);
        var deleted = await fresh.ExecuteAsync(new(PowerPointDocumentOperation.DeleteSlide, added.Version, added.AddedSlideId));
        Assert.Equal(PowerPointDocumentStatus.Success, deleted.Status);
        Assert.Equal(head.ContentVersion + 3, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        await using var reader = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl);
        var persisted = Assert.Single(PowerPointPresentation.Open(reader.GetSnapshot().Package).ListSlides());
        Assert.Equal(slideId, persisted.Id);
        Assert.Equal("First line\nSecond line", persisted.Notes);
    }

    [Fact]
    public async Task ExactVersionIsBoundToTheDiscoveredResourceEvenWhenGraphRevisionsMatch()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await using var original = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var transport = new CommandTransport(host.Transport) { ResourceIdOverride = Guid.NewGuid().ToString("D") };
        await using var replacement = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        Assert.Equal(original.GetSnapshot().Revision, replacement.GetSnapshot().Revision);
        Assert.NotEqual(original.ResourceId, replacement.ResourceId);
        var first = new PowerPointPresentationSession(original);
        var second = new PowerPointPresentationSession(replacement);
        var originalList = await first.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        var secondList = await second.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.NotEqual(originalList.Version, secondList.Version);

        var result = await second.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, originalList.Version));

        Assert.Equal(PowerPointDocumentStatus.BaseRevisionUnavailable, result.Status);
        Assert.Empty(transport.Proposals);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StaleWritesDoNotRebaseAcrossUnrelatedPeerChanges(bool advanceDuringCommit)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new PowerPointPresentationSession(peerDocument);
        async Task AdvanceAsync() => Assert.Equal(OfficeWriteStatus.Success,
            (await peer.ApplyAsync(new PowerPointSetSlideNotes(256, "Peer notes"), peer.Revision)).Status);

        var transport = new CommandTransport(host.Transport)
        {
            InterceptSave = async (_, send) =>
            {
                if (advanceDuringCommit)
                    await AdvanceAsync();
                return await send();
            },
        };
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var listed = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        if (!advanceDuringCommit)
            await AdvanceAsync();

        var stale = await session.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, listed.Version));

        Assert.Equal(PowerPointDocumentStatus.Conflict, stale.Status);
        Assert.NotEqual(listed.Version, stale.Version);
        Assert.Equal(advanceDuringCommit ? 1 : 0, transport.Proposals.Count);
        var current = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(stale.Version, current.Version);
        Assert.Equal("Peer notes", Assert.Single(current.Slides!).Notes);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExplicitRetryReplaysTheExactPendingProposal(bool cancelRequest)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var cancel = new CancellationTokenSource();
        var transport = new CommandTransport(host.Transport)
        {
            InterceptSave = async (attempt, send) =>
            {
                var response = await send();
                if (cancelRequest && attempt == 1)
                {
                    await cancel.CancelAsync();
                    cancel.Token.ThrowIfCancellationRequested();
                }
                if (!cancelRequest && attempt <= 2)
                    throw new HttpRequestException("Lost PowerPoint response.");
                return response;
            },
        };
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var listed = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        var command = new PowerPointDocumentCommand(PowerPointDocumentOperation.AddSlide, listed.Version);

        if (cancelRequest)
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => session.ExecuteAsync(command, cancel.Token));
        else
            Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, (await session.ExecuteAsync(command)).Status);
        Assert.True(session.HasPendingCommit);
        Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, (await session.ExecuteAsync(command)).Status);
        Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, (await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides))).Status);
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.RetryPendingCommitAsync());
        Assert.Equal(cancelRequest ? 1 : 2, transport.Proposals.Count);

        var retried = await session.RetryPendingOperationAsync();

        Assert.Equal(PowerPointDocumentStatus.Success, retried.Status);
        Assert.False(session.HasPendingCommit);
        Assert.Equal(cancelRequest ? 2 : 3, transport.Proposals.Count);
        Assert.All(transport.Proposals, proposal =>
        {
            Assert.Equal(transport.Proposals[0].CorrelationId, proposal.CorrelationId);
            Assert.Equal(transport.Proposals[0].Payload, proposal.Payload);
        });
        var refreshed = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(2, refreshed.Slides!.Count);
        Assert.Contains(refreshed.Slides, slide => slide.Id == retried.AddedSlideId);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task SupersededPendingCommandBlocksTypedAndLegacyWritesUntilRefresh()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var transport = new CommandTransport(host.Transport)
        {
            InterceptSave = async (attempt, send) =>
            {
                var response = await send();
                return attempt <= 2 ? throw new HttpRequestException("Lost PowerPoint response.") : response;
            },
        };
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var first = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        var originalRevision = session.Revision;
        var command = new PowerPointDocumentCommand(PowerPointDocumentOperation.AddSlide, first.Version);
        Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, (await session.ExecuteAsync(command)).Status);

        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new PowerPointPresentationSession(peerDocument);
        Assert.Equal(OfficeWriteStatus.Success,
            (await peer.ApplyAsync(new PowerPointSetSlideNotes(256, "Peer notes"), peer.Revision)).Status);

        var retried = await session.RetryPendingOperationAsync();

        Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, retried.Status);
        Assert.False(session.HasPendingCommit);
        Assert.Null(retried.Version);
        Assert.Contains("The original upload may have been applied", retried.Message);
        Assert.Equal(retried, await session.ExecuteAsync(command));
        Assert.Equal(retried, await session.RetryPendingOperationAsync());
        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            session.ApplyAsync(new PowerPointAddSlide(), originalRevision));
        Assert.Equal(originalRevision, session.Revision);
        Assert.Equal(3, transport.Proposals.Count);
        var current = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(PowerPointDocumentStatus.Success, current.Status);
        Assert.Equal(2, current.Slides!.Count);
        Assert.Equal("Peer notes", current.Slides[0].Notes);
        Assert.Equal(PowerPointDocumentStatus.Conflict, (await session.ExecuteAsync(command)).Status);
        Assert.Equal(head.ContentVersion + 2, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        await using var reopened = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl);
        var persisted = new PowerPointPresentationSession(reopened).ListSlides();
        Assert.Equal(2, persisted.Count);
        Assert.Equal("Peer notes", persisted[0].Notes);
    }

    [Theory]
    [InlineData(PowerPointDocumentStatus.AcknowledgedButUnverified)]
    [InlineData(PowerPointDocumentStatus.ContentMismatch)]
    public async Task AcknowledgedCommandRetainsItsVerificationOutcomeUntilRefresh(PowerPointDocumentStatus expected)
    {
        bool mismatch = expected == PowerPointDocumentStatus.ContentMismatch;
        const string peerNotes = "Notes from a second editor.";
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        var transport = new CommandTransport(host.Transport)
        {
            PostUploadQueryContainsHotboxData = !mismatch,
            InterceptSave = async (_, send) =>
            {
                var response = await send();
                if (mismatch)
                {
                    await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport,
                        host.DocumentUrl, Writer);
                    var peer = new PowerPointPresentationSession(peerDocument);
                    var edit = await peer.ApplyAsync(new PowerPointSetSlideNotes(256, peerNotes), peer.Revision);
                    Assert.Equal(OfficeWriteStatus.Success, edit.Status);
                }
                Assert.Single(Assert.Single(response.Response.Responses).SubResponses)
                    .SubResponseDataAttributes["ContainsHotboxData"] = "True";
                return response;
            },
        };
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var listed = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        var command = new PowerPointDocumentCommand(PowerPointDocumentOperation.AddSlide, listed.Version);

        var result = await session.ExecuteAsync(command);

        Assert.Equal(expected, result.Status);
        Assert.Contains("Sync and inspect", result.Message);
        if (mismatch)
            Assert.Matches(@"returned \d+ bytes|first differ at byte offset", result.Message!);
        else
            Assert.Contains("ContainsHotboxData", result.Message);
        Assert.Null(result.AddedSlideId);
        Assert.False(session.HasPendingCommit);
        Assert.Equal(result, await session.ExecuteAsync(command));
        Assert.Equal(result, await session.RetryPendingOperationAsync());
        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            session.ApplyAsync(new PowerPointAddSlide(), session.Revision));
        Assert.Single(transport.Proposals);

        var refreshed = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(PowerPointDocumentStatus.Success, refreshed.Status);
        Assert.NotEqual(listed.Version, refreshed.Version);
        Assert.Equal(2, refreshed.Slides!.Count);
        if (mismatch)
            Assert.Equal(peerNotes, refreshed.Slides[0].Notes);
        Assert.Equal(PowerPointDocumentStatus.Conflict, (await session.ExecuteAsync(command)).Status);
        Assert.Single(transport.Proposals);
        Assert.Equal(head.ContentVersion + (mismatch ? 2 : 1),
            (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task CommandsDistinguishInvalidMissingReadOnlyAndUnsupportedRequests()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: DocumentPath);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read);
        await using var reader = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl);
        var readOnly = new PowerPointPresentationSession(reader);
        var available = await readOnly.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.False(available.CanEdit);
        Assert.Equal(PowerPointDocumentStatus.AccessDenied,
            (await readOnly.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, available.Version))).Status);

        var transport = new CommandTransport(host.Transport) { ConditionalWrites = false };
        await using var unsupportedDocument = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var unsupported = new PowerPointPresentationSession(unsupportedDocument);
        var listed = await unsupported.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(PowerPointDocumentStatus.Success, listed.Status);
        Assert.False(listed.CanEdit);
        Assert.Equal(PowerPointDocumentStatus.Unsupported,
            (await unsupported.ExecuteAsync(new(PowerPointDocumentOperation.DeleteSlide, listed.Version, 256))).Status);
        Assert.Empty(transport.Proposals);

        await using var eagerDocument = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = CellBridgeDocumentSessionMode.EagerWriter, EnableRealTime = false });
        var eager = new PowerPointPresentationSession(eagerDocument);
        var eagerList = await eager.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(PowerPointDocumentStatus.Success, eagerList.Status);
        Assert.True(eagerList.CanEdit);

        await using var peer = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(peer);
        var peerList = await session.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
        Assert.Equal(PowerPointDocumentStatus.Success, peerList.Status);
        Assert.Null(peerList.CanEdit);
        Assert.Equal(PowerPointDocumentStatus.AccessDenied,
            (await session.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide, available.Version))).Status);
        Assert.Equal(PowerPointDocumentStatus.InvalidCommand,
            (await session.ExecuteAsync(new(PowerPointDocumentOperation.SetSlideNotes, available.Version, 256, Text: "\0"))).Status);
        Assert.Equal(PowerPointDocumentStatus.InvalidCommand,
            (await session.ExecuteAsync(new(PowerPointDocumentOperation.AddSlide))).Status);
        Assert.Equal(PowerPointDocumentStatus.InvalidCommand,
            (await session.ExecuteAsync(new((PowerPointDocumentOperation)int.MaxValue))).Status);
        Assert.Equal(PowerPointDocumentStatus.NotFound,
            (await session.ExecuteAsync(new(PowerPointDocumentOperation.ReadSlide, SlideId: 257))).Status);
        Assert.Equal(PowerPointDocumentStatus.NotFound,
            (await session.ExecuteAsync(new(PowerPointDocumentOperation.SetShapeText, available.Version, 256, 27, "Missing"))).Status);
        Assert.Throws<JsonException>(() => JsonSerializer.Deserialize<PowerPointDocumentCommand>("{}"));
        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    private sealed class CommandTransport(ICellBridgeClientTransport inner) : ICellBridgeClientTransport
    {
        public bool ConditionalWrites { get; init; } = true;
        public bool SupportsConditionalReview => ConditionalWrites && inner.SupportsConditionalReview;
        public string? ResourceIdOverride { get; init; }
        public Func<int, Func<Task<CellStorageExecution>>, Task<CellStorageExecution>>? InterceptSave { get; init; }
        public bool? PostUploadQueryContainsHotboxData { get; init; }
        public List<(Guid CorrelationId, byte[] Payload)> Proposals { get; } = [];

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            var file = Assert.Single(request.Requests);
            if (ResourceIdOverride is not null)
            {
                // Query the same package under a different reported document identity.
                file.UseResourceId = false;
                file.ResourceId = null;
            }

            foreach (var subrequest in file.SubRequests)
            {
                if (subrequest.Type != SubRequestType.Cell || subrequest.SubRequestDataBinary is not { } payload)
                    continue;
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(payload));
                if (!binary.SubRequests.Any(operation => operation.Data is PutChangesSubRequestData))
                    continue;
                Proposals.Add((request.CorrelationId, payload));
                if (InterceptSave is not null)
                    return await InterceptSave(Proposals.Count, () => inner.ExecuteAsync(request, cancellationToken));
            }

            var execution = await inner.ExecuteAsync(request, cancellationToken);
            if (ResourceIdOverride is not null && file.SubRequests.Any(item => item.Type == SubRequestType.WhoAmI))
                Assert.Single(execution.Response.Responses).ResourceId = ResourceIdOverride;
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
}
