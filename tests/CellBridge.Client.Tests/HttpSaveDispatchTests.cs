using System.IO.Compression;
using System.Net;
using System.Text;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using static CellBridge.Client.Tests.DocumentSessionScenarioTests;

namespace CellBridge.Client.Tests;

public sealed class HttpSaveDispatchTests
{
    private static readonly CellBridgeDocumentSessionOptions Writer = new()
    {
        Mode = CellBridgeDocumentSessionMode.EagerWriter,
        EnableRealTime = false,
        AutomaticallyRenewParticipation = false,
    };

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task TokenFailureRetainsOnlyPreviouslyDispatchedUploads(bool lostResponse, bool cancel)
    {
        await using var host = await ScenarioHost.StartAsync(true);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        var changed = AddPart(original, 32);
        var head = await host.CreateAsync(original);
        using var cancellation = new CancellationTokenSource();
        var handler = new ObserveUploads { LostResponses = lostResponse ? 1 : 0 };
        using var http = new HttpClient(handler);
        bool failed = false;
        ValueTask<string> Token(CancellationToken token)
        {
            if (!failed && handler.StatusRead && handler.Uploads.Count == handler.LostResponses)
            {
                failed = true;
                if (!cancel)
                    throw new InvalidOperationException("private token failure");
                cancellation.Cancel();
                // The callback can return normally even when canceled.
                Assert.True(token.IsCancellationRequested);
            }
            return ValueTask.FromResult("token");
        }
        var transport = new HttpCellBridgeTransport(http, new Uri(host.DocumentUrl, "/"), bearerTokenProvider: Token);
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var revision = session.Revision;
        Task<CellBridgeCommitResult> SaveAsync() => session.TryCommitAsync(revision, changed, cancellation.Token);

        if (cancel)
            await Assert.ThrowsAnyAsync<OperationCanceledException>(SaveAsync);
        else if (lostResponse)
        {
            var result = await SaveAsync();
            Assert.Equal(CellBridgeCommitStatus.OutcomeUnknown, result.Status);
            Assert.True(result.HasPendingCommit);
            Assert.DoesNotContain("private token failure", result.Detail);
        }
        else
            await Assert.ThrowsAsync<HttpRequestException>(SaveAsync);
        Assert.True(failed);
        Assert.Equal(handler.LostResponses, handler.Uploads.Count);
        Assert.Equal(head.ContentVersion + (uint)handler.LostResponses,
            (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
        if (lostResponse)
        {
            if (!cancel)
            {
                failed = false;
                Assert.True((await SaveAsync()).HasPendingCommit);
                Assert.Single(handler.Uploads);
            }
            await Assert.ThrowsAsync<InvalidOperationException>(() => session.SyncRevisionAsync());
            await Assert.ThrowsAsync<InvalidOperationException>(() => session.TryCommitAsync(revision, original));
        }
        else
            Assert.Equal(revision, await session.SyncRevisionAsync());

        Assert.True((await session.TryCommitAsync(revision, changed)).Succeeded);
        handler.AssertReplays(handler.LostResponses + 1);
        Assert.Equal(changed, session.GetSnapshot().Package);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(true, HttpStatusCode.ServiceUnavailable)]
    [InlineData(false, HttpStatusCode.ServiceUnavailable)]
    [InlineData(true, HttpStatusCode.RequestTimeout)]
    [InlineData(false, HttpStatusCode.RequestTimeout)]
    [InlineData(true, HttpStatusCode.TooManyRequests)]
    [InlineData(false, HttpStatusCode.TooManyRequests)]
    [InlineData(true, HttpStatusCode.Unauthorized)]
    [InlineData(false, HttpStatusCode.Unauthorized)]
    [InlineData(true, HttpStatusCode.Forbidden)]
    [InlineData(false, HttpStatusCode.Forbidden)]
    public async Task LostResponseAllowsOnlyRetainedConditionalProposal(bool excel, HttpStatusCode failure)
    {
        var handler = failure == HttpStatusCode.ServiceUnavailable
            ? new ObserveUploads { LostResponses = 2 }
            : new ObserveUploads { LostResponses = 1, Rejection = failure };
        await using var host = await ScenarioHost.StartAsync(true,
            documentPath: excel ? "/shared/retry.xlsx" : "/shared/retry.pptx");
        var head = await host.CreateAsync(excel ? OfficeDocumentTemplates.CreateExcelWorkbook() :
            OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var http = new HttpClient(handler);
        var transport = new HttpCellBridgeTransport(http, new Uri(host.DocumentUrl, "/"), bearerTokenProvider: handler.Token);
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        if (excel)
        {
            var workbook = new ExcelWorkbookSession(session);
            var current = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
            var write = new ExcelDocumentCommand(ExcelDocumentOperation.AddSheet, current.Version, SheetName: "Added");
            Assert.Equal(ExcelDocumentStatus.OutcomeUnknown, (await workbook.ExecuteAsync(write)).Status);
            Assert.False(session.SupportsConditionalReview);
            Assert.Equal(ExcelDocumentStatus.OutcomeUnknown, (await workbook.ExecuteAsync(write with { SheetName = "Other" })).Status);
            Assert.Equal(ExcelDocumentStatus.Unsupported, (await new ExcelWorkbookSession(session).ExecuteAsync(write)).Status);
            handler.Refresh();
            Assert.Equal(ExcelDocumentStatus.Success, (await workbook.RetryPendingOperationAsync()).Status);
            Assert.Equal("Added", workbook.ListSheets()[^1].Name);
        }
        else
        {
            var slides = new PowerPointPresentationSession(session);
            var current = await slides.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides));
            var write = new PowerPointDocumentCommand(PowerPointDocumentOperation.AddSlide, current.Version);
            Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, (await slides.ExecuteAsync(write)).Status);
            Assert.False(session.SupportsConditionalReview);
            Assert.Equal(PowerPointDocumentStatus.OutcomeUnknown, (await slides.ExecuteAsync(write)).Status);
            Assert.Equal(PowerPointDocumentStatus.Unsupported,
                (await new PowerPointPresentationSession(session).ExecuteAsync(write)).Status);
            handler.Refresh();
            Assert.Equal(PowerPointDocumentStatus.Success, (await slides.RetryPendingOperationAsync()).Status);
            Assert.Equal(2, slides.ListSlides().Count);
        }
        handler.AssertReplays(3);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(HttpStatusCode.Unauthorized)]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.RequestTimeout)]
    [InlineData(HttpStatusCode.TooManyRequests)]
    [InlineData(HttpStatusCode.TemporaryRedirect)]
    public async Task WordReviewRetriesAfterDenialOrTransientFailureButRefusesRedirect(HttpStatusCode failure)
    {
        await using var host = await ScenarioHost.StartAsync(true, documentPath: "/shared/retry.docx");
        var head = await host.CreateAsync(WordReviewSessionTests.CreatePackage());
        var handler = new ObserveUploads { LostResponses = 1, Rejection = failure };
        using var http = new HttpClient(handler);
        var transport = new HttpCellBridgeTransport(http, new Uri(host.DocumentUrl, "/"), bearerTokenProvider: handler.Token);
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var word = new WordDocumentSession(session);
        var change = word.ListTrackedChanges()[0];
        Task<OfficeWriteResult> Review() => word.ReviewAsync(change.Source, change.Id, WordReviewDecision.Accept, word.Revision);

        var unknown = await Review();
        Assert.Equal(OfficeWriteStatus.OutcomeUnknown, unknown.Status);
        // The transport tries to parse XML on 408 and 429 before checking the HTTP status.
        Assert.Contains(failure is HttpStatusCode.RequestTimeout or HttpStatusCode.TooManyRequests
            ? "The response was malformed or incomplete."
            : $"The Office service returned HTTP {(int)failure}.", unknown.Detail);
        Assert.Contains("Use RetryPendingCommitAsync() to retry it.", unknown.Detail);
        Assert.DoesNotContain("Sync and inspect", unknown.Detail);
        Assert.False(session.SupportsConditionalReview);
        await Assert.ThrowsAsync<InvalidOperationException>(Review);
        handler.Refresh();
        var retry = await word.RetryPendingCommitAsync();
        bool redirected = failure == HttpStatusCode.TemporaryRedirect;
        Assert.Equal(redirected ? OfficeWriteStatus.OutcomeUnknown : OfficeWriteStatus.Success, retry.Status);
        Assert.Equal(redirected, word.HasPendingCommit);
        handler.AssertReplays(redirected ? 2 : 3);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Theory]
    [InlineData(HttpStatusCode.Unauthorized)]
    [InlineData(HttpStatusCode.Forbidden)]
    public async Task InitialDenialDoesNotRetainOrResendUpload(HttpStatusCode denial)
    {
        await using var host = await ScenarioHost.StartAsync(true);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var handler = new ObserveUploads { Rejection = denial };
        using var http = new HttpClient(handler);
        var transport = new HttpCellBridgeTransport(http, new Uri(host.DocumentUrl, "/"), bearerTokenProvider: handler.Token);
        await using var session = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var workbook = new ExcelWorkbookSession(session);
        var current = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        var write = new ExcelDocumentCommand(ExcelDocumentOperation.AddSheet, current.Version, SheetName: "Added");

        Assert.Equal(ExcelDocumentStatus.AccessDenied, (await workbook.ExecuteAsync(write)).Status);
        Assert.False(session.SupportsConditionalReview);
        Assert.False(workbook.HasPendingCommit);
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, (await workbook.RetryPendingOperationAsync()).Status);
        Assert.Single(handler.Uploads);
        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task SyncRevisionAvoidsCopyingAnUnchangedPackageAndPublicSnapshotsRemainDetached()
    {
        await using var host = await ScenarioHost.StartAsync(false);
        var original = AddPart(OfficeDocumentTemplates.CreateExcelWorkbook(), 4 * 1024 * 1024);
        await host.CreateAsync(original);
        await using var session = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var published = session.BorrowSnapshot();
        await session.SyncRevisionAsync();

        var start = GC.GetAllocatedBytesForCurrentThread();
        var sync = session.SyncRevisionAsync();
        var allocated = GC.GetAllocatedBytesForCurrentThread() - start;
        Assert.True(sync.IsCompletedSuccessfully);
        Assert.Equal(published.Revision, await sync);
        Assert.InRange(allocated, 0, original.Length - 1);
        Assert.Same(published.Package, session.BorrowSnapshot().Package);
        Array.Clear((await session.SyncAsync()).Package);
        Array.Clear(session.GetSnapshot().Package);
        Assert.Equal(original, published.Package);

        await using var other = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var changed = OfficeDocumentTemplates.CreateExcelWorkbook();
        var saved = await other.TryCommitAsync(published.Revision, changed);
        Assert.True(saved.Succeeded);
        Assert.NotEqual(published.Revision, saved.Revision);
        Assert.Equal(saved.Revision, await session.SyncRevisionAsync());
        Assert.Equal(changed, session.GetSnapshot().Package);
    }

    private static byte[] AddPart(byte[] package, int length)
    {
        using var stream = new MemoryStream();
        stream.Write(package);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        using (var entry = zip.CreateEntry("custom/data.bin", CompressionLevel.NoCompression).Open())
            entry.Write(new byte[length]);
        return stream.ToArray();
    }

    private sealed class ObserveUploads : DelegatingHandler
    {
        internal ObserveUploads() : base(new HttpClientHandler()) { }
        internal int LostResponses { get; init; }
        internal HttpStatusCode? Rejection { get; init; }
        private bool _refreshed;
        internal ValueTask<string> Token(CancellationToken _) =>
            ValueTask.FromResult(_refreshed ? "fresh" : Uploads.Count == LostResponses ? "expired" : "original");

        internal void Refresh()
        {
            AssertReplays(2);
            _refreshed = true;
        }

        internal bool StatusRead { get; private set; }
        internal List<(Guid Id, byte[] Payload)> Uploads { get; } = [];

        internal void AssertReplays(int count)
        {
            Assert.Equal(count, Uploads.Count);
            Assert.All(Uploads, item =>
            {
                Assert.Equal(Uploads[0].Id, item.Id);
                Assert.Equal(Uploads[0].Payload, item.Payload);
            });
        }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            var content = request.Content!;
            var type = content.Headers.ContentType!;
            bool upload = false;
            if (type.MediaType == "multipart/related")
            {
                var parts = MtomMessageParser.ParseViews(await content.ReadAsByteArrayAsync(ct), type.ToString());
                var payload = parts[1].Content;
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(payload));
                upload = binary.SubRequests.Any(sub => sub.RequestType == RequestTypes.PutChanges);
                if (upload)
                {
                    var envelope = CellStorageRequestParser.Parse(Encoding.UTF8.GetString(parts[0].ContentMemory.Span));
                    Uploads.Add((envelope.CorrelationId, payload));
                    if (Rejection is { } rejection && request.Headers.Authorization?.Parameter == "expired")
                        return new(rejection)
                        {
                            RequestMessage = request,
                            Content = new StringContent("<error/>", Encoding.UTF8, "text/xml"),
                        };
                    if (_refreshed)
                        Assert.Equal("fresh", request.Headers.Authorization?.Parameter);
                }
            }
            else if ((await content.ReadAsStringAsync(ct)).Contains("GetCoauthoringStatus", StringComparison.Ordinal))
                StatusRead = true;

            var response = await base.SendAsync(request, ct);
            if (!upload || Uploads.Count > LostResponses)
                return response;
            response.Dispose();
            if (Rejection is not null)
                throw new HttpRequestException("The response was lost.");
            return new(HttpStatusCode.ServiceUnavailable) { RequestMessage = request };
        }
    }
}
