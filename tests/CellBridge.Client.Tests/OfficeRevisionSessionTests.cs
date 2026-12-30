using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client.Tests;

public sealed class OfficeRevisionSessionTests
{
    private static readonly CellBridgeDocumentSessionOptions Writer = new()
    {
        Mode = CellBridgeDocumentSessionMode.LazyWriter,
    };

    [Fact]
    public async Task ExcelReadCacheFollowsTheRawSessionAndReturnsDetachedCollections()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var original = OfficeDocumentTemplates.CreateExcelWorkbook();
        await host.CreateAsync(original);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new ExcelWorkbookSession(document);
        var revision = session.GetValidatedRevision();
        var summary = session.GetWorkbookSummary();
        var sheet = Assert.Single(summary.Sheets);
        Assert.IsAssignableFrom<IList<ExcelSheet>>(summary.Sheets)[0] = new(0, "Corrupted");
        Assert.Equal(sheet, Assert.Single(session.ListSheets()));

        var range = session.ReadRange(sheet.SheetId, "A1:B1");
        Assert.IsAssignableFrom<IList<ExcelCell>>(range)[0] = range[1];
        Assert.Equal("A1", session.ReadRange(sheet.SheetId, "A1:B1")[0].Address);
        Assert.Throws<ArgumentOutOfRangeException>(() => session.ReadRange(sheet.SheetId, "A1:B1", 1));

        var command = new ExcelDocumentCommand(ExcelDocumentOperation.ReadRange, SheetId: sheet.SheetId, Range: "A1:B1");
        var first = await session.ExecuteAsync(command);
        var cells = Assert.IsAssignableFrom<IList<ExcelCell>>(first.Cells);
        cells[0] = cells[1];
        Assert.Equal("A1", (await session.ExecuteAsync(command)).Cells![0].Address);
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, (await session.ExecuteAsync(command, 1)).Status);

        // A warmed read must not allocate a ZIP directory or another copy of the workbook.
        var start = GC.GetAllocatedBytesForCurrentThread();
        for (var index = 0; index < 16; index++)
        {
            _ = session.Revision;
            _ = session.GetValidatedRevision();
            _ = session.GetWorkbookSummary();
            _ = session.ReadRange(sheet.SheetId, "A1:B1");
        }
        Assert.InRange(GC.GetAllocatedBytesForCurrentThread() - start, 0, 32_768);

        var value = ExcelCellValue.String("raw change");
        var updated = ExcelWorkbook.MergeCells(original, original, sheet.SheetId, [new("A1", value)]).Package!;
        var committed = await document.TryCommitAsync(revision, updated);
        Assert.True(committed.Succeeded);
        Array.Clear(updated);
        Array.Clear(document.GetSnapshot().Package);
        Array.Clear((await document.SyncAsync()).Package);
        var latest = session.ReadRangeAtRevision(sheet.SheetId, "A1:B1");
        Assert.Equal(committed.Revision, latest.Revision);
        Assert.Equal(value, latest.Cells[0].Value);
        Assert.Equal(ExcelDocumentStatus.Conflict, (await session.ExecuteAsync(command with { Version = first.Version })).Status);
        Assert.Equal(value, (await session.ExecuteAsync(command)).Cells![0].Value);
    }

    [Fact]
    public async Task WordReadsItsOwnRevisionUntilSyncAndIsolatesParagraphs()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: "/shared/cache.docx");
        var original = WordDocumentTests.CreateBlankParagraphWithId();
        await host.CreateAsync(original);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var revision = session.Revision;
        var paragraphs = session.ReadParagraphs();
        Assert.IsAssignableFrom<IList<WordParagraph>>(paragraphs)[0] = paragraphs[0] with { Text = "Corrupted" };
        Assert.Empty(Assert.Single(session.ReadParagraphs()).Text);
        var start = GC.GetAllocatedBytesForCurrentThread();
        for (var index = 0; index < 16; index++)
        {
            _ = session.GetSummary();
            _ = session.ReadParagraphs();
        }
        Assert.InRange(GC.GetAllocatedBytesForCurrentThread() - start, 0, 32_768);

        var edits = WordDocument.Open(original);
        edits.ApplyEdits([new WordAppendParagraph("New text")]);
        var commit = await document.TryCommitAsync(revision, edits.ToArray());
        Assert.True(commit.Succeeded);
        Assert.Equal(revision, session.Revision);
        Assert.Single(session.ReadParagraphs());
        Assert.Equal(commit.Revision, await session.SyncAsync());
        Assert.Equal("New text", session.ReadParagraphs()[1].Text);
        Assert.Single(session.ComputeDiff(revision, commit.Revision).Changes);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task SynchronousReadsDoNotWaitForAnInFlightSave(bool excel)
    {
        var path = excel ? "/shared/save.xlsx" : "/shared/save.docx";
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: path);
        await host.CreateAsync(excel ? OfficeDocumentTemplates.CreateExcelWorkbook() : WordDocumentTests.CreateBlankParagraphWithId());
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var proceed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var transport = new InterceptSaves(host.Transport, async (_, send) =>
        {
            entered.SetResult();
            await proceed.Task;
            return await send();
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var revision = document.Revision;
        var workbook = excel ? new ExcelWorkbookSession(document) : null;
        var word = excel ? null : new WordDocumentSession(document);
        Task save = excel
            ? workbook!.SetCellsAsync(1, [new("A1", ExcelCellValue.Number(42))], revision)
            : word!.ApplyAsync(new WordAppendParagraph("New text"), revision);
        try
        {
            await entered.Task.WaitAsync(TimeSpan.FromSeconds(10));
            await Task.Run(() =>
            {
                if (excel)
                    Assert.Equal(revision, workbook!.ReadRangeAtRevision(1, "A1").Revision);
                else
                    Assert.Empty(word!.ComputeDiff(revision, revision).Changes);
            }).WaitAsync(TimeSpan.FromSeconds(5));
        }
        finally
        {
            proceed.TrySetResult();
            await save;
        }
        Assert.NotEqual(revision, document.Revision);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WordRebasesAConfirmedCoherencyConflictAndRejectsAnOverlappingEdit(bool overHttp)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp,
            enableRealTime: overHttp, documentPath: "/shared/revisions.docx");
        var head = await host.CreateAsync(WordDocumentTests.CreateBlankParagraphWithId());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new WordDocumentSession(peerDocument);
        var original = peer.Revision;
        var transport = new InterceptSaves(host.Transport, async (attempt, send) =>
        {
            if (attempt == 1)
            {
                var result = await peer.ApplyAsync(new WordAppendParagraph("Peer paragraph"), original);
                Assert.Equal(OfficeWriteStatus.Success, result.Status);
            }
            return await send();
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var paragraph = Assert.Single(session.ReadParagraphs());
        Assert.Equal(original, session.Revision);
        Assert.Empty((await host.ReadControlAsync(head.ResourceId)).Coordination.SchemaOwners);

        var saved = await session.ApplyAsync(new WordReplaceParagraph(paragraph.Reference, "Owner paragraph"), original);

        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.Equal(session.Revision, saved.Revision);
        Assert.Equal(2, transport.Proposals.Count);
        Assert.NotEqual(transport.Proposals[0].CorrelationId, transport.Proposals[1].CorrelationId);
        Assert.Equal(2, session.GetSummary().ParagraphCount);
        Assert.Equal(new[] { "Owner paragraph", "Peer paragraph" }, session.ReadParagraphs().Select(item => item.Text));
        var diff = session.ComputeDiff(original, saved.Revision, maxChanges: 1);
        Assert.Single(diff.Changes);
        Assert.True(diff.Truncated);
        Assert.Equal(2, (await host.ReadControlAsync(head.ResourceId)).Coordination.SchemaOwners.Length);
        if (overHttp)
            await AssertPersistedContentUpdateAsync(peerDocument, head.ContentVersion + 2);

        var overlap = await peer.ApplyAsync(new WordReplaceParagraph(paragraph.Reference, "Conflicting paragraph"), original);

        Assert.Equal(OfficeWriteStatus.Conflict, overlap.Status);
        Assert.Single(overlap.Conflicts);
        Assert.Equal(saved.Revision, peer.Revision);
        Assert.Equal(head.ContentVersion + 2, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task WordRequiresExplicitSyncBeforeRepeatingAnUnverifiedAppend()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp: false,
            documentPath: "/shared/unverified.docx");
        var head = await host.CreateAsync(WordDocumentTests.CreateBlankParagraphWithId());
        var transport = new FailFirstSaveVerification(host.Transport);
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var original = session.Revision;
        var append = new WordAppendParagraph("First paragraph");

        var unknown = await session.ApplyAsync(append, original);

        Assert.Equal(OfficeWriteStatus.AcknowledgedButUnverified, unknown.Status);
        Assert.Equal("The server acknowledged the upload with an incomplete or inconsistent receipt. " +
            "Full readback could not verify the save. The HTTP request failed. " +
            "No proposal is pending. Sync and inspect the document before resubmitting to avoid duplicate edits.", unknown.Detail);
        Assert.False(session.HasPendingCommit);
        Assert.Equal(original, session.Revision);
        var fileQueries = transport.FileQueryCount;
        var blocked = await Assert.ThrowsAsync<InvalidOperationException>(() => session.ApplyAsync(append, original));
        Assert.Contains("Call SyncAsync", blocked.Message);
        Assert.Equal(fileQueries, transport.FileQueryCount);
        Assert.Equal(1, transport.SaveCount);

        var synced = await session.SyncAsync();
        Assert.NotEqual(original, synced);
        Assert.Single(session.ReadParagraphs(), paragraph => paragraph.Text == append.Text);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        var saved = await session.ApplyAsync(new WordAppendParagraph("Second paragraph"), synced);
        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.Equal(2, transport.SaveCount);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExcelRequiresExplicitSyncBeforeEditingAfterAnUnverifiedSave(bool trackChanges)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp: false);
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreateExcelWorkbook());
        var transport = new FailFirstSaveVerification(host.Transport);
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var workbook = new ExcelWorkbookSession(document, new() { TrackSyncChanges = trackChanges });
        var summary = workbook.GetWorkbookSummary();
        var sheetId = Assert.Single(summary.Sheets).SheetId;
        var value = ExcelCellValue.Number(42);
        Task<ExcelWriteResult> EditAsync() => workbook.SetCellsAsync(sheetId, [new("A1", value)], summary.Revision);

        var unknown = await EditAsync();

        Assert.Equal(ExcelWriteStatus.AcknowledgedButUnverified, unknown.Status);
        Assert.Contains("Full readback could not verify the save", unknown.Detail);
        Assert.False(workbook.HasPendingCommit);
        var fileQueries = transport.FileQueryCount;
        var blocked = await Assert.ThrowsAsync<InvalidOperationException>(EditAsync);
        Assert.Contains("Call SyncAsync", blocked.Message);
        Assert.Equal(fileQueries, transport.FileQueryCount);
        Assert.Equal(1, transport.SaveCount);

        string synced;
        if (trackChanges)
        {
            var result = await workbook.SyncWithChangesAsync(maxChanges: 1);
            Assert.Equal(value, Assert.Single(result.Changes).After);
            synced = result.Revision;
        }
        else
        {
            synced = await workbook.SyncAsync();
        }
        Assert.NotEqual(summary.Revision, synced);
        Assert.Equal(value, Assert.Single(workbook.ReadRange(sheetId, "A1")).Value);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        var saved = await workbook.SetCellsAsync(sheetId, [new("B1", ExcelCellValue.Number(43))], synced);
        Assert.Equal(ExcelWriteStatus.Success, saved.Status);
        Assert.Equal(2, transport.SaveCount);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PowerPointReplaysTheSamePendingProposalWithoutAddingAnotherSlide(bool overHttp)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp,
            documentPath: "/shared/revisions.pptx");
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        var transport = new InterceptSaves(host.Transport, async (attempt, send) =>
        {
            var response = await send();
            if (attempt <= 2)
                throw new HttpRequestException("The save response was lost.");
            return response;
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var original = session.Revision;
        var template = Assert.Single(session.ListSlides()).Id;

        var unknown = await session.ApplyAsync(new PowerPointAddSlide(template), original);

        Assert.Equal(OfficeWriteStatus.OutcomeUnknown, unknown.Status);
        Assert.True(session.HasPendingCommit);
        Assert.Equal(original, session.Revision);
        Assert.Single(session.ListSlides());
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.SyncAsync());
        await Assert.ThrowsAsync<InvalidOperationException>(() => session.ApplyAsync(new PowerPointAddSlide(), original));

        var saved = await session.RetryPendingCommitAsync();

        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.False(session.HasPendingCommit);
        Assert.Equal(3, transport.Proposals.Count);
        Assert.All(transport.Proposals, proposal =>
        {
            Assert.Equal(transport.Proposals[0].CorrelationId, proposal.CorrelationId);
            Assert.Equal(transport.Proposals[0].Payload, proposal.Payload);
        });
        Assert.Equal(saved.Revision, await session.SyncAsync());
        var slideId = Assert.IsType<uint>(saved.AddedSlideId);
        Assert.NotEqual(template, slideId);
        Assert.Equal(slideId, session.ReadSlide(slideId).Id);
        var change = Assert.Single(session.ComputeDiff(original, saved.Revision));
        Assert.Equal(slideId, change.SlideId);
        Assert.Null(change.Before);
        Assert.Equal(slideId, change.After?.Id);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task PowerPointDoesNotRebaseAnAmbiguousProposalSupersededByAPeer()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp: false,
            documentPath: "/shared/superseded.pptx");
        var head = await host.CreateAsync(OfficeDocumentTemplates.CreatePowerPointPresentation());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new PowerPointPresentationSession(peerDocument);
        var transport = new InterceptSaves(host.Transport, async (attempt, send) =>
        {
            var response = await send();
            if (attempt <= 2)
                throw new HttpRequestException("The save response was lost.");
            return response;
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document);
        var original = session.Revision;

        Assert.Equal(OfficeWriteStatus.OutcomeUnknown, (await session.ApplyAsync(new PowerPointAddSlide(), original)).Status);
        Assert.True(session.HasPendingCommit);
        var peerSave = await peer.ApplyAsync(new PowerPointAddSlide(), await peer.SyncAsync());
        Assert.Equal(OfficeWriteStatus.Success, peerSave.Status);

        var replay = await session.RetryPendingCommitAsync();

        Assert.Equal(OfficeWriteStatus.OutcomeUnknown, replay.Status);
        Assert.Contains("The retry conflicted with the current revision.", replay.Detail);
        Assert.Contains("No proposal is pending. Sync and inspect", replay.Detail);
        Assert.False(session.HasPendingCommit);
        Assert.Equal(3, transport.Proposals.Count);
        Assert.Equal(peerSave.Revision, await session.SyncAsync());
        Assert.Equal(3, session.ListSlides().Count);
        Assert.Equal(head.ContentVersion + 2, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task ConfirmedCoherencyConflictsStopAtTheRetryLimit()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp: false,
            documentPath: "/shared/retry-limit.docx");
        var head = await host.CreateAsync(WordDocumentTests.CreateBlankParagraphWithId());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new WordDocumentSession(peerDocument);
        var transport = new InterceptSaves(host.Transport, async (attempt, send) =>
        {
            var result = await peer.ApplyAsync(new WordAppendParagraph($"Peer paragraph {attempt}"), peer.Revision);
            Assert.Equal(OfficeWriteStatus.Success, result.Status);
            return await send();
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var original = session.Revision;
        var paragraph = Assert.Single(session.ReadParagraphs());

        var exhausted = await session.ApplyAsync(new WordReplaceParagraph(paragraph.Reference, "Owner paragraph"), original);

        Assert.Equal(OfficeWriteStatus.RetryExhausted, exhausted.Status);
        Assert.Equal(peer.Revision, exhausted.Revision);
        Assert.False(session.HasPendingCommit);
        Assert.Equal(4, transport.Proposals.Count);
        Assert.Equal(4, session.ComputeDiff(original, exhausted.Revision).Changes.Count);
        Assert.Equal(string.Empty, session.ReadParagraphs()[0].Text);
        Assert.Equal(head.ContentVersion + 4, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task SessionEvictsOldRevisionsAndReturnsAnUnavailableBase()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp: false,
            documentPath: "/shared/history.docx");
        await host.CreateAsync(OfficeDocumentTemplates.CreateWordDocument());
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new WordDocumentSession(document);
        var original = session.Revision;
        for (var index = 0; index < 8; index++)
        {
            var result = await session.ApplyAsync(new WordAppendParagraph($"Paragraph {index}"), session.Revision);
            Assert.Equal(OfficeWriteStatus.Success, result.Status);
        }

        Assert.Throws<KeyNotFoundException>(() => session.ComputeDiff(original, session.Revision));
        var stale = await session.ApplyAsync(new WordAppendParagraph("Stale edit"), original);
        Assert.Equal(OfficeWriteStatus.BaseRevisionUnavailable, stale.Status);
        Assert.Equal(session.Revision, stale.Revision);
        Assert.Equal(9, session.GetSummary().ParagraphCount);
    }

    [Fact]
    public async Task SessionChecksThePackageAndByteLimitOnConstruction()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp: false,
            documentPath: "/shared/validation.docx");
        var package = OfficeDocumentTemplates.CreateWordDocument();
        await host.CreateAsync(package);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);

        Assert.Throws<InvalidDataException>(() => new PowerPointPresentationSession(document));
        Assert.Throws<InvalidDataException>(() => new WordDocumentSession(document, package.Length - 1));
        var session = new WordDocumentSession(document, package.Length);
        await Assert.ThrowsAsync<InvalidDataException>(() =>
            session.ApplyAsync(new WordAppendParagraph("Cannot retain the proposal"), session.Revision));
        Assert.False(session.HasPendingCommit);
        Assert.Single(session.ReadParagraphs());
    }

    private static async Task AssertPersistedContentUpdateAsync(CellBridgeDocumentSession document, uint expectedVersion)
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        await foreach (var message in document.ReadNotificationsAsync(timeout.Token))
        {
            using var notification = JsonDocument.Parse(message);
            var envelope = notification.RootElement;
            if (envelope.GetProperty("M").GetString() != "updateNotification")
                continue;
            var args = envelope.GetProperty("A");
            if (args[0].GetInt32() != 4)
                continue;
            using var payload = JsonDocument.Parse(args[1].GetString()!);
            if (payload.RootElement.GetProperty("ChangeToken").GetString() !=
                expectedVersion.ToString(System.Globalization.CultureInfo.InvariantCulture)) continue;
            Assert.NotEqual(Guid.Empty, Guid.Parse(payload.RootElement.GetProperty("Id").GetString()!));
            return;
        }
        Assert.Fail("The peer RTC connection closed before receiving the save notification.");
    }

    private sealed class FailFirstSaveVerification(ICellBridgeClientTransport inner) : ICellBridgeClientTransport
    {
        private bool _failNextFileQuery;

        public int FileQueryCount { get; private set; }
        public int SaveCount { get; private set; }

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
            CancellationToken cancellationToken = default)
        {
            var cell = request.Requests.SelectMany(file => file.SubRequests).SingleOrDefault(sub =>
                sub.Type == SubRequestType.Cell && Guid.Parse(sub.SubRequestDataAttributes["PartitionID"]) == Guid.Empty);
            if (cell is null)
                return await inner.ExecuteAsync(request, cancellationToken);

            var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(Assert.IsType<byte[]>(cell.SubRequestDataBinary)));
            var operation = Assert.Single(binary.SubRequests).Data;
            if (operation is QueryChangesSubRequestData)
            {
                FileQueryCount++;
                if (_failNextFileQuery)
                {
                    _failNextFileQuery = false;
                    throw new HttpRequestException("The verification query was interrupted.");
                }
            }

            var execution = await inner.ExecuteAsync(request, cancellationToken);
            if (operation is PutChangesSubRequestData && ++SaveCount == 1)
            {
                var outer = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
                var response = FsshttpbResponse.FromBytes(Assert.IsType<byte[]>(outer.SubResponseDataBase64));
                var save = Assert.IsType<PutChangesSubResponseData>(Assert.Single(response.SubResponses).Data);
                save.PutChangesResponse = null;
                outer.SubResponseDataBase64 = response.ToByteArray(FsshttpbSerializationProfile.SharePoint13_11);
                _failNextFileQuery = true;
            }
            return execution;
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }

    private sealed class InterceptSaves(ICellBridgeClientTransport inner,
        Func<int, Func<Task<CellStorageExecution>>, Task<CellStorageExecution>> intercept) : ICellBridgeClientTransport
    {
        public List<(Guid CorrelationId, byte[] Payload)> Proposals { get; } = [];

        public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            foreach (var subrequest in request.Requests.SelectMany(file => file.SubRequests))
            {
                if (subrequest.Type != SubRequestType.Cell || subrequest.SubRequestDataBinary is not { } bytes)
                    continue;
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(bytes));
                if (!binary.SubRequests.Any(item => item.Data is PutChangesSubRequestData))
                    continue;
                Assert.Equal(CellBridgeDocumentSession.ExcelSchemaLockId, subrequest.SubRequestDataAttributes["SchemaLockID"]);
                Proposals.Add((request.CorrelationId, bytes));
                return intercept(Proposals.Count, () => inner.ExecuteAsync(request, cancellationToken));
            }
            return inner.ExecuteAsync(request, cancellationToken);
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }
}
