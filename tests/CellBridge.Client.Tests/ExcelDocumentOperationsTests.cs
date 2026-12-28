using System.IO.Compression;
using System.IO.Packaging;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static CellBridge.Client.Excel.ExcelDocumentOperation;

namespace CellBridge.Client.Tests;

public sealed class ExcelDocumentOperationsTests
{
    private static readonly CellBridgeDocumentSessionOptions Writer = new()
    {
        Mode = CellBridgeDocumentSessionMode.LazyWriter,
        EnableRealTime = false,
    };

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WritesOneRevisionPerBatchAndPreservesWorkbookContent(bool overHttp)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(overHttp);
        var original = CreateWorkbook();
        var head = await host.CreateAsync(original);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        IExcelDocumentSession excel = new ExcelWorkbookSession(document);

        var list = await excel.ExecuteAsync(new(ListSheets));
        Assert.Equal(ExcelDocumentStatus.Success, list.Status);
        Assert.Null(list.CanEdit);
        Assert.Equal(["Sheet1", "Operations", "Preserved"], list.Sheets!.Select(sheet => sheet.Name));
        Assert.False(list.Date1904);
        var first = list.Sheets![0].SheetId;
        var second = list.Sheets![1].SheetId;

        var written = await excel.ExecuteAsync(new(SetCells, list.Version, Sheets:
        [
            new(first, [new("A1", ExcelCellValue.Number(42)), new("A2", ExcelCellValue.String("  note  "))]),
            new(second, [new("B1", ExcelCellValue.Boolean(true)), new("B2", ExcelCellValue.Formula("=Sheet1!A1+1"))]),
        ]));
        Assert.Equal(ExcelDocumentStatus.Success, written.Status);
        Assert.NotEqual(list.Version, written.Version);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        var firstCells = await excel.ExecuteAsync(new(ReadRange, written.Version, first, "A1:A2"));
        Assert.Equal(written.Version, firstCells.Version);
        Assert.Null(firstCells.CanEdit);
        Assert.Equal([ExcelCellValue.Number(42), ExcelCellValue.String("  note  ")], firstCells.Cells!.Select(cell => cell.Value));
        var secondCells = await excel.ExecuteAsync(new(ReadRange, written.Version, second, "B1:B2"));
        Assert.Equal([ExcelCellValue.Boolean(true), ExcelCellValue.Formula("Sheet1!A1+1")], secondCells.Cells!.Select(cell => cell.Value));
        Assert.False(secondCells.Cells![1].Calculated);

        var cleared = await excel.ExecuteAsync(new(ClearRange, written.Version, first, "A1"));
        Assert.Equal(ExcelDocumentStatus.Success, cleared.Status);
        var noChange = await excel.ExecuteAsync(new(ClearRange, cleared.Version, first, "A1"));
        Assert.Equal(cleared.Version, noChange.Version);

        var added = await excel.ExecuteAsync(new(AddSheet, cleared.Version, SheetName: "Archive"));
        Assert.Equal(ExcelDocumentStatus.Success, added.Status);
        Assert.Equal(head.ContentVersion + 3, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);

        await using var reopened = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl);
        var saved = reopened.GetSnapshot().Package;
        using var stream = new MemoryStream(saved, writable: false);
        using var xlsx = SpreadsheetDocument.Open(stream, false);
        var workbook = xlsx.WorkbookPart!;
        Assert.Equal(added.AddedSheetId, WorkbookSheet(workbook, "Archive").SheetId!.Value);
        Assert.Null(FindCell(workbook, "Sheet1", "A1"));
        Assert.Equal("  note  ", FindCell(workbook, "Sheet1", "A2")!.InlineString!.InnerText);
        Assert.Equal(0u, FindCell(workbook, "Sheet1", "D1")!.StyleIndex!.Value);
        Assert.Equal("5+4", FindCell(workbook, "Sheet1", "D1")!.CellFormula!.Text);
        Assert.Equal(CellValues.Boolean, FindCell(workbook, "Operations", "B1")!.DataType!.Value);
        Assert.Equal("1", FindCell(workbook, "Operations", "B1")!.CellValue!.Text);
        Assert.Equal("Sheet1!A1+1", FindCell(workbook, "Operations", "B2")!.CellFormula!.Text);
        Assert.Equal(SheetStateValues.Hidden, WorkbookSheet(workbook, "Preserved").State!.Value);
        Assert.Equal(ReadEntry(original, "xl/worksheets/sheet3.xml"), ReadEntry(saved, "xl/worksheets/sheet3.xml"));
        Assert.Equal(ReadEntry(original, "xl/styles.xml"), ReadEntry(saved, "xl/styles.xml"));
    }

    [Theory]
    [InlineData(CellBridgeDocumentSessionMode.Reader, false)]
    [InlineData(CellBridgeDocumentSessionMode.EagerWriter, true)]
    public async Task ReadAdvertisesProvenWriteAccess(CellBridgeDocumentSessionMode mode, bool canEdit)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        await host.CreateAsync(CreateWorkbook());
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl,
            new() { Mode = mode, EnableRealTime = false });
        var excel = new ExcelWorkbookSession(document);

        var list = await excel.ExecuteAsync(new(ListSheets));

        Assert.Equal(ExcelDocumentStatus.Success, list.Status);
        Assert.Equal(canEdit, list.CanEdit);
    }

    [Fact]
    public async Task RejectsWholeBatchWhenOneWorksheetCannotBeEdited()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var original = CreateWorkbook(protectedSheet: true);
        var head = await host.CreateAsync(original);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var excel = new ExcelWorkbookSession(document);
        var version = (await excel.ExecuteAsync(new(ListSheets))).Version;
        var batch = new ExcelDocumentCommand(SetCells, version, Sheets:
        [
            new(1, [new("A1", ExcelCellValue.Number(42))]),
            new(2, [new("B1", ExcelCellValue.Boolean(true))]),
        ]);

        var guarded = await excel.ExecuteAsync(batch);
        Assert.Equal(ExcelDocumentStatus.Unsupported, guarded.Status);
        var guardedRange = await excel.ExecuteAsync(new(ReadRange, version, 2, "B1"));
        Assert.False(guardedRange.CanEdit);
        var rejected = await excel.ExecuteAsync(batch with { Sheets = [batch.Sheets![0], new(2_000, batch.Sheets[1].Edits)] });
        Assert.Equal(ExcelDocumentStatus.NotFound, rejected.Status);
        var oversized = await excel.ExecuteAsync(new(ReadRange, version, 1, "A1:A2"), maxReadCells: 1);
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, oversized.Status);
        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
        Assert.Equal(original, document.GetSnapshot().Package);

        using var stream = new MemoryStream(original, writable: false);
        var native = ExcelDocumentPackage.Execute(stream, batch with { Version = "native-current" }, "native-current", canEdit: true);
        Assert.Equal(ExcelDocumentStatus.Unsupported, native.Result.Status);
        Assert.Null(native.UpdatedPackage);
    }

    [Fact]
    public async Task BlocksSignedWorkbookEditsThroughBothSharedEntryPoints()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var original = CreateWorkbook(signed: true);
        var head = await host.CreateAsync(original);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var excel = new ExcelWorkbookSession(document);
        var list = await excel.ExecuteAsync(new(ListSheets));
        Assert.False(list.CanEdit);
        Assert.Equal(ExcelDocumentStatus.Unsupported,
            (await excel.ExecuteAsync(new(AddSheet, list.Version, SheetName: "Archive"))).Status);

        using var stream = new MemoryStream(original, writable: false);
        var native = ExcelDocumentPackage.Execute(stream, new(AddSheet, "native-current", SheetName: "Archive"),
            "native-current", canEdit: true);
        Assert.Equal(ExcelDocumentStatus.Unsupported, native.Result.Status);
        Assert.Null(native.UpdatedPackage);
        Assert.Equal(head.ContentVersion, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public void StreamHandlerChecksVersionAndLimitsAcrossTheWholeBatch()
    {
        var workbook = CreateWorkbook();
        var batch = new ExcelDocumentCommand(SetCells, "native-base", Sheets:
            [new(1, [new("A1", ExcelCellValue.Number(42))]), new(2, [new("B1", ExcelCellValue.Boolean(true))])]);

        using var stream = new MemoryStream(workbook, writable: false);
        var stale = ExcelDocumentPackage.Execute(stream, batch, "native-newer", canEdit: true);
        Assert.Equal(ExcelDocumentStatus.Conflict, stale.Result.Status);
        Assert.Null(stale.UpdatedPackage);

        var oversized = ExcelDocumentPackage.Execute(stream, batch, "native-base", canEdit: true,
            new() { MaxCellsPerOperation = 1 });
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, oversized.Result.Status);
        Assert.Null(oversized.UpdatedPackage);

        stream.Position = 0;
        var current = ExcelDocumentPackage.Execute(stream, batch, "native-base", canEdit: true);
        Assert.Equal(ExcelDocumentStatus.Success, current.Result.Status);
        using var updated = current.UpdatedPackage;
        Assert.NotNull(updated);
        Assert.False(updated.CanWrite);
        using var reopened = SpreadsheetDocument.Open(updated, false);
        Assert.Equal("42", FindCell(reopened.WorkbookPart!, "Sheet1", "A1")!.CellValue!.Text);
        Assert.Equal(CellValues.Boolean, FindCell(reopened.WorkbookPart!, "Operations", "B1")!.DataType!.Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExactBatchConflictsWithoutRebasing(bool advanceDuringCommit)
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var head = await host.CreateAsync(CreateWorkbook());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new ExcelWorkbookSession(peerDocument);
        async Task AdvanceAsync()
        {
            var previous = await peer.ExecuteAsync(new(ListSheets));
            var change = await peer.ExecuteAsync(new(SetCells, previous.Version, Sheets:
                [new(1, [new("C1", ExcelCellValue.Number(11))])]));
            Assert.Equal(ExcelDocumentStatus.Success, change.Status);
        }

        var transport = new ObserveSaves(host.Transport, async (_, send) =>
        {
            if (advanceDuringCommit)
                await AdvanceAsync();
            return await send();
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var excel = new ExcelWorkbookSession(document);
        var previous = await excel.ExecuteAsync(new(ListSheets));
        var batch = new ExcelDocumentCommand(SetCells, previous.Version, Sheets:
            [new(1, [new("A1", ExcelCellValue.Number(42))]), new(2, [new("B1", ExcelCellValue.Boolean(true))])]);
        if (!advanceDuringCommit)
            await AdvanceAsync();

        Assert.Equal(ExcelDocumentStatus.Conflict, (await excel.ExecuteAsync(batch)).Status);
        Assert.Equal(advanceDuringCommit ? 1 : 0, transport.Proposals.Count);
        var first = await excel.ExecuteAsync(new(ReadRange, SheetId: 1, Range: "A1:C1"));
        Assert.Equal([ExcelCellValue.Blank, ExcelCellValue.Blank, ExcelCellValue.Number(11)], first.Cells!.Select(x => x.Value));
        var second = await excel.ExecuteAsync(new(ReadRange, SheetId: 2, Range: "B1"));
        Assert.Equal(ExcelCellValue.Blank, Assert.Single(second.Cells!).Value);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task LostResponseBlocksNewTypedOperationsAndRetainsIdenticalProposal()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var head = await host.CreateAsync(CreateWorkbook());
        var transport = new ObserveSaves(host.Transport, async (attempt, send) =>
        {
            var response = await send();
            return attempt <= 2 ? throw new HttpRequestException("Save response lost.") : response;
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var excel = new ExcelWorkbookSession(document);
        var original = await excel.ExecuteAsync(new(ListSheets));
        var add = new ExcelDocumentCommand(AddSheet, original.Version, SheetName: "Archive");

        Assert.Equal(ExcelDocumentStatus.OutcomeUnknown, (await excel.ExecuteAsync(add)).Status);
        Assert.True(excel.HasPendingCommit);
        Assert.Equal(ExcelDocumentStatus.OutcomeUnknown, (await excel.ExecuteAsync(add)).Status);
        Assert.Equal(ExcelDocumentStatus.OutcomeUnknown, (await excel.ExecuteAsync(add with { SheetName = "Other" })).Status);
        Assert.Equal(2, transport.Proposals.Count);

        var result = await excel.RetryPendingOperationAsync();
        Assert.Equal(ExcelDocumentStatus.Success, result.Status);
        Assert.Equal(4u, result.AddedSheetId);
        Assert.False(excel.HasPendingCommit);
        Assert.Equal(3, transport.Proposals.Count);
        Assert.All(transport.Proposals, proposal =>
        {
            Assert.Equal(transport.Proposals[0].RequestId, proposal.RequestId);
            Assert.Equal(transport.Proposals[0].Payload, proposal.Payload);
        });
        var current = await excel.ExecuteAsync(new(ListSheets));
        Assert.Equal(result.Version, current.Version);
        Assert.Equal("Archive", current.Sheets![^1].Name);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task UnverifiedAcknowledgementPreservesTheOutcomeUntilAReadSynchronizes()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var head = await host.CreateAsync(CreateWorkbook());
        var transport = new ObserveSaves(host.Transport, async (_, send) =>
        {
            var execution = await send();
            var response = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
            response.SubResponseDataAttributes["CoalesceHResult"] = "-2147467259";
            return execution;
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var excel = new ExcelWorkbookSession(document);
        var original = await excel.ExecuteAsync(new(ListSheets));
        var add = new ExcelDocumentCommand(AddSheet, original.Version, SheetName: "Archive");

        var result = await excel.ExecuteAsync(add);
        Assert.Equal(ExcelDocumentStatus.AcknowledgedButUnverified, result.Status);
        Assert.Contains("CoalesceHResult -2147467259", result.Message);
        Assert.Contains("Sync and inspect", result.Message);
        Assert.False(excel.HasPendingCommit);
        Assert.Equal(result, await excel.RetryPendingOperationAsync());
        Assert.Equal(result, await excel.ExecuteAsync(add with { SheetName = "Other" }));
        await Assert.ThrowsAsync<InvalidOperationException>(() => excel.AddSheetAsync("Other"));
        await Assert.ThrowsAsync<InvalidOperationException>(() => excel.RetryPendingCommitAsync());
        Assert.Single(transport.Proposals);

        var list = await excel.ExecuteAsync(new(ListSheets));
        Assert.Equal(ExcelDocumentStatus.Success, list.Status);
        Assert.Equal("Archive", list.Sheets![^1].Name);
        Assert.NotEqual(original.Version, list.Version);
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, (await excel.RetryPendingOperationAsync()).Status);
        Assert.Equal(ExcelDocumentStatus.Conflict, (await excel.ExecuteAsync(add)).Status);
        Assert.Single(transport.Proposals);
        Assert.Equal(head.ContentVersion + 1, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    [Fact]
    public async Task ConfirmedContentMismatchRequiresSyncAndDoesNotRebase()
    {
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        var head = await host.CreateAsync(CreateWorkbook());
        await host.SetPeerAccessAsync(head.ResourceId, DocumentAccess.Read | DocumentAccess.Write);
        await using var peerDocument = await CellBridgeDocumentSession.OpenAsync(host.PeerTransport, host.DocumentUrl, Writer);
        var peer = new ExcelWorkbookSession(peerDocument);
        var transport = new ObserveSaves(host.Transport, async (attempt, send) =>
        {
            var execution = await send();
            if (attempt == 1)
            {
                var response = Assert.Single(Assert.Single(execution.Response.Responses).SubResponses);
                var binary = Assert.IsType<FsshttpbResponse>(response.BinaryResponse);
                Assert.IsType<PutChangesSubResponseData>(Assert.Single(binary.SubResponses).Data).PutChangesResponse = null;

                var latest = await peer.SyncAsync();
                var competingWrite = await peer.SetCellsAsync(1, [new("A1", ExcelCellValue.Number(99))], latest);
                Assert.Equal(ExcelWriteStatus.Success, competingWrite.Status);
            }
            return execution;
        });
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var excel = new ExcelWorkbookSession(document, new() { TrackSyncChanges = true });
        var before = await excel.ExecuteAsync(new(ListSheets));
        var revision = excel.Revision;

        var result = await excel.SetCellsAsync(1, [new("A1", ExcelCellValue.Number(42))], revision);

        Assert.Equal(ExcelWriteStatus.ContentMismatch, result.Status);
        Assert.Equal(revision, result.Revision);
        Assert.Contains("Sync and inspect", result.Detail);
        Assert.False(excel.HasPendingCommit);
        await Assert.ThrowsAsync<InvalidOperationException>(() => excel.RetryPendingCommitAsync());
        var blocked = await excel.RetryPendingOperationAsync();
        Assert.Equal(ExcelDocumentStatus.ContentMismatch, blocked.Status);
        Assert.Equal(result.Detail, blocked.Message);
        Assert.Equal(blocked, await excel.ExecuteAsync(new(AddSheet, before.Version, SheetName: "Archive")));
        Assert.Single(transport.Proposals);

        var synced = await excel.SyncWithChangesAsync(10);
        var change = Assert.Single(synced.Changes);
        Assert.Equal("A1", change.Address);
        Assert.Equal(ExcelCellValue.Blank, change.Before);
        Assert.Equal(ExcelCellValue.Number(99), change.After);
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, (await excel.RetryPendingOperationAsync()).Status);
        Assert.Single(transport.Proposals);
        Assert.Equal(head.ContentVersion + 2, (await host.ReadControlAsync(head.ResourceId)).Head.ContentVersion);
    }

    private static byte[] CreateWorkbook(bool protectedSheet = false, bool signed = false)
    {
        var template = OfficeDocumentTemplates.CreateExcelWorkbook();
        var twoSheets = ExcelWorkbook.AddSheet(template, "Operations").Package;
        var threeSheets = ExcelWorkbook.AddSheet(twoSheets, "Preserved").Package;
        using var stream = new MemoryStream();
        stream.Write(threeSheets);
        stream.Position = 0;
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var workbook = document.WorkbookPart!;
            WorksheetFor(workbook, "Sheet1").GetFirstChild<SheetData>()!.Append(new Row(
                new Cell(new CellFormula("5+4"), new CellValue("9")) { CellReference = "D1", StyleIndex = 0 }) { RowIndex = 1 });
            WorkbookSheet(workbook, "Preserved").State = SheetStateValues.Hidden;
            if (protectedSheet)
                WorksheetFor(workbook, "Operations").Append(new SheetProtection { Sheet = true });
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

    private static Cell? FindCell(WorkbookPart workbook, string name, string address) =>
        WorksheetFor(workbook, name).Descendants<Cell>().SingleOrDefault(cell => cell.CellReference == address);

    private static Worksheet WorksheetFor(WorkbookPart workbook, string name)
    {
        var sheet = WorkbookSheet(workbook, name);
        return Assert.IsType<Worksheet>(((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet);
    }

    private static Sheet WorkbookSheet(WorkbookPart workbook, string name) =>
        Assert.IsType<Sheets>(Assert.IsType<Workbook>(workbook.Workbook).Sheets).Elements<Sheet>().Single(x => x.Name == name);

    private static byte[] ReadEntry(byte[] bytes, string path)
    {
        using var archive = new ZipArchive(new MemoryStream(bytes, writable: false));
        using var entry = archive.GetEntry(path)!.Open();
        using var output = new MemoryStream();
        entry.CopyTo(output);
        return output.ToArray();
    }

    private sealed class ObserveSaves(ICellBridgeClientTransport inner,
        Func<int, Func<Task<CellStorageExecution>>, Task<CellStorageExecution>> intercept) : ICellBridgeClientTransport
    {
        public bool SupportsConditionalReview => inner.SupportsConditionalReview;
        public List<(Guid RequestId, byte[] Payload)> Proposals { get; } = [];

        public Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request, CancellationToken cancellationToken = default)
        {
            foreach (var subrequest in request.Requests.SelectMany(file => file.SubRequests))
            {
                if (subrequest.Type != SubRequestType.Cell || subrequest.SubRequestDataBinary is not { } payload)
                    continue;
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(payload));
                if (!binary.SubRequests.Any(item => item.Data is PutChangesSubRequestData))
                    continue;

                Proposals.Add((request.CorrelationId, payload));
                return intercept(Proposals.Count, () => inner.ExecuteAsync(request, cancellationToken));
            }
            return inner.ExecuteAsync(request, cancellationToken);
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }
}
