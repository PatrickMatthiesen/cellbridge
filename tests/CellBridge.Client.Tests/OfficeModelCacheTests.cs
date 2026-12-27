using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Client.Word;
using CellBridge.FssHttp;
using CellBridge.FssHttpB;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace CellBridge.Client.Tests;

public sealed class OfficeModelCacheTests
{
    private static readonly CellBridgeDocumentSessionOptions Writer = new()
    {
        Mode = CellBridgeDocumentSessionMode.LazyWriter,
    };

    [Fact]
    public async Task WordReadsCompressedTextWithoutRetainingAnOversizedTree()
    {
        var text = new string('w', 256 * 1024);
        var word = WordDocument.Open(WordDocumentTests.CreateBlankParagraphWithId());
        word.ApplyEdits([new WordAppendParagraph(text)]);
        var bytes = word.ToArray();
        Assert.True(bytes.Length < text.Length / 8);
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: "/shared/cache.docx");
        await host.CreateAsync(bytes);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);

        var limited = new WordDocumentSession(document, bytes.Length + 64 * 1024);
        Assert.Equal(text, limited.ReadParagraphs()[1].Text);
        Assert.NotSame(limited.GetSummary(), limited.GetSummary());

        var session = new WordDocumentSession(document);
        var summary = session.GetSummary();
        Assert.Same(summary, session.GetSummary());
        var revision = session.Revision;
        var saved = await limited.ApplyAsync(new WordAppendParagraph("Added"), revision);
        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.Single(limited.ComputeDiff(revision, saved.Revision).Changes);
        Assert.Same(summary, session.GetSummary());
        Assert.Equal(saved.Revision, await session.SyncAsync());
        Assert.Equal(summary.ParagraphCount + 1, session.GetSummary().ParagraphCount);
        Assert.Same(session.GetSummary(), session.GetSummary());
    }

    [Fact]
    public async Task WordCachesTheTreeEvenWhenTrackedChangesDoNotFit()
    {
        var text = new string('t', 16 * 1024);
        using var stream = new MemoryStream();
        using (var word = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var inserted = new InsertedRun(new Run(new Text(text))) { Id = "7", Author = "Author" };
            word.AddMainDocumentPart().Document = new(new Body(new Paragraph(inserted)));
        }
        var bytes = stream.ToArray();
        using var package = new WordPackage(new(bytes));
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: "/shared/cache.docx");
        await host.CreateAsync(bytes);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var limited = new WordDocumentSession(document, bytes.Length + package.TreeCacheBytes + 8192);
        var summary = limited.GetSummary();
        var change = Assert.Single(limited.ListTrackedChanges());
        Assert.Equal(text, change.Text);
        Assert.NotSame(change, Assert.Single(limited.ListTrackedChanges()));
        Assert.Same(summary, limited.GetSummary());

        var session = new WordDocumentSession(document);
        var first = session.ListTrackedChanges();
        var second = session.ListTrackedChanges();
        Assert.NotSame(first, second);
        Assert.Same(Assert.Single(first), Assert.Single(second));
    }

    [Fact]
    public async Task PowerPointLimitsBothSingleSlideAndListCachesAndReusesSmallRevisions()
    {
        var deck = PowerPointPresentation.Open(OfficeDocumentTemplates.CreatePowerPointPresentation());
        var text = new string('p', 256 * 1024);
        deck.SetSlideNotes(256, text);
        var bytes = deck.ToArray();
        Assert.True(bytes.Length < text.Length / 8);
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: "/shared/cache.pptx");
        await host.CreateAsync(bytes);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);

        var session = new PowerPointPresentationSession(document, bytes.Length + 64 * 1024);
        var slide = session.ReadSlide(256);
        Assert.Equal(text, slide.Notes);
        Assert.NotSame(slide, session.ReadSlide(256));
        var slides = session.ListSlides();
        Assert.Equal(text, Assert.Single(slides).Notes);
        Assert.NotSame(slides, session.ListSlides());

        var saved = await session.ApplyAsync(new PowerPointSetSlideNotes(256, "Short"), session.Revision);
        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        var small = session.ReadSlide(256);
        Assert.Equal("Short", small.Notes);
        Assert.Same(small, session.ReadSlide(256));
        var list = session.ListSlides();
        Assert.Same(list, session.ListSlides());
        Assert.Same(Assert.Single(list), session.ReadSlide(256));
        Assert.Equal(text, slide.Notes);
    }

    [Fact]
    public async Task PendingProposalAndHistoryTakePriorityOverCachedSlides()
    {
        var bytes = OfficeDocumentTemplates.CreatePowerPointPresentation();
        var updated = PowerPointPresentation.Open(bytes);
        updated.SetSlideNotes(256, "Saved");
        var budget = bytes.Length + updated.ToArray().Length;
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false, documentPath: "/shared/retry.pptx");
        await host.CreateAsync(bytes);
        var transport = new LoseSaveResponses(host.Transport);
        await using var document = await CellBridgeDocumentSession.OpenAsync(transport, host.DocumentUrl, Writer);
        var session = new PowerPointPresentationSession(document, budget);
        var original = session.Revision;
        var initial = session.ListSlides();
        Assert.Same(initial, session.ListSlides());

        var pending = await session.ApplyAsync(new PowerPointSetSlideNotes(256, "Saved"), original);
        Assert.Equal(OfficeWriteStatus.OutcomeUnknown, pending.Status);
        Assert.True(session.HasPendingCommit);
        Assert.NotSame(initial, session.ListSlides());
        Assert.NotSame(session.ListSlides(), session.ListSlides());
        var saved = await session.RetryPendingCommitAsync();
        Assert.Equal(OfficeWriteStatus.Success, saved.Status);
        Assert.False(session.HasPendingCommit);
        Assert.Equal("Saved", Assert.Single(session.ComputeDiff(original, saved.Revision)).After?.Notes);
        Assert.NotSame(session.ListSlides(), session.ListSlides());
    }

    [Fact]
    public async Task ExcelKeepsSmallRangesAndSkipsTextAboveTheReadCacheAllowance()
    {
        var bytes = OfficeDocumentTemplates.CreateExcelWorkbook();
        var value = ExcelCellValue.String(new string('e', 30_000));
        var workbook = ExcelWorkbook.MergeCells(bytes, bytes, 1, [new("A1", value), new("A2", value)]).Package!;
        await using var host = await DocumentSessionScenarioTests.ScenarioHost.StartAsync(false);
        await host.CreateAsync(workbook);
        await using var document = await CellBridgeDocumentSession.OpenAsync(host.Transport, host.DocumentUrl, Writer);
        var session = new ExcelWorkbookSession(document, new() { MaxSessionBytes = 1024 * 1024 });
        var small = Assert.Single(session.ReadRange(1, "B1"));
        Assert.Same(small, Assert.Single(session.ReadRange(1, "B1")));
        var range = session.ReadRange(1, "A1:A2");
        Assert.All(range, cell => Assert.Equal(value, cell.Value));
        Assert.NotSame(range[0], session.ReadRange(1, "A1:A2")[0]);
        Assert.Same(small, Assert.Single(session.ReadRange(1, "B1")));
    }

    private sealed class LoseSaveResponses(ICellBridgeClientTransport inner) : ICellBridgeClientTransport
    {
        private int _saves;

        public async Task<CellStorageExecution> ExecuteAsync(CellStorageRequest request,
            CancellationToken cancellationToken = default)
        {
            var response = await inner.ExecuteAsync(request, cancellationToken);
            foreach (var subrequest in request.Requests.SelectMany(file => file.SubRequests))
            {
                if (subrequest.Type != SubRequestType.Cell || subrequest.SubRequestDataBinary is not { } bytes)
                    continue;
                var binary = FsshttpbCellRequest.Deserialize(new BinaryReaderEx(bytes));
                if (binary.SubRequests.Any(item => item.Data is PutChangesSubRequestData) && ++_saves <= 2)
                    throw new HttpRequestException("The save response was lost.");
            }
            return response;
        }

        public Task<ICellBridgeRealTimeChannel?> TryConnectRealTimeAsync(RealTimeConnectionTarget target,
            CancellationToken cancellationToken = default) => inner.TryConnectRealTimeAsync(target, cancellationToken);
    }
}
