using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Playwright;
using Header = DocumentFormat.OpenXml.Wordprocessing.Header;
using Inline = DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string SingleColumnEdit = "Single column edit";
    private const string TwoColumnEdit = "Two column edit";
    private const string PaginationAnchor = "Tail bookmark";
    private const string PaginationText = " Words added by the pagination test.";

    internal static byte[] CreateWordPagination()
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var cover = main.AddNewPart<HeaderPart>();
            cover.Header = new Header(new Paragraph(new Run(new Text("Cover header"))));
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new Header(new Paragraph(new Run(new Text("Running header"))));
            var footer = main.AddNewPart<FooterPart>();
            footer.Footer = new Footer(new Paragraph(
                new Run(new Text("Page ") { Space = SpaceProcessingModeValues.Preserve }),
                new SimpleField(new Run(new Text("1"))) { Instruction = " PAGE " },
                new Run(new Text(" of ") { Space = SpaceProcessingModeValues.Preserve }),
                new SimpleField(new Run(new Text("1"))) { Instruction = " NUMPAGES " }));
            var image = main.AddImagePart(ImagePartType.Png);
            using (var png = new MemoryStream(Convert.FromBase64String(WordPicturePng)))
                image.FeedData(png);
            var picture = new Paragraph(new Run(new Drawing(new Inline
            {
                InnerXml = $$"""
                    <wp:extent xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" cx="1219200" cy="914400"/>
                    <wp:docPr xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" id="1" name="Bands" descr="Pagination picture"/>
                    <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                                <pic:nvPicPr><pic:cNvPr id="0" name="Bands"/><pic:cNvPicPr/></pic:nvPicPr>
                                <pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{{main.GetIdOfPart(image)}}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
                            </pic:pic>
                        </a:graphicData>
                    </a:graphic>
                    """,
            })));
            var table = new Table(new TableProperties(new TableWidth { Width = "5000", Type = TableWidthUnitValues.Dxa }),
                new TableGrid(new GridColumn { Width = "5000" }));
            for (var index = 0; index < 30; index++)
            {
                var row = new TableRow(new TableCell(new Paragraph(new Run(new Text($"Table row {index}")))));
                if (index == 0)
                    row.PrependChild(new TableRowProperties(new TableHeader()));
                table.Append(row);
            }
            main.Document = new Document(new Body(
                new Paragraph(new Run(new Text("Prefix paragraph"))), table,
                BreakBefore(SingleColumnEdit), new Paragraph(new Run(new Text("Single column tail"))),
                BreakBefore(TwoColumnEdit), picture,
                new Paragraph(new BookmarkStart { Name = "TailBookmark", Id = "0" },
                    new Run(new Text(PaginationAnchor)), new BookmarkEnd { Id = "0" }),
                new SectionProperties(
                    new HeaderReference { Id = main.GetIdOfPart(cover), Type = HeaderFooterValues.First },
                    new HeaderReference { Id = main.GetIdOfPart(header), Type = HeaderFooterValues.Default },
                    new FooterReference { Id = main.GetIdOfPart(footer), Type = HeaderFooterValues.Default },
                    new PageSize { Width = 10800, Height = 7200 },
                    new PageMargin { Top = 720, Bottom = 720, Left = 720, Right = 720, Header = 300, Footer = 300, Gutter = 0 },
                    new Columns { ColumnCount = 1, Space = "720" }, new TitlePage())));
        }
        return stream.ToArray();

        static Paragraph BreakBefore(string text) => new(new ParagraphProperties(new PageBreakBefore()), new Run(new Text(text)));
    }

    internal static async Task WordPaginationAsync(IPage page)
    {
        var editor = page.GetByRole(AriaRole.Textbox, new() { Name = "Document text", Exact = true });
        var frames = page.Locator(".word-page-frame");
        await Expect(editor.Locator(".word-repeated-header").First).ToBeVisibleAsync();
        await Expect(editor.Locator("[id^='word-bookmark-']")).ToHaveTextAsync(PaginationAnchor);
        await editor.Locator("img").EvaluateAsync("async img => { await img.decode(); await document.fonts.ready; }");
        await CheckEditAsync(SingleColumnEdit);

        await OpenTabAsync(page, "Layout");
        await page.Locator("#word-edit-columns").ClickAsync();
        await page.Locator("#word-page-columns").SelectOptionAsync("2");
        await SaveAsync(page, () => page.Locator("#object-apply").ClickAsync());
        await Expect(editor).ToHaveCSSAsync("column-count", "2");
        await Expect(editor.Locator(".word-repeated-header")).ToHaveCountAsync(0);
        await CheckEditAsync(TwoColumnEdit);

        async Task CheckEditAsync(string label)
        {
            var target = editor.GetByText(label, new() { Exact = true });
            await target.ClickAsync();
            await page.Keyboard.PressAsync("End");
            await ForceFullLayoutAsync();
            var before = await frames.CountAsync();
            await SaveAsync(page, async () =>
            {
                await target.EvaluateAsync("""
                    target => {
                        const root = target.parentElement;
                        const read = Element.prototype.getBoundingClientRect;
                        const otherReads = [];
                        Element.prototype.getBoundingClientRect = function () {
                            if (this !== target && (this.parentElement === root || this.tagName === 'TR') &&
                                this.closest('.word-measuring .ProseMirror')) otherReads.push(this.textContent.slice(0, 40));
                            return read.call(this);
                        };
                        window.finishPaginationProbe = () => {
                            Element.prototype.getBoundingClientRect = read;
                            delete window.finishPaginationProbe;
                            return otherReads;
                        };
                    }
                    """);
                await page.Keyboard.InsertTextAsync(string.Concat(Enumerable.Repeat(PaginationText, 85)));
                await WaitForPaginationAsync();
                var otherReads = await page.EvaluateAsync<string[]>("() => window.finishPaginationProbe()");
                if (otherReads.Length != 0)
                    throw new InvalidDataException($"Pagination reread unchanged natural bounds: {string.Join(", ", otherReads)}");

                var count = await frames.CountAsync();
                if (count <= before)
                    throw new InvalidDataException("The long body edit should add a page.");
                await Expect(frames.First.Locator(".word-header")).ToHaveTextAsync("Cover header");
                await Expect(frames.Last.Locator(".word-header")).ToHaveTextAsync("Running header");
                await Expect(frames.Last.Locator(".word-footer")).ToHaveTextAsync($"Page {count} of {count}");
                await Expect(page.Locator("#browser-page-count")).ToHaveTextAsync(count.ToString());
                var incremental = await SnapshotAsync();
                await ForceFullLayoutAsync();
                var full = await SnapshotAsync();
                if (full != incremental)
                    throw new InvalidDataException($"Incremental pagination differed from full layout.\nIncremental {incremental}\nFull {full}");
                await page.Keyboard.PressAsync("ControlOrMeta+s");
            });
        }

        async Task ForceFullLayoutAsync()
        {
            await page.EvaluateAsync("() => window.dispatchEvent(new Event('resize'))");
            await WaitForPaginationAsync();
        }

        Task WaitForPaginationAsync() => page.EvaluateAsync("() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))");

        Task<string> SnapshotAsync() => editor.EvaluateAsync<string>("""
            root => {
                const paper = root.parentElement;
                const origin = root.getBoundingClientRect();
                const bounds = node => [...node.getClientRects()].map(rect =>
                    [rect.x - origin.x, rect.y - origin.y, rect.width, rect.height].map(value => Math.round(value * 8)));
                const selection = root.ownerDocument.getSelection();
                return JSON.stringify({
                    blocks: [...root.children].map(node => [node.className, node.id, bounds(node)]),
                    rows: [...root.querySelectorAll('tr, img')].map(node => [node.className, bounds(node)]),
                    frames: [...paper.querySelectorAll('.word-page-frame')].map(node => [node.textContent, bounds(node)]),
                    caret: [selection.focusNode?.textContent.slice(-40), selection.focusOffset],
                });
            }
            """);
    }

    internal static void CheckWordPagination(WordprocessingDocument document)
    {
        var body = document.MainDocumentPart!.Document!.Body!;
        foreach (var label in new[] { SingleColumnEdit, TwoColumnEdit })
        {
            if (!body.Elements<Paragraph>().Any(p => p.InnerText == label + string.Concat(Enumerable.Repeat(PaginationText, 85))))
                throw new InvalidDataException($"The pagination fixture did not retain the edit to '{label}'.");
        }
        if (body.Elements<SectionProperties>().Single().GetFirstChild<Columns>()?.ColumnCount?.Value != 2)
            throw new InvalidDataException("The pagination fixture did not retain the column setting.");
    }
}
