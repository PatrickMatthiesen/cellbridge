using DocumentFormat.OpenXml.Packaging;
using Microsoft.Playwright;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private const string SlidesShapeText = "Launch plan";
    private const string SlidesCellText = "Ready for review";
    private const float SlidesMoveX = 0.45f;
    private const float SlidesMoveY = 0.30f;
    private const float SlidesResizeX = 0.08f;
    private const float SlidesResizeY = 0.10f;

    internal static async Task SlidesAsync(IPage page)
    {
        var canvas = page.Locator("#canvas");
        var slides = page.Locator("#thumbnails > button");
        var slideActions = page.GetByRole(AriaRole.Combobox, new() { Name = "Slide actions", Exact = true });
        var shape = canvas.Locator(".shape[aria-label^='Shape ']");
        var shapeText = shape.GetByRole(AriaRole.Textbox);
        var table = canvas.GetByRole(AriaRole.Table, new() { Name = "Slide table", Exact = true });
        var cell = table.Locator("td[data-row='1'][data-column='2']");

        await Expect(slides).ToHaveCountAsync(1);
        await page.Locator("#insert-shape").ClickAsync();
        await page.Locator("#shape-type").SelectOptionAsync("rect");
        await page.Locator("#shape-text").FillAsync(SlidesShapeText);
        await SaveAsync(page, () => page.Locator("#shape-dialog button[value='apply']").ClickAsync());

        await SaveAsync(page, () => slideActions.SelectOptionAsync("slideDuplicate"));
        await Expect(slides).ToHaveCountAsync(2);
        await page.GetByRole(AriaRole.Button, new() { Name = "Slide 2", Exact = true }).ClickAsync();
        await Expect(shapeText).ToHaveValueAsync(SlidesShapeText);

        await shapeText.ClickAsync();
        await DragAsync("Move selected object", SlidesMoveX, SlidesMoveY);
        await DragAsync("Resize bottom right", SlidesResizeX, SlidesResizeY);

        await page.Locator("#insert-table").ClickAsync();
        await page.Locator("#table-rows").FillAsync("2");
        await page.Locator("#table-columns").FillAsync("3");
        await SaveAsync(page, () => page.Locator("#table-dialog button[value='apply']").ClickAsync());
        await Expect(table.GetByRole(AriaRole.Cell)).ToHaveCountAsync(6);
        await cell.ClickAsync();
        await page.GetByRole(AriaRole.Button, new() { Name = "Edit cell", Exact = true }).ClickAsync();
        await page.Locator("#cell-text").FillAsync(SlidesCellText);
        await SaveAsync(page, () => page.Locator("#cell-dialog button[value='apply']").ClickAsync());
        await Expect(cell).ToHaveTextAsync(SlidesCellText);

        await SaveAsync(page, () => slideActions.SelectOptionAsync("earlier"));
        await ReloadAsync(page);
        await Expect(slides).ToHaveCountAsync(2);
        await page.GetByRole(AriaRole.Button, new() { Name = "Slide 2", Exact = true }).ClickAsync();
        await Expect(table).ToHaveCountAsync(0);
        await Expect(shapeText).ToHaveValueAsync(SlidesShapeText);
        await page.GetByRole(AriaRole.Button, new() { Name = "Slide 1", Exact = true }).ClickAsync();
        await Expect(shapeText).ToHaveValueAsync(SlidesShapeText);
        await Expect(cell).ToHaveTextAsync(SlidesCellText);
        foreach (var width in new[] { 390, 1440 })
        {
            await page.SetViewportSizeAsync(width, width == 390 ? 844 : 1000);
            await Expect(cell).ToBeInViewportAsync();
            if (await cell.Locator("div").EvaluateAsync<bool>("el => el.scrollHeight > el.clientHeight + 1 || el.scrollWidth > el.clientWidth + 1"))
                throw new InvalidOperationException($"PowerPoint table text is clipped at {width}px.");
        }

        async Task DragAsync(string label, float deltaX, float deltaY)
        {
            var handle = canvas.GetByRole(AriaRole.Button, new() { Name = label, Exact = true });
            await Expect(handle).ToBeEnabledAsync();
            var handleBox = await handle.BoundingBoxAsync()
                ?? throw new InvalidOperationException($"The slide object handle '{label}' is missing.");
            var canvasBox = await canvas.BoundingBoxAsync()
                ?? throw new InvalidOperationException("The slide canvas is missing.");
            var x = handleBox.X + handleBox.Width / 2;
            var y = handleBox.Y + handleBox.Height / 2;

            await SaveAsync(page, async () =>
            {
                await page.Mouse.MoveAsync(x, y);
                await page.Mouse.DownAsync();
                await page.Mouse.MoveAsync(x + canvasBox.Width * deltaX, y + canvasBox.Height * deltaY, new() { Steps = 8 });
                await page.Mouse.UpAsync();
            });
        }
    }

    internal static void CheckSlides(PresentationDocument document)
    {
        var part = document.PresentationPart
            ?? throw new InvalidOperationException("The download has no presentation part.");
        var presentation = part.Presentation
            ?? throw new InvalidOperationException("The presentation part has no presentation element.");
        var size = presentation.SlideSize
            ?? throw new InvalidOperationException("The presentation has no slide size.");
        var slideIds = presentation.SlideIdList?.Elements<P.SlideId>().ToArray();
        if (slideIds is not { Length: 2 } || slideIds[0].Id?.Value == slideIds[1].Id?.Value)
            throw new InvalidOperationException("The presentation should contain two distinct slide IDs after duplication.");

        var trees = slideIds.Select(id =>
        {
            var relationship = id.RelationshipId?.Value
                ?? throw new InvalidOperationException("A slide ID has no relationship to its slide part.");
            var slide = (SlidePart)part.GetPartById(relationship);
            return slide.Slide?.CommonSlideData?.ShapeTree
                ?? throw new InvalidOperationException("A slide has no shape tree.");
        }).ToArray();

        var edited = RectangleBounds(trees[0]);
        var original = RectangleBounds(trees[1]);
        CheckDelta("horizontal position", edited.X - original.X, size.Cx!.Value, SlidesMoveX);
        CheckDelta("vertical position", edited.Y - original.Y, size.Cy!.Value, SlidesMoveY);
        CheckDelta("width", edited.Width - original.Width, size.Cx!.Value, SlidesResizeX);
        CheckDelta("height", edited.Height - original.Height, size.Cy!.Value, SlidesResizeY);

        if (trees[1].Descendants<A.Table>().Any())
            throw new InvalidOperationException("The original slide should follow the edited duplicate and have no table.");

        var frame = trees[0].Elements<P.GraphicFrame>().Single();
        var graphic = frame.Graphic?.GraphicData;
        if (graphic is null || graphic.Uri?.Value != "http://schemas.openxmlformats.org/drawingml/2006/table" ||
            graphic.GetFirstChild<A.Table>() is not { } nativeTable)
            throw new InvalidOperationException("The first slide does not contain a native PowerPoint table.");

        var rows = nativeTable.Elements<A.TableRow>().Select(row => row.Elements<A.TableCell>().ToArray()).ToArray();
        if (nativeTable.GetFirstChild<A.TableGrid>()?.Elements<A.GridColumn>().Count() != 3 ||
            rows.Length != 2 || rows.Any(row => row.Length != 3))
            throw new InvalidOperationException("The first slide should have a two-row, three-column native table.");

        var cells = rows.SelectMany(row => row).Select(cell => string.Concat(cell.Descendants<A.Text>().Select(text => text.Text)));
        if (!cells.SequenceEqual(["", "", "", "", "", SlidesCellText]))
            throw new InvalidOperationException("Only row 2, column 3 should contain the saved cell text.");

        static (long X, long Y, long Width, long Height) RectangleBounds(P.ShapeTree tree)
        {
            var shape = tree.Elements<P.Shape>().Single();
            var properties = shape.ShapeProperties;
            if (properties is null || properties.GetFirstChild<A.PresetGeometry>()?.Preset?.Value != A.ShapeTypeValues.Rectangle ||
                string.Concat(shape.Descendants<A.Text>().Select(text => text.Text)) != SlidesShapeText)
                throw new InvalidOperationException("Each slide should contain a native rectangle with the inserted text.");

            var transform = properties.Transform2D;
            if (transform?.Offset?.X?.Value is not long x || transform.Offset.Y?.Value is not long y ||
                transform.Extents?.Cx?.Value is not long width || transform.Extents.Cy?.Value is not long height)
                throw new InvalidOperationException("The rectangle is missing its position or size.");

            return (x, y, width, height);
        }

        static void CheckDelta(string property, long change, int slideExtent, float expected)
        {
            // Pointer events and the saved transform round to different units.
            const double tolerance = 0.01;
            var actual = (double)change / slideExtent;
            if (Math.Abs(actual - expected) > tolerance)
                throw new InvalidOperationException($"The rectangle's {property} changed by {actual:P1} of the slide extent. Expected {expected:P0}.");
        }
    }
}
