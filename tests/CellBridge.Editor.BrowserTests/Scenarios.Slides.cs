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
        var slideActions = page.Locator("#slide-actions");
        var shape = canvas.Locator(".shape[aria-label^='Shape ']");
        var shapeText = shape.GetByRole(AriaRole.Textbox);
        var tableObject = canvas.Locator(".shape[aria-label^='Table ']");
        var table = canvas.GetByRole(AriaRole.Table, new() { Name = "Slide table", Exact = true });
        var cell = table.Locator("td[data-row='1'][data-column='2']");

        await Expect(slides).ToHaveCountAsync(1);
        await OpenTabAsync(page, "Insert");
        await page.Locator("#insert-shape").ClickAsync();
        var shapeMenu = page.Locator("#slide-shape-menu");
        await Expect(shapeMenu).ToBeVisibleAsync();
        await shapeMenu.GetByRole(AriaRole.Menuitem, new() { Name = "Customize shape…", Exact = true }).ClickAsync();
        await Expect(page.Locator("#shape-type")).ToHaveValueAsync("rect");
        await Expect(page.Locator("#shape-fill")).ToBeEnabledAsync();
        await page.Locator("#shape-text").FillAsync(SlidesShapeText);
        await SaveAsync(page, () => page.Locator("#shape-dialog button[value='apply']").ClickAsync());

        await OpenTabAsync(page, "Home");
        await SaveAsync(page, () => page.Locator("#duplicate-slide").ClickAsync());
        await Expect(slides).ToHaveCountAsync(2);
        await page.GetByRole(AriaRole.Button, new() { Name = "Slide 2", Exact = true }).ClickAsync();
        await Expect(shapeText).ToHaveValueAsync(SlidesShapeText);

        var bold = page.Locator("#bold");
        var objectActions = page.Locator("#object-actions");
        await Expect(bold).ToBeVisibleAsync();
        await Expect(bold).ToBeDisabledAsync();
        await Expect(objectActions).ToBeVisibleAsync();
        await Expect(objectActions).ToBeDisabledAsync();
        var boldSlot = await bold.BoundingBoxAsync()
            ?? throw new InvalidOperationException("The Slides Bold button has no bounds.");
        await shapeText.ClickAsync();
        await shapeText.PressAsync("Home");
        await shapeText.PressAsync("Shift+ArrowRight");
        await shapeText.PressAsync("Shift+ArrowRight");
        var selectedObjects = canvas.Locator(".shape[data-selected]");
        await Expect(RibbonTab(page, "Shape")).ToBeVisibleAsync();
        await Expect(bold).ToBeEnabledAsync();
        await Expect(objectActions).ToBeEnabledAsync();
        var activeBoldSlot = await bold.BoundingBoxAsync()
            ?? throw new InvalidOperationException("The enabled Slides Bold button has no bounds.");
        if (Math.Abs(activeBoldSlot.X - boldSlot.X) > 1 || Math.Abs(activeBoldSlot.Y - boldSlot.Y) > 1)
            throw new InvalidOperationException("The Slides Bold button moved when text was selected.");
        await page.Keyboard.PressAsync("Alt+F10");
        await Expect(Toolbar(page).Locator(":focus")).ToHaveCountAsync(1);
        await page.Keyboard.PressAsync("Escape");
        await Expect(shape.And(selectedObjects)).ToHaveCountAsync(1);
        await Expect(shapeText).ToBeFocusedAsync();
        var offsets = await shapeText.EvaluateAsync<int[]>("el => [el.selectionStart, el.selectionEnd]");
        if (!offsets.SequenceEqual([0, 2]))
            throw new InvalidOperationException($"Returning from the Slides toolbar selected offsets {string.Join(", ", offsets)} instead of 0, 2.");

        await using var textBeforeDrag = await shapeText.ElementHandleAsync();
        await using var firstThumbnail = await slides.First.ElementHandleAsync();
        await DragAsync("Move selected object", SlidesMoveX, SlidesMoveY);
        await CheckRetainedObjectsAsync("moving the shape");
        var movedLeft = await shape.EvaluateAsync<string>("el => el.style.left");
        await shapeText.ClickAsync();
        await shapeText.PressAsync("Escape");
        await Expect(canvas).ToBeFocusedAsync();
        await DragAsync("Resize bottom right", SlidesResizeX, SlidesResizeY);
        await CheckRetainedObjectsAsync("resizing the shape");
        var resizedWidth = await shape.EvaluateAsync<string>("el => el.style.width");
        var undo = page.Locator("#undo");
        var redo = page.Locator("#redo");
        await SaveAsync(page, () => undo.ClickAsync());
        if (await shape.EvaluateAsync<string>("el => el.style.width") == resizedWidth)
            throw new InvalidOperationException("Undo did not restore the shape width.");
        await SaveAsync(page, () => undo.ClickAsync());
        if (await shape.EvaluateAsync<string>("el => el.style.left") == movedLeft)
            throw new InvalidOperationException("Undo did not restore the shape position.");
        await SaveAsync(page, () => redo.ClickAsync());
        if (await shape.EvaluateAsync<string>("el => el.style.left") != movedLeft)
            throw new InvalidOperationException("Redo did not restore the moved shape position.");
        await SaveAsync(page, () => redo.ClickAsync());
        if (await shape.EvaluateAsync<string>("el => el.style.width") != resizedWidth)
            throw new InvalidOperationException("Redo did not restore the resized shape width.");

        var tableToolsButton = page.Locator("#table-tools-button");
        await Expect(RibbonTab(page, "Table")).ToBeHiddenAsync();
        await OpenTabAsync(page, "Insert");
        await page.Locator("#insert-table").ClickAsync();
        await SaveAsync(page, () => page.Locator("#table-dialog")
            .GetByRole(AriaRole.Gridcell, new() { Name = "2 rows, 3 columns" }).ClickAsync());
        await Expect(page.Locator("#table-dialog")).ToBeHiddenAsync();
        await Expect(table.GetByRole(AriaRole.Cell)).ToHaveCountAsync(6);
        await CheckRetainedObjectsAsync("adding a table");
        // Inserting a table selects its first cell.
        await OpenTabAsync(page, "Table");
        await Expect(tableToolsButton).ToBeEnabledAsync();
        await cell.ClickAsync();
        var tablePanel = await OpenToolPanelAsync(page, tableToolsButton);
        await Expect(tablePanel.Locator("#table-position")).ToHaveTextAsync("Row 2, column 3");
        await Expect(tablePanel.GetByRole(AriaRole.Button, new() { Name = "Insert row below", Exact = true })).ToBeEnabledAsync();
        await Expect(tablePanel.GetByRole(AriaRole.Button, new() { Name = "Insert column right", Exact = true })).ToBeEnabledAsync();
        await Expect(tablePanel.GetByRole(AriaRole.Button, new() { Name = "Merge selected cells", Exact = true })).ToBeDisabledAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(tablePanel).ToBeHiddenAsync();
        await Expect(tableToolsButton).ToBeFocusedAsync();

        var editCell = tablePanel.Locator("#table-edit-cell");
        var cellText = page.Locator("#canvas td #cell-text");
        await OpenToolPanelAsync(page, tableToolsButton);
        await editCell.ClickAsync();
        var originalText = await cellText.InputValueAsync();
        await ExpectUnloadWarningAsync(page, expected: false);
        await cellText.FillAsync("Discard this draft");
        await ExpectUnloadWarningAsync(page, expected: true);
        await cellText.FillAsync(originalText);
        await ExpectUnloadWarningAsync(page, expected: false);
        await cellText.FillAsync("Discard this draft");
        await ExpectUnloadWarningAsync(page, expected: true);
        await cellText.PressAsync("Escape");
        await Expect(cellText).ToBeHiddenAsync();
        await ExpectUnloadWarningAsync(page, expected: false);

        await OpenToolPanelAsync(page, tableToolsButton);
        await editCell.ClickAsync();
        await Expect(cellText).ToHaveValueAsync(originalText);
        await cellText.FillAsync(SlidesCellText);
        await ExpectUnloadWarningAsync(page, expected: true);
        await SaveAsync(page, () => cellText.PressAsync("Enter"));
        await Expect(cellText).ToBeHiddenAsync();
        await ExpectUnloadWarningAsync(page, expected: false);
        await Expect(cell).ToHaveTextAsync(SlidesCellText);

        await OpenTabAsync(page, "Home");
        var alignObjects = page.Locator("#align-objects");
        var selectionCount = page.Locator("#object-selection-count");
        await Expect(alignObjects).ToBeVisibleAsync();
        await Expect(alignObjects).ToBeDisabledAsync();
        await Expect(selectedObjects).ToHaveCountAsync(1);
        await Expect(tableObject.And(selectedObjects)).ToHaveCountAsync(1);
        await shape.PressAsync("Shift+Space");
        await Expect(alignObjects).ToBeEnabledAsync();
        await Expect(selectionCount).ToHaveTextAsync("2 selected");
        await Expect(selectedObjects).ToHaveCountAsync(2);
        await cell.ClickAsync(new() { Modifiers = [KeyboardModifier.Control] });
        await Expect(alignObjects).ToBeDisabledAsync();
        await Expect(selectedObjects).ToHaveCountAsync(1);
        await Expect(shape.And(selectedObjects)).ToHaveCountAsync(1);
        await cell.ClickAsync(new() { Modifiers = [KeyboardModifier.Shift] });
        await Expect(alignObjects).ToBeEnabledAsync();
        await Expect(selectionCount).ToHaveTextAsync("2 selected");
        await Expect(selectedObjects).ToHaveCountAsync(2);

        var beforeMove = await ReadHorizontalPositionsAsync();
        await SaveAsync(page, () => tableObject.PressAsync("Shift+ArrowRight"));
        var afterMove = await ReadHorizontalPositionsAsync();
        if (afterMove.Shape <= beforeMove.Shape || afterMove.Table <= beforeMove.Table)
            throw new InvalidOperationException("The selected rectangle and table should both move right.");
        await SaveAsync(page, () => undo.ClickAsync());
        if (await ReadHorizontalPositionsAsync() != beforeMove)
            throw new InvalidOperationException("One Undo should restore both object positions.");
        await SaveAsync(page, () => redo.ClickAsync());
        if (await ReadHorizontalPositionsAsync() != afterMove)
            throw new InvalidOperationException("One Redo should restore both moved object positions.");
        await SaveAsync(page, () => undo.ClickAsync());
        if (await ReadHorizontalPositionsAsync() != beforeMove)
            throw new InvalidOperationException("Undo should restore the original positions after Redo.");

        await SaveAsync(page, () => slides.Last.PressAsync("Shift+ArrowUp"));
        await Expect(slides.First).ToHaveAttributeAsync("aria-current", "true");
        await Expect(cell).ToHaveTextAsync(SlidesCellText);
        await SaveAsync(page, () => undo.ClickAsync());
        await Expect(slides.Last).ToHaveAttributeAsync("aria-current", "true");

        await SaveAsync(page, () => ChooseMenuActionAsync(page, slideActions, "Move slide earlier"));
        await Expect(slides.First).ToHaveAttributeAsync("aria-current", "true");
        await SaveAsync(page, () => undo.ClickAsync());
        await Expect(slides.Last).ToHaveAttributeAsync("aria-current", "true");
        await SaveAsync(page, () => redo.ClickAsync());
        await Expect(slides.First).ToHaveAttributeAsync("aria-current", "true");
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
        await CheckSlidePresentationAsync(page);
        await CheckSlideMenusAsync(page);

        async Task<(double Shape, double Table)> ReadHorizontalPositionsAsync() =>
            (await shape.EvaluateAsync<double>("el => parseFloat(el.style.left)"),
                await tableObject.EvaluateAsync<double>("el => parseFloat(el.style.left)"));

        async Task CheckRetainedObjectsAsync(string action)
        {
            if (!await textBeforeDrag.EvaluateAsync<bool>("el => el.isConnected") ||
                !await firstThumbnail.EvaluateAsync<bool>("el => el.isConnected"))
                throw new InvalidOperationException($"Slides replaced the existing text or thumbnail while {action}.");
        }

        async Task DragAsync(string label, float deltaX, float deltaY)
        {
            var handle = canvas.GetByRole(AriaRole.Button, new() { Name = label, Exact = true });
            await Expect(handle).ToBeEnabledAsync();
            await handle.HoverAsync();
            var handleBox = await handle.BoundingBoxAsync()
                ?? throw new InvalidOperationException($"The slide object handle '{label}' is missing.");
            var canvasBox = await canvas.BoundingBoxAsync()
                ?? throw new InvalidOperationException("The slide canvas is missing.");
            var x = handleBox.X + handleBox.Width / 2;
            var y = handleBox.Y + handleBox.Height / 2;

            await SaveAsync(page, async () =>
            {
                await page.Mouse.MoveAsync(x, y);
                await page.Keyboard.DownAsync("Alt");
                await page.Mouse.DownAsync();
                await page.Mouse.MoveAsync(x + canvasBox.Width * deltaX, y + canvasBox.Height * deltaY, new() { Steps = 8 });
                await page.Mouse.UpAsync();
                await page.Keyboard.UpAsync("Alt");
            });
        }
    }

    private static async Task CheckSlidePresentationAsync(IPage page)
    {
        var toolbar = Toolbar(page);
        var canvas = page.Locator("#canvas");
        var nav = page.Locator(".slide-status[aria-label='Slide navigation']");
        var present = page.GetByRole(AriaRole.Button, new() { Name = "Present", Exact = true });
        var previous = page.GetByRole(AriaRole.Button, new() { Name = "Previous slide", Exact = true });
        var next = page.GetByRole(AriaRole.Button, new() { Name = "Next slide", Exact = true });
        var exit = page.GetByRole(AriaRole.Button, new() { Name = "Exit", Exact = true });
        var counter = nav.Locator("#position");

        // Exercise the same presentation UI when the host disables fullscreen.
        await page.EvaluateAsync("() => { document.documentElement.requestFullscreen = undefined; }");
        try
        {
            foreach (var width in new[] { 1280, 390, 320 })
            {
                var narrow = width <= 780;
                await page.SetViewportSizeAsync(width, narrow ? 844 : 720);

                await present.ClickAsync();
                await Expect(canvas).ToBeFocusedAsync();
                await Expect(toolbar).ToBeHiddenAsync();
                await Expect(nav).ToBeVisibleAsync();
                await Expect(counter).ToHaveTextAsync("Slide 1 of 2");
                await CheckBarAsync(width);
                await page.Keyboard.PressAsync("Shift+Tab");
                await Expect(exit).ToBeFocusedAsync();

                await next.ClickAsync();
                await Expect(counter).ToHaveTextAsync("Slide 2 of 2");
                await Expect(previous).ToBeEnabledAsync();
                await exit.PressAsync("ArrowLeft");
                await Expect(counter).ToHaveTextAsync("Slide 1 of 2");
                await exit.ClickAsync();
                await Expect(exit).ToBeHiddenAsync();
                await Expect(present).ToBeFocusedAsync();

                await page.Keyboard.PressAsync("Enter");
                await Expect(exit).ToBeVisibleAsync();
                await page.Keyboard.PressAsync("Escape");
                await Expect(exit).ToBeHiddenAsync();
                await Expect(present).ToBeFocusedAsync();
            }
        }
        finally
        {
            await page.EvaluateAsync("() => { delete document.documentElement.requestFullscreen; }");
        }

        async Task CheckBarAsync(int width)
        {
            var failure = await nav.EvaluateAsync<string?>("""
                bar => {
                    const rect = element => element.getBoundingClientRect();
                    const stage = rect(document.querySelector('.stage'));
                    const slide = rect(document.querySelector('#canvas'));
                    const bounds = rect(bar);
                    if (Math.abs(stage.top) > 1 || Math.abs(stage.bottom - bounds.top) > 1 ||
                        slide.width <= 0 || slide.height <= 0 || slide.top < stage.top - 1 || slide.bottom > stage.bottom + 1 ||
                        slide.left < -1 || slide.right > innerWidth + 1 || Math.abs(bounds.bottom - innerHeight) > 1)
                        return 'The stage and navigation do not fit in separate rows.';

                    const rgb = color => color.match(/[\d.]+/g).map(Number);
                    const luminance = color => color.slice(0, 3).map(value => value / 255)
                        .map(value => value <= .04045 ? value / 12.92 : ((value + .055) / 1.055) ** 2.4)
                        .reduce((sum, value, index) => sum + value * [.2126, .7152, .0722][index], 0);
                    const background = rgb(getComputedStyle(bar).backgroundColor);
                    if ((background[3] ?? 1) !== 1) return 'The navigation bar background is translucent.';
                    if (bar.querySelector('#notes-toggle')?.getClientRects().length)
                        return 'Speaker notes are exposed in presentation mode.';
                    if (bar.querySelector('.editor-zoom')?.getClientRects().length)
                        return 'Editor zoom is exposed in presentation mode.';
                    for (const control of [...bar.querySelectorAll('.navigation button'), bar.querySelector('#position')]) {
                        const box = rect(control);
                        const style = getComputedStyle(control);
                        if (!box.width || !box.height || box.left < 0 || box.right > innerWidth ||
                            box.top < bounds.top || box.bottom > bounds.bottom || style.visibility !== 'visible')
                            return `${control.id} falls outside the navigation bar.`;
                        const foreground = rgb(style.color).slice(0, 3).map((value, index) =>
                            background[index] + Number(style.opacity) * (value - background[index]));
                        if ((luminance(foreground) + .05) / (luminance(background) + .05) < 4.5)
                            return `${control.id} has insufficient contrast.`;
                    }
                    return null;
                }
                """);
            if (failure is not null)
                throw new InvalidOperationException($"Slides presentation at {width}px: {failure}");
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
        if (slideIds is not { Length: 4 } || slideIds.Select(id => id.Id?.Value).Distinct().Count() != slideIds.Length)
            throw new InvalidOperationException("The presentation should contain four distinct slide IDs.");

        var slides = slideIds.Select(id =>
        {
            var relationship = id.RelationshipId?.Value
                ?? throw new InvalidOperationException("A slide ID has no relationship to its slide part.");
            return (SlidePart)part.GetPartById(relationship);
        }).ToArray();
        if (slides.Select(slide => slide.Uri).Distinct().Count() != slides.Length)
            throw new InvalidOperationException("Each slide should have its own PowerPoint slide part.");
        var trees = slides.Select(slide => slide.Slide?.CommonSlideData?.ShapeTree
            ?? throw new InvalidOperationException("A slide has no shape tree.")).ToArray();

        var edited = RectangleBounds(trees[0]);
        var original = RectangleBounds(trees[2]);
        if (RectangleBounds(trees[1]) != edited)
            throw new InvalidOperationException("The thumbnail menu duplicate should have the same rectangle bounds as its source.");
        CheckDelta("horizontal position", edited.X - original.X, size.Cx!.Value, SlidesMoveX);
        CheckDelta("vertical position", edited.Y - original.Y, size.Cy!.Value, SlidesMoveY);
        CheckDelta("width", edited.Width - original.Width, size.Cx!.Value, SlidesResizeX);
        CheckDelta("height", edited.Height - original.Height, size.Cy!.Value, SlidesResizeY);

        if (trees[2].Descendants<A.Table>().Any())
            throw new InvalidOperationException("The third slide should be the original slide without a table.");

        CheckTable(trees[0]);
        CheckTable(trees[1]);
        CheckComparisonSlide(trees[3]);

        static void CheckTable(P.ShapeTree tree)
        {
            var frame = tree.Elements<P.GraphicFrame>().Single();
            var graphic = frame.Graphic?.GraphicData;
            if (graphic is null || graphic.Uri?.Value != SlidesTableUri ||
                graphic.GetFirstChild<A.Table>() is not { } nativeTable)
                throw new InvalidOperationException("The edited slide and its menu duplicate should contain native PowerPoint tables.");

            var rows = nativeTable.Elements<A.TableRow>().Select(row => row.Elements<A.TableCell>().ToArray()).ToArray();
            if (nativeTable.GetFirstChild<A.TableGrid>()?.Elements<A.GridColumn>().Count() != 3 ||
                rows.Length != 2 || rows.Any(row => row.Length != 3))
                throw new InvalidOperationException("The table should have two rows and three columns.");

            var cells = rows.SelectMany(row => row).Select(cell => string.Concat(cell.Descendants<A.Text>().Select(text => text.Text)));
            if (!cells.SequenceEqual(["", "", "", "", "", SlidesCellText]))
                throw new InvalidOperationException("Only row 2, column 3 should contain the saved cell text.");
        }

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
