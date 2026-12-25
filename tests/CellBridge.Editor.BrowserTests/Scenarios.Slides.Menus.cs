using Microsoft.Playwright;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    private static readonly string[] SlideLayoutNames =
    [
        "Title slide", "Title and content", "Section header", "Two content",
        "Comparison", "Title only", "Blank", "Content with caption",
    ];

    private static readonly (string Label, string Text)[] ComparisonFields =
    [
        ("Title", "Launch options"),
        ("Left heading", "Pilot"),
        ("Left content", "One region"),
        ("Right heading", "General release"),
        ("Right content", "All regions"),
    ];

    private static async Task CheckSlideMenusAsync(IPage page)
    {
        await page.SetViewportSizeAsync(1440, 1000);
        var rail = page.Locator("#thumbnails");
        var source = Slide(1);
        var context = page.GetByRole(AriaRole.Menu, new() { Name = "Slide 1 actions", Exact = true });
        var canvas = page.Locator("#canvas");
        var slideTable = canvas.GetByRole(AriaRole.Table, new() { Name = "Slide table", Exact = true });

        await Slide(2).ClickAsync();
        await Expect(Slide(2)).ToHaveAttributeAsync("aria-current", "true");
        // Observe the actual event because Chromium's native menu is outside the page.
        await page.EvaluateAsync("""
            () => document.addEventListener('contextmenu', event => { window.thumbnailContextEvent = event; },
                { capture: true, once: true })
            """);
        await source.ClickAsync(new() { Button = MouseButton.Right });
        await Expect(context).ToBeVisibleAsync();
        await Expect(source).ToHaveAttributeAsync("aria-current", "true");
        if (!await page.EvaluateAsync<bool>("() => window.thumbnailContextEvent?.defaultPrevented === true"))
            throw new InvalidOperationException("The thumbnail did not suppress the browser context menu.");
        await Expect(MenuItem(context, "New slide")).ToBeFocusedAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(context).ToBeHiddenAsync();
        await Expect(source).ToBeFocusedAsync();

        await Slide(2).ClickAsync();
        await source.PressAsync("Shift+F10");
        await Expect(context).ToBeVisibleAsync();
        await Expect(source).ToHaveAttributeAsync("aria-current", "true");
        await Expect(MenuItem(context, "Move slide earlier")).ToBeDisabledAsync();
        var duplicate = MenuItem(context, "Duplicate slide");
        await rail.EvaluateAsync("rail => { window.originalThumbnails = [...rail.children]; }");
        await SaveAsync(page, () => duplicate.ClickAsync());
        await Expect(context).ToBeHiddenAsync();
        await Expect(rail.GetByRole(AriaRole.Button)).ToHaveCountAsync(3);
        if (!await rail.EvaluateAsync<bool>("rail => rail.children[0] === window.originalThumbnails[0] && rail.children[2] === window.originalThumbnails[1]"))
            throw new InvalidOperationException("Duplicating a slide replaced unrelated thumbnails.");
        await Expect(Slide(2)).ToHaveAttributeAsync("aria-current", "true");
        await Expect(slideTable.GetByText(SlidesCellText, new() { Exact = true })).ToBeVisibleAsync();
        await Slide(3).ClickAsync();
        await Expect(slideTable).ToHaveCountAsync(0);

        var layoutButton = Toolbar(page).GetByRole(AriaRole.Button, new() { Name = "New slide with layout", Exact = true });
        var gallery = page.GetByRole(AriaRole.Menu, new() { Name = "New slide with layout", Exact = true });
        foreach (var (width, height) in new[] { (320, 844), (1440, 1000) })
        {
            await page.SetViewportSizeAsync(width, height);
            // Resize dismisses open menus. Let the responsive toolbar settle before opening one.
            await page.EvaluateAsync("() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))");
            await layoutButton.PressAsync("ArrowDown");
            await Expect(layoutButton).ToHaveAttributeAsync("aria-expanded", "true");
            await Expect(gallery).ToBeInViewportAsync(new() { Ratio = 1 });
            await Expect(gallery.GetByRole(AriaRole.Menuitem)).ToHaveCountAsync(SlideLayoutNames.Length);
            foreach (var name in SlideLayoutNames)
                await Expect(MenuItem(gallery, name)).ToBeInViewportAsync(new() { Ratio = 1 });
            await Expect(gallery.Locator("svg")).ToHaveCountAsync(SlideLayoutNames.Length);
            if (await gallery.EvaluateAsync<bool>("el => el.scrollWidth > el.clientWidth + 1"))
                throw new InvalidOperationException($"The slide layout gallery overflows horizontally at {width}px.");

            await Expect(MenuItem(gallery, "Title slide")).ToBeFocusedAsync();
            await page.Keyboard.PressAsync("ArrowRight");
            await Expect(MenuItem(gallery, "Title and content")).ToBeFocusedAsync();
            await page.Keyboard.PressAsync("ArrowDown");
            await Expect(MenuItem(gallery, "Two content")).ToBeFocusedAsync();
            await page.Keyboard.PressAsync("Escape");
            await Expect(gallery).ToBeHiddenAsync();
            await Expect(layoutButton).ToBeFocusedAsync();
            await Expect(layoutButton).ToHaveAttributeAsync("aria-expanded", "false");
        }

        await page.Keyboard.PressAsync("Enter");
        await Expect(MenuItem(gallery, "Title slide")).ToBeFocusedAsync();
        await page.Keyboard.PressAsync("ArrowDown");
        await page.Keyboard.PressAsync("ArrowDown");
        await Expect(MenuItem(gallery, "Comparison")).ToBeFocusedAsync();
        await SaveAsync(page, () => page.Keyboard.PressAsync("Enter"));
        await Expect(gallery).ToBeHiddenAsync();
        await Expect(rail.GetByRole(AriaRole.Button)).ToHaveCountAsync(4);
        await Expect(Slide(4)).ToHaveAttributeAsync("aria-current", "true");
        await Expect(canvas.GetByRole(AriaRole.Textbox)).ToHaveCountAsync(ComparisonFields.Length);
        await Expect(Field("Title")).ToBeFocusedAsync();
        await SaveAsync(page, async () =>
        {
            foreach (var (label, text) in ComparisonFields)
                await Field(label).PressSequentiallyAsync(text);
            await page.Keyboard.PressAsync("Control+s");
        });

        await ReloadAsync(page);
        await Expect(rail.GetByRole(AriaRole.Button)).ToHaveCountAsync(4);
        await Slide(4).ClickAsync();
        await Expect(canvas.GetByRole(AriaRole.Textbox)).ToHaveCountAsync(ComparisonFields.Length);
        foreach (var (label, text) in ComparisonFields)
            await Expect(Field(label)).ToHaveValueAsync(text);
        await Slide(1).ClickAsync();

        ILocator Slide(int number) => rail.GetByRole(AriaRole.Button, new() { Name = $"Slide {number}", Exact = true });
        ILocator Field(string label) => canvas.GetByRole(AriaRole.Textbox, new() { Name = label, Exact = true });
        static ILocator MenuItem(ILocator menu, string name) =>
            menu.GetByRole(AriaRole.Menuitem, new() { Name = name, Exact = true });
    }

    private static void CheckComparisonSlide(P.ShapeTree tree)
    {
        var boxes = tree.Elements<P.Shape>().ToArray();
        if (boxes.Any(box => box.NonVisualShapeProperties?.NonVisualShapeDrawingProperties?.TextBox?.Value != true) ||
            !boxes.Select(box => string.Concat(box.Descendants<A.Text>().Select(text => text.Text)))
                .SequenceEqual(ComparisonFields.Select(field => field.Text)))
            throw new InvalidOperationException("The Comparison slide should contain five native text boxes with their saved text.");

        var columns = boxes.Skip(1).Select(box => box.ShapeProperties?.Transform2D?.Offset?.X?.Value).ToArray();
        if (columns.Any(x => x is null) || columns[0] != columns[1] ||
            columns[2] != columns[3] || columns[0] >= columns[2])
            throw new InvalidOperationException("The Comparison slide should have a heading and content in each column.");
    }
}
