using Microsoft.Playwright;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class BrowserRun
{
    private static async Task CheckEditorChromeAsync(IPage page, string format)
    {
        var (skipName, target) = format switch
        {
            "word" => ("Skip to document", "#editor .ProseMirror"),
            "excel" => ("Skip to worksheet", "#grid"),
            "slides" => ("Skip to slide", "#canvas"),
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unknown editor format."),
        };
        var toolbar = Scenarios.Toolbar(page);
        var strip = Scenarios.Toolstrip(page);
        var editor = page.Locator(target);
        var scrollLeft = toolbar.GetByRole(AriaRole.Button, new() { Name = "Scroll tools left", Exact = true });
        var scrollRight = toolbar.GetByRole(AriaRole.Button, new() { Name = "Scroll tools right", Exact = true });

        await CheckSkipLinkAsync(page, skipName, target);
        await CheckChromeWidthAsync(page);
        await Expect(page.Locator(".editor-heading #undo")).ToBeInViewportAsync();
        await Expect(page.Locator(".editor-heading #redo")).ToBeInViewportAsync();

        await page.Keyboard.PressAsync("Alt+F10");
        await Expect(toolbar.Locator(":focus")).ToHaveCountAsync(1);
        await page.Keyboard.PressAsync("Escape");
        await Expect(editor).ToBeFocusedAsync();

        await CheckPermanentToolsAsync(page, strip, format);
        await Expect(scrollLeft).ToBeHiddenAsync();
        await Expect(scrollRight).ToBeHiddenAsync();

        // Reload so the narrow check starts with the browser's first Tab again.
        await page.SetViewportSizeAsync(Narrow.Width, Narrow.Height);
        await Scenarios.ReloadAsync(page);
        await CheckSkipLinkAsync(page, skipName, target);
        await Expect(strip.Locator("#undo")).ToBeInViewportAsync();
        await Expect(strip.Locator("#redo")).ToBeInViewportAsync();
        await CheckChromeWidthAsync(page);
        await CheckToolstripScrollAsync(strip, scrollLeft, scrollRight);

        if (format == "word")
        {
            var bold = strip.GetByRole(AriaRole.Button, new() { Name = "Bold", Exact = true });
            await bold.ClickAsync();
            await Expect(bold).ToHaveAttributeAsync("aria-pressed", "true");
            await bold.ClickAsync();
            await Expect(bold).ToHaveAttributeAsync("aria-pressed", "false");
        }
        else if (format == "excel")
        {
            var panel = await Scenarios.OpenToolPanelAsync(page, strip.Locator("#structure"));
            var dialog = page.Locator("#structure-dialog");
            await panel.Locator("button[data-structure-command='rowHeight']").ClickAsync();
            await Expect(dialog).ToBeInViewportAsync();
            await Expect(dialog.Locator("#structure-heading")).ToHaveTextAsync("Set row height");
            await dialog.GetByRole(AriaRole.Button, new() { Name = "Cancel", Exact = true }).ClickAsync();
            await Expect(dialog).ToBeHiddenAsync();
        }
        else if (format == "slides")
        {
            var shapeButton = strip.Locator("#insert-shape");
            await shapeButton.ClickAsync();
            var menu = page.Locator("#slide-shape-menu");
            await Expect(menu).ToBeInViewportAsync(new() { Ratio = 1 });
            await page.Keyboard.PressAsync("Escape");
            await Expect(menu).ToBeHiddenAsync();
            await Expect(shapeButton).ToBeFocusedAsync();
        }

        await page.SetViewportSizeAsync(320, Narrow.Height);
        await CheckChromeWidthAsync(page);

        await page.SetViewportSizeAsync(781, Laptop.Height);
        await CheckChromeWidthAsync(page);
        await CheckToolstripScrollAsync(strip, scrollLeft, scrollRight);
    }

    private static async Task CheckPermanentToolsAsync(IPage page, ILocator strip, string format)
    {
        if (format == "word")
        {
            foreach (var selector in new[] { "#word-style-gallery", "#word-style-expand", "[data-mark='bold']", "#font-family", "#word-insert-table", "#word-insert-picture", "#print" })
                await Expect(strip.Locator(selector)).ToBeVisibleAsync();
            var expand = strip.Locator("#word-style-expand");
            await expand.ClickAsync();
            await Expect(expand).ToHaveAttributeAsync("aria-expanded", "true");
            await Expect(strip.Locator("#style-quote")).ToBeInViewportAsync(new() { Ratio = 1 });
            await page.Keyboard.PressAsync("Escape");
            await Expect(expand).ToBeFocusedAsync();
            await Expect(expand).ToHaveAttributeAsync("aria-expanded", "false");
            var tableLayout = strip.Locator("#word-table-layout");
            await Expect(tableLayout).ToBeVisibleAsync();
            await Expect(tableLayout).ToBeDisabledAsync();
            return;
        }

        if (format == "excel")
        {
            foreach (var selector in new[] { "#bold", "#auto-sum", "#structure", "#sort-ascending", "#validation-tools-button", "#rule-tools-button" })
                await Expect(strip.Locator(selector)).ToBeVisibleAsync();
            foreach (var selector in new[] { "#table-tools-button", "#chart-tools-button" })
            {
                await Expect(strip.Locator(selector)).ToBeVisibleAsync();
                await Expect(strip.Locator(selector)).ToBeEnabledAsync();
            }
            return;
        }

        foreach (var selector in new[] { "#previous", "#next", "#position", "#zoom" })
            await Expect(page.Locator(selector)).ToBeVisibleAsync();
        foreach (var selector in new[] { "#new-slide", "#new-slide-layout", "#change-slide-layout", "#duplicate-slide", "#insert-text-box", "#insert-shape", "#insert-image", "#insert-table", "#slide-actions" })
            await Expect(strip.Locator(selector)).ToBeVisibleAsync();
        await strip.Locator("#slide-actions").ClickAsync();
        await Expect(page.Locator("#slide-actions-menu").GetByRole(AriaRole.Menuitem,
            new() { Name = "Delete slide", Exact = true })).ToBeVisibleAsync();
        await page.Keyboard.PressAsync("Escape");
        foreach (var selector in new[] { "#object-actions", "#align-objects", "#table-tools-button" })
        {
            await Expect(strip.Locator(selector)).ToBeVisibleAsync();
            await Expect(strip.Locator(selector)).ToBeDisabledAsync();
        }
    }

    private static async Task CheckToolstripScrollAsync(ILocator strip, ILocator left, ILocator right)
    {
        await Expect(left).ToBeInViewportAsync(new() { Ratio = 1 });
        await Expect(right).ToBeInViewportAsync(new() { Ratio = 1 });
        // Resizing preserves the position of the tool last used on the phone.
        await PanAsync(left, "el => el.scrollLeft <= 1");
        await Expect(right).ToBeEnabledAsync();
        await PanAsync(right, "el => el.scrollWidth - el.clientWidth - el.scrollLeft <= 1");
        await Expect(left).ToBeEnabledAsync();
        await PanAsync(left, "el => el.scrollLeft <= 1");
        await Expect(right).ToBeEnabledAsync();

        async Task PanAsync(ILocator arrow, string atEnd)
        {
            for (var presses = 0; presses < 20 && !await strip.EvaluateAsync<bool>(atEnd); presses++)
            {
                var previous = await strip.EvaluateAsync<double>("el => el.scrollLeft");
                await arrow.ClickAsync();
                if (await strip.EvaluateAsync<double>("el => el.scrollLeft") == previous)
                    throw new InvalidOperationException($"Toolstrip scroll stopped at {previous}px before the edge.");
            }
            await Expect(arrow).ToBeDisabledAsync();
        }
    }
}
