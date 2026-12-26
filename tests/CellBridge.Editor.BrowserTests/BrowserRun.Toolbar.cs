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
        await Expect(toolbar).ToHaveAttributeAsync("data-ribbon-layout", "classic");
        await Expect(Scenarios.RibbonTab(page, "Home")).ToHaveAttributeAsync("aria-selected", "true");
        await CheckPinnedActionsAsync(page);

        await page.Keyboard.PressAsync("Alt+F10");
        await Expect(toolbar.Locator(":focus")).ToHaveCountAsync(1);
        await page.Keyboard.PressAsync("Escape");
        await Expect(editor).ToBeFocusedAsync();

        await CheckRibbonAsync(page, strip, format);
        if (format == "word") await CheckAppearanceAsync(page);
        await Expect(scrollLeft).ToBeHiddenAsync();
        await Expect(scrollRight).ToBeHiddenAsync();

        // Reload so the narrow check starts with the browser's first Tab again.
        await page.SetViewportSizeAsync(Narrow.Width, Narrow.Height);
        await Scenarios.ReloadAsync(page);
        await CheckSkipLinkAsync(page, skipName, target);
        await Expect(toolbar).ToHaveAttributeAsync("data-ribbon-layout", "single-line");
        await CheckPinnedActionsAsync(page);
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
            await Scenarios.OpenTabAsync(page, "Insert");
            var shapeButton = strip.Locator("#insert-shape");
            await shapeButton.ClickAsync();
            var menu = page.Locator("#slide-shape-menu");
            await Expect(menu).ToBeInViewportAsync(new() { Ratio = 1 });
            await page.Keyboard.PressAsync("Escape");
            await Expect(menu).ToBeHiddenAsync();
            await Expect(shapeButton).ToBeFocusedAsync();
        }

        await Scenarios.OpenTabAsync(page, "Home");
        await page.SetViewportSizeAsync(320, Narrow.Height);
        await CheckChromeWidthAsync(page);

        await page.SetViewportSizeAsync(900, 700);
        await Expect(toolbar).ToHaveAttributeAsync("data-ribbon-layout", "single-line");
        await CheckChromeWidthAsync(page);
        await page.SetViewportSizeAsync(Laptop.Width, Laptop.Height);
        await Expect(toolbar).ToHaveAttributeAsync("data-ribbon-layout", "classic");
    }

    private static async Task CheckPinnedActionsAsync(IPage page)
    {
        foreach (var selector in new[] { ".library-link", "h1", "#save-status", "#undo", "#redo", ".editor-command-trigger", "#save" })
            await Expect(page.Locator($".masthead {selector}")).ToBeInViewportAsync();
        await Expect(page.Locator("#zoom-slider")).ToBeInViewportAsync();
    }

    private static async Task CheckRibbonAsync(IPage page, ILocator strip, string format)
    {
        string[] tabs = format switch
        {
            "word" => ["Home", "Insert", "Layout", "References", "Review", "View"],
            "excel" => ["Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View"],
            _ => ["Home", "Insert", "Design", "Slide Show", "Review", "View"]
        };
        await Expect(Scenarios.Toolbar(page).GetByRole(AriaRole.Tab)).ToHaveTextAsync(tabs);
        await Scenarios.OpenTabAsync(page, "Insert");
        await CheckPinnedActionsAsync(page);
        await Expect(strip.Locator(format switch
        {
            "word" => "#word-insert-table",
            "excel" => "#table-tools-button",
            _ => "#insert-shape"
        })).ToBeVisibleAsync();
        await page.Locator("#editor-file-button").ClickAsync();
        await Expect(page.Locator("#download-copy")).ToBeVisibleAsync();
        await page.Locator("#version-history").ClickAsync();
        await Expect(page.Locator("aside#editor-versions li").First).ToBeVisibleAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(page.Locator("#editor-versions")).ToBeHiddenAsync();
        await Expect(Scenarios.RibbonTab(page, "Insert")).ToHaveAttributeAsync("aria-selected", "true");
        await Scenarios.OpenTabAsync(page, "Home");

        if (format == "word")
        {
            var expand = strip.Locator("#word-style-expand");
            await expand.ClickAsync();
            await Expect(expand).ToHaveAttributeAsync("aria-expanded", "true");
            await Expect(strip.Locator("#style-quote")).ToBeInViewportAsync(new() { Ratio = 1 });
            await page.Keyboard.PressAsync("Escape");
            await Expect(expand).ToBeFocusedAsync();
            await Expect(expand).ToHaveAttributeAsync("aria-expanded", "false");
        }
        else if (format == "slides")
        {
            await strip.Locator("#slide-actions").ClickAsync();
            await Expect(page.Locator("#slide-actions-menu").GetByRole(AriaRole.Menuitem,
                new() { Name = "Delete slide", Exact = true })).ToBeVisibleAsync();
            await page.Keyboard.PressAsync("Escape");
        }
    }

    private static async Task CheckAppearanceAsync(IPage page)
    {
        var root = page.Locator("body");
        await Scenarios.OpenTabAsync(page, "View");
        await page.Locator("#editor-theme-dark").ClickAsync();
        await Expect(root).ToHaveAttributeAsync("data-editor-theme", "dark");
        await page.Locator("#switch-background").ClickAsync();
        await Expect(root).ToHaveAttributeAsync("data-page-background", "paper");
        await page.Locator("#switch-background").ClickAsync();
        await SetLayoutAsync("Single-Line Ribbon");
        await Scenarios.ReloadAsync(page);
        await Expect(root).ToHaveAttributeAsync("data-editor-theme", "dark");
        await Expect(root).ToHaveAttributeAsync("data-ribbon-layout", "single-line");
        await CheckPinnedActionsAsync(page);
        await CheckChromeWidthAsync(page);
        await SetLayoutAsync("Classic Ribbon");
        await Scenarios.OpenTabAsync(page, "View");
        await page.Locator("#editor-theme-system").ClickAsync();
        await Scenarios.OpenTabAsync(page, "Home");

        async Task SetLayoutAsync(string name)
        {
            await page.Locator("#editor-ribbon-layout").ClickAsync();
            await page.GetByRole(AriaRole.Menuitemradio, new() { Name = name, Exact = true }).ClickAsync();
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
