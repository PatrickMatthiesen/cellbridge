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
        var menubar = page.Locator(".editor-menubar[role='menubar']");
        var editor = page.Locator(target);
        var overflow = toolbar.Locator(".editor-overflow-trigger");

        await CheckSkipLinkAsync(page, skipName, target);
        await CheckChromeWidthAsync(page);
        await Expect(menubar).ToBeVisibleAsync();
        await Expect(strip.Locator("#undo")).ToBeInViewportAsync();
        await Expect(strip.Locator("#redo")).ToBeInViewportAsync();

        await CheckMenubarAsync(page, menubar, format);

        await editor.FocusAsync();
        await page.Keyboard.PressAsync("Alt+F10");
        await Expect(toolbar.Locator(":focus")).ToHaveCountAsync(1);
        await page.Keyboard.PressAsync("Escape");
        await Expect(editor).ToBeFocusedAsync();

        await CheckPermanentToolsAsync(page, strip, format);
        await Expect(overflow).ToBeHiddenAsync();

        // Reload so the narrow check starts with the browser's first Tab again.
        await page.SetViewportSizeAsync(Narrow.Width, Narrow.Height);
        await Scenarios.ReloadAsync(page);
        await CheckSkipLinkAsync(page, skipName, target);
        await Expect(strip.Locator("#undo")).ToBeInViewportAsync();
        await Expect(strip.Locator("#redo")).ToBeInViewportAsync();
        await CheckChromeWidthAsync(page);
        await CheckNarrowOverflowAsync(page, overflow);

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
            await Scenarios.ChooseMenubarActionAsync(page, "Format", "Format & borders inspector…");
            var formatPanel = page.Locator("#format-tools");
            await Expect(formatPanel).ToBeVisibleAsync();
            await page.Locator("#editor-side-panel-close").ClickAsync();
            await Expect(formatPanel).ToBeHiddenAsync();
            await Expect(page.Locator("#grid")).ToBeVisibleAsync();

            await Scenarios.ChooseMenubarActionAsync(page, "Data", "Rows & columns", "Row height…");
            var dialog = page.Locator("#structure-dialog");
            await Expect(dialog).ToBeVisibleAsync();
            await Expect(dialog).ToHaveAttributeAsync("data-editor-sidepanel", "sheets-rowHeight");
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
    }

    private static async Task CheckMenubarAsync(IPage page, ILocator menubar, string format)
    {
        var expectedMenus = format switch
        {
            "word" => new[] { "File", "Edit", "View", "Insert", "Format", "Tools" },
            "excel" => new[] { "File", "Edit", "View", "Insert", "Format", "Data", "Help" },
            "slides" => new[] { "File", "Edit", "View", "Insert", "Format", "Slide", "Arrange" },
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, null),
        };
        await Expect(menubar.GetByRole(AriaRole.Menuitem)).ToHaveTextAsync(expectedMenus);
        var first = menubar.GetByRole(AriaRole.Menuitem, new() { Name = expectedMenus[0], Exact = true });
        var second = menubar.GetByRole(AriaRole.Menuitem, new() { Name = expectedMenus[1], Exact = true });
        await first.ClickAsync();
        await Expect(first).ToHaveAttributeAsync("aria-expanded", "true");
        await second.HoverAsync();
        await Expect(first).ToHaveAttributeAsync("aria-expanded", "false");
        await Expect(second).ToHaveAttributeAsync("aria-expanded", "true");
        await page.Keyboard.PressAsync("Escape");
        await Expect(second).ToHaveAttributeAsync("aria-expanded", "false");

        // Verify Command Palette opens and enumerates real menubar commands without throwing.
        await page.Locator(".editor-command-trigger").ClickAsync();
        var palette = page.Locator("#editor-command-panel");
        await Expect(palette).ToBeVisibleAsync();
        await page.Keyboard.PressAsync("Escape");
        await Expect(palette).ToBeHiddenAsync();

        if (format == "excel")
        {
            await menubar.GetByRole(AriaRole.Menuitem, new() { Name = "Format", Exact = true }).ClickAsync();
            await page.Locator(".editor-menu").GetByRole(AriaRole.Menuitem, new() { Name = "Text", Exact = true }).ClickAsync();
            var submenu = page.Locator(".editor-menu-submenu").Last;
            await Expect(submenu.GetByRole(AriaRole.Menuitem, new() { Name = "Font family…", Exact = true })).ToBeEnabledAsync();
            await Expect(submenu.GetByRole(AriaRole.Menuitem, new() { Name = "Font size…", Exact = true })).ToBeEnabledAsync();
            await page.Keyboard.PressAsync("Escape");
            await page.Keyboard.PressAsync("Escape");
        }
    }

    private static async Task CheckPermanentToolsAsync(IPage page, ILocator strip, string format)
    {
        if (format == "word")
        {
            foreach (var selector in new[] { "#word-style-expand", "[data-mark='bold']", "#font-family", "#word-align-button", "#word-insert-table", "#word-insert-picture", "#add-comment" })
                await Expect(strip.Locator(selector)).ToBeVisibleAsync();
            var expand = strip.Locator("#word-style-expand");
            await expand.ClickAsync();
            await Expect(expand).ToHaveAttributeAsync("aria-expanded", "true");
            await Expect(strip.Locator("#style-quote")).ToBeInViewportAsync(new() { Ratio = 1 });
            await page.Keyboard.PressAsync("Escape");
            await Expect(expand).ToBeFocusedAsync();
            await Expect(expand).ToHaveAttributeAsync("aria-expanded", "false");
            return;
        }

        if (format == "excel")
        {
            foreach (var selector in new[] { "#undo", "#redo", "#currency-button", "#percent-format", "#bold", "#borders-button", "#align-h-button", "#auto-sum", "#sort-button", "#filter-view", "#chart-quick-button" })
                await Expect(strip.Locator(selector)).ToBeVisibleAsync();
            var borders = strip.Locator("#borders-button");
            await borders.ClickAsync();
            await Expect(page.Locator("#sheets-borders-menu")).ToBeVisibleAsync();
            await page.Keyboard.PressAsync("Escape");
            await Expect(page.Locator("#sheets-borders-menu")).ToBeHiddenAsync();
            return;
        }

        foreach (var selector in new[] { "#previous", "#next", "#position", "#zoom" })
            await Expect(page.Locator(selector)).ToBeVisibleAsync();
        foreach (var selector in new[] { "#new-slide", "#new-slide-layout", "#undo", "#redo", "#insert-text-box", "#insert-image", "#insert-shape", "#insert-table", "#insert-chart", "#slide-align-button" })
            await Expect(strip.Locator(selector)).ToBeVisibleAsync();
        await page.Locator(".editor-menubar").GetByRole(AriaRole.Menuitem, new() { Name = "Slide", Exact = true }).ClickAsync();
        await Expect(page.Locator(".editor-menu").GetByRole(AriaRole.Menuitem,
            new() { Name = "Delete slide", Exact = true })).ToBeVisibleAsync();
        await page.Keyboard.PressAsync("Escape");
        foreach (var selector in new[] { "#line-style", "#object-actions", "#align-objects" })
        {
            await Expect(strip.Locator(selector)).ToBeVisibleAsync();
            await Expect(strip.Locator(selector)).ToBeDisabledAsync();
        }
    }

    private static async Task CheckNarrowOverflowAsync(IPage page, ILocator overflow)
    {
        await Expect(overflow).ToBeInViewportAsync(new() { Ratio = 1 });
        await overflow.ClickAsync();
        var menu = page.Locator("#editor-toolbar-overflow-menu");
        await Expect(menu).ToBeVisibleAsync();
        var enabledItem = menu.Locator("[role='menuitem']:not([aria-disabled='true']), [role='menuitemcheckbox']:not([aria-disabled='true'])").First;
        if (await enabledItem.CountAsync() > 0)
        {
            await enabledItem.ClickAsync();
            await Expect(menu).ToBeHiddenAsync();
            await page.Keyboard.PressAsync("Escape");
        }
        else
        {
            await page.Keyboard.PressAsync("Escape");
            await Expect(menu).ToBeHiddenAsync();
        }
    }
}
