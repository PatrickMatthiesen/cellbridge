using Microsoft.Playwright;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
    internal static ILocator Toolbar(IPage page) => page.Locator(".editor-toolbar[data-editor]");

    internal static ILocator Toolstrip(IPage page) => Toolbar(page).Locator(":scope > .editor-toolstrip");

    internal static async Task ChooseMenuActionAsync(IPage page, ILocator trigger, string actionName)
    {
        await Expect(trigger).ToBeVisibleAsync();
        await Expect(trigger).ToBeEnabledAsync();
        await trigger.ClickAsync();
        var item = page.GetByRole(AriaRole.Menu).GetByRole(AriaRole.Menuitem, new() { Name = actionName, Exact = true })
            .Or(page.GetByRole(AriaRole.Menu).GetByRole(AriaRole.Menuitemcheckbox, new() { Name = actionName, Exact = true }));
        await Expect(item).ToBeVisibleAsync();
        await item.ClickAsync();
    }

    internal static async Task ChooseMenubarActionAsync(IPage page, string menuLabel, params string[] path)
    {
        var menubar = page.Locator(".editor-menubar[role='menubar']");
        var trigger = menubar.GetByRole(AriaRole.Menuitem, new() { Name = menuLabel, Exact = true });
        await Expect(trigger).ToBeVisibleAsync();
        await trigger.ClickAsync();
        for (var i = 0; i < path.Length; i++)
        {
            var menu = i == 0
                ? page.Locator(".editor-menu:not(.editor-menu-submenu)").First
                : page.Locator(".editor-menu-submenu").Last;
            var item = menu.GetByRole(AriaRole.Menuitem, new() { Name = path[i], Exact = true })
                .Or(menu.GetByRole(AriaRole.Menuitemcheckbox, new() { Name = path[i], Exact = true }));
            await Expect(item).ToBeVisibleAsync();
            if (i < path.Length - 1)
                await item.ClickAsync();
            else
                await item.ClickAsync();
        }
    }

    internal static async Task<ILocator> OpenToolPanelAsync(IPage page, ILocator trigger)
    {
        await Expect(trigger).ToBeVisibleAsync();
        await Expect(trigger).ToBeEnabledAsync();
        var panelId = await trigger.GetAttributeAsync("aria-controls")
            ?? throw new InvalidOperationException("The tool panel button lacks aria-controls.");
        var panel = page.Locator($"#{panelId}");
        if (await trigger.GetAttributeAsync("aria-expanded") != "true")
            await trigger.ClickAsync();
        await Expect(trigger).ToHaveAttributeAsync("aria-expanded", "true");
        await Expect(panel).ToBeVisibleAsync();
        return panel;
    }

    internal static async Task SaveAsync(IPage page, Func<Task> action)
    {
        var api = await page.Locator("body").GetAttributeAsync("data-api-url")
            ?? throw new InvalidOperationException("The page does not specify an editor API URL.");
        var endpoint = new Uri(new Uri(page.Url), api).AbsoluteUri;
        var response = await page.RunAndWaitForResponseAsync(action, response =>
            response.Request.Method == "POST" && response.Url == endpoint);
        if (!response.Ok)
            throw new InvalidOperationException($"Editor save returned HTTP {response.Status} at {endpoint}.");

        await response.FinishedAsync();
        await WaitForEditorAsync(page);
    }

    internal static async Task ExpectUnloadWarningAsync(IPage page, bool expected)
    {
        var result = await page.WaitForFunctionAsync(
            """
            expected => {
                const event = new Event('beforeunload', { cancelable: true });
                const canceled = !window.dispatchEvent(event);
                return canceled === expected;
            }
            """, expected);
        await result.DisposeAsync();
    }

    internal static async Task ReloadAsync(IPage page)
    {
        await page.ReloadAsync();
        await WaitForEditorAsync(page);
    }

    internal static async Task WaitForEditorAsync(IPage page)
    {
        var status = page.Locator("#save-status:is([data-state=saved], [data-state=error], [data-state=readonly], [data-state=read-only])");
        await status.WaitForAsync();
        if (await status.GetAttributeAsync("data-state") != "saved")
            throw new InvalidOperationException($"The editor is not ready to edit: {await status.InnerTextAsync()}");
    }
}
