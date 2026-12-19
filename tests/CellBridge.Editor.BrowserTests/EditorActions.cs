using Microsoft.Playwright;

namespace CellBridge.Editor.BrowserTests;

internal static partial class Scenarios
{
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
