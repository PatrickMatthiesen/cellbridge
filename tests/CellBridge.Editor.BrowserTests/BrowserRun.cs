using System.Collections.Concurrent;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Microsoft.Playwright;
using static Microsoft.Playwright.Assertions;

namespace CellBridge.Editor.BrowserTests;

internal static partial class BrowserRun
{
    private static readonly ViewportSize Desktop = new() { Width = 1440, Height = 900 };
    private static readonly ViewportSize Laptop = new() { Width = 1280, Height = 720 };
    private static readonly ViewportSize Narrow = new() { Width = 390, Height = 844 };
    private static readonly Scenario[] ScenariosToRun =
    [
        new("word", "word", "docx", Scenarios.WordAsync,
            path => Validate<WordprocessingDocument>(path, WordprocessingDocument.Open, Scenarios.CheckWord)),
        new("excel", "excel", "xlsx", Scenarios.ExcelAsync,
            path => Validate<SpreadsheetDocument>(path, SpreadsheetDocument.Open, Scenarios.CheckExcel)),
        new("slides", "slides", "pptx", Scenarios.SlidesAsync,
            path => Validate<PresentationDocument>(path, PresentationDocument.Open, Scenarios.CheckSlides)),
        new("advanced-word", "word", "docx", Scenarios.AdvancedWordAsync,
            path => Validate<WordprocessingDocument>(path, WordprocessingDocument.Open, Scenarios.CheckAdvancedWord),
            Scenarios.CreateAdvancedWord),
        new("word-pagination", "word", "docx", Scenarios.WordPaginationAsync,
            path => Validate<WordprocessingDocument>(path, WordprocessingDocument.Open, Scenarios.CheckWordPagination),
            Scenarios.CreateWordPagination),
        new("advanced-excel", "excel", "xlsx", Scenarios.AdvancedExcelAsync,
            path => Validate<SpreadsheetDocument>(path, SpreadsheetDocument.Open, Scenarios.CheckAdvancedExcel),
            Scenarios.CreateAdvancedExcel),
        new("advanced-slides", "slides", "pptx", Scenarios.AdvancedSlidesAsync,
            path => Validate<PresentationDocument>(path, PresentationDocument.Open, Scenarios.CheckAdvancedSlides),
            Scenarios.CreateAdvancedSlides),
    ];

    internal static async Task WriteFixturesAsync(string directory, CancellationToken cancellationToken)
    {
        foreach (var scenario in ScenariosToRun)
        {
            if (scenario.CreateFixture is { } create)
            {
                cancellationToken.ThrowIfCancellationRequested();
                await File.WriteAllBytesAsync(Path.Combine(directory, scenario.FileName), create(), cancellationToken);
            }
        }
    }

    public static async Task<int> RunAsync(Uri library, string login, string password, string? filter,
        string evidenceDirectory, CancellationToken shutdown)
    {
        using var playwright = await Playwright.CreateAsync();
        await using var browser = await playwright.Chromium.LaunchAsync(new() { Headless = true });
        var options = new BrowserNewContextOptions
        {
            // Program checks that this disposable host has a loopback origin.
            IgnoreHTTPSErrors = true,
            ViewportSize = Desktop,
            AcceptDownloads = true,
        };
        // Reuse authentication, but isolate each scenario's ribbon and theme preferences.
        await using (var loginContext = await browser.NewContextAsync(options))
        {
            loginContext.SetDefaultTimeout(15_000);
            await SignInAsync(loginContext, library, login, password);
            options.StorageState = await loginContext.StorageStateAsync();
        }

        Directory.CreateDirectory(evidenceDirectory);
        Console.WriteLine($"Evidence directory {evidenceDirectory}");
        var failed = false;
        foreach (var scenario in ScenariosToRun.Where(scenario => filter is null || scenario.Format == filter))
        {
            shutdown.ThrowIfCancellationRequested();
            await using var context = await browser.NewContextAsync(options);
            context.SetDefaultTimeout(15_000);
            var page = await context.NewPageAsync();
            var failures = new PageFailures(page);
            Console.WriteLine($"Running {scenario.Name}.");
            try
            {
                await RunScenarioAsync(page, library, scenario, evidenceDirectory, failures);
            }
            catch (Exception exception)
            {
                await RecordFailureAsync(page, failures, exception, Path.Combine(evidenceDirectory, scenario.Name));
            }
            finally
            {
                await page.CloseAsync();
            }

            if (failures.Report(scenario.Name))
                failed = true;
            else
                Console.WriteLine($"Passed {scenario.Name}.");
        }

        shutdown.ThrowIfCancellationRequested();
        return failed ? 1 : 0;
    }

    private static async Task SignInAsync(IBrowserContext context, Uri library, string login, string password)
    {
        var page = await context.NewPageAsync();
        var failures = new PageFailures(page);
        try
        {
            await page.GotoAsync(library.AbsoluteUri);
            await page.Locator("#login").FillAsync(login);
            await page.Locator("#password").FillAsync(password);
            await page.GetByRole(AriaRole.Button, new() { Name = "Sign in", Exact = true }).ClickAsync();
            await page.GetByRole(AriaRole.Button, new() { Name = "Sign out", Exact = true }).WaitForAsync();
        }
        catch (Exception exception)
        {
            failures.Record(exception.Message);
        }
        finally
        {
            await page.CloseAsync();
        }

        if (failures.Report("Sign-in"))
            throw new InvalidOperationException("The browser reported a sign-in error.");
    }

    private static async Task RunScenarioAsync(IPage page, Uri library, Scenario scenario, string evidenceDirectory,
        PageFailures failures)
    {
        var card = page.GetByRole(AriaRole.Article).Filter(new()
        {
            Has = page.GetByRole(AriaRole.Heading, new() { Name = scenario.FileName, Exact = true })
        });
        var listing = new Uri(library, "?search=" + Uri.EscapeDataString(scenario.FileName));
        await page.GotoAsync(scenario.CreateFixture is null ? library.AbsoluteUri : listing.AbsoluteUri);
        if (scenario.CreateFixture is null)
        {
            await page.Locator("summary").Filter(new() { HasText = "New document" }).ClickAsync();
            await page.GetByLabel("File type", new() { Exact = true }).SelectOptionAsync(scenario.Extension);
            await page.GetByLabel("Name", new() { Exact = true }).FillAsync(scenario.DocumentName);
            await page.GetByRole(AriaRole.Button, new() { Name = "Create document", Exact = true }).ClickAsync();
        }
        var checkChrome = scenario.CreateFixture is null;
        var checkSlideNavigation = !checkChrome && scenario.Format == "slides";
        if (checkChrome || checkSlideNavigation)
            await page.SetViewportSizeAsync(Laptop.Width, Laptop.Height);
        await card.GetByRole(AriaRole.Link, new() { Name = "Edit in browser", Exact = true }).ClickAsync();
        await Scenarios.WaitForEditorAsync(page);

        var toolbar = Scenarios.Toolbar(page);
        var editor = scenario.Format == "excel" ? "workbook" : scenario.Format;
        await Expect(toolbar).ToHaveAttributeAsync("data-editor", editor);
        var prefix = Path.Combine(evidenceDirectory, scenario.Name);

        if (checkChrome)
        {
            try
            {
                await CheckEditorChromeAsync(page, scenario.Format);
                await page.SetViewportSizeAsync(Desktop.Width, Desktop.Height);
                await Scenarios.ReloadAsync(page);
            }
            catch (Exception exception)
            {
                // Continue the edit and export checks after recording the toolbar failure.
                await RecordFailureAsync(page, failures, exception, prefix + "-toolbar");
                await page.SetViewportSizeAsync(Desktop.Width, Desktop.Height);
                await Scenarios.ReloadAsync(page);
            }
        }
        else if (checkSlideNavigation)
        {
            await CheckSlideNavigationAsync(page);
            await page.SetViewportSizeAsync(Desktop.Width, Desktop.Height);
            await Scenarios.ReloadAsync(page);
        }

        await scenario.Edit(page);
        await Scenarios.WaitForEditorAsync(page);
        await page.SetViewportSizeAsync(Desktop.Width, Desktop.Height);
        await page.ScreenshotAsync(new() { Path = prefix + "-desktop.png", Animations = ScreenshotAnimations.Disabled });
        await page.SetViewportSizeAsync(Narrow.Width, Narrow.Height);
        await page.ScreenshotAsync(new() { Path = prefix + "-narrow.png", Animations = ScreenshotAnimations.Disabled });

        await page.SetViewportSizeAsync(Desktop.Width, Desktop.Height);
        await page.GotoAsync(listing.AbsoluteUri);
        var link = card.GetByRole(AriaRole.Link, new() { Name = "Download", Exact = true });
        var href = await link.GetAttributeAsync("href")
            ?? throw new InvalidOperationException($"The library download link for {scenario.FileName} has no URL.");
        failures.DownloadUrl = new Uri(library, href).AbsoluteUri;
        var download = await page.RunAndWaitForDownloadAsync(() => link.ClickAsync());
        var path = Path.Combine(evidenceDirectory, scenario.FileName);
        await download.SaveAsAsync(path);
        scenario.CheckPackage(path);
    }

    private static async Task RecordFailureAsync(IPage page, PageFailures failures, Exception exception, string prefix)
    {
        failures.Record(exception.ToString());
        try
        {
            await page.ScreenshotAsync(new()
            {
                Path = prefix + "-failure.png",
                Animations = ScreenshotAnimations.Disabled,
                Timeout = 3_000,
            });
        }
        catch (PlaywrightException screenshotError)
        {
            failures.Record($"Could not capture the failure screenshot: {screenshotError.Message}");
        }
    }

    private static async Task CheckSkipLinkAsync(IPage page, string name, string target)
    {
        var skip = page.GetByRole(AriaRole.Link, new() { Name = name, Exact = true });
        await page.Keyboard.PressAsync("Tab");
        await Expect(skip).ToBeFocusedAsync();
        await Expect(skip).ToBeInViewportAsync(new() { Ratio = 1 });
        await page.Keyboard.PressAsync("Enter");
        await Expect(page.Locator(target)).ToBeFocusedAsync();
    }

    private static async Task CheckChromeWidthAsync(IPage page)
    {
        await Expect(page.Locator(".editor-toolbar")).ToBeVisibleAsync();
        // The toolbar's ResizeObserver updates scroll buttons after viewport changes.
        await page.EvaluateAsync("() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))");
        var overflow = await page.Locator(".masthead, .editor-toolbar, .slide-status, #word-status-bar, .workbook-footer, .status-bar").EvaluateAllAsync<string[]>(
            """
            sections => sections.flatMap(section => {
                const bounds = section.getBoundingClientRect();
                const left = Math.max(0, bounds.left);
                const right = Math.min(document.documentElement.clientWidth, bounds.right);
                const overflow = [];
                const strip = section.querySelector('.editor-toolstrip');
                if (strip && window.innerWidth >= 1280 && document.body.dataset.ribbonLayout === 'classic' &&
                    strip.scrollWidth > strip.clientWidth + 1)
                    overflow.push(`Classic ribbon (${strip.scrollWidth}px of ${strip.clientWidth}px)`);
                if (strip && document.body.dataset.ribbonLayout === 'single-line' && strip.clientHeight > 50)
                    overflow.push(`Single-line ribbon is ${strip.clientHeight}px high`);
                if (section.scrollWidth > section.clientWidth + 1)
                    overflow.push(`${section.className} (${section.scrollWidth}px of ${section.clientWidth}px)`);
                for (const control of section.querySelectorAll('a[href], button, input, select, textarea, summary')) {
                    // The Word style strip scrolls independently inside the ribbon.
                    const gallery = control.closest('#word-style-gallery:not([data-expanded])');
                    const rect = (gallery ?? control).getBoundingClientRect();
                    if (!rect.width || !rect.height || getComputedStyle(control).visibility !== 'visible') continue;
                    if (rect.left >= left - 1 && rect.right <= right + 1) continue;
                    const scroller = control.closest('.editor-toolstrip, .editor-tab-list');
                    if (scroller) {
                        const overflowX = getComputedStyle(scroller).overflowX;
                        if (overflowX === 'auto' || overflowX === 'scroll') {
                            const clip = scroller.getBoundingClientRect();
                            const start = rect.left - clip.left + scroller.scrollLeft;
                            if (clip.left >= left - 1 && clip.right <= right + 1 && rect.width <= scroller.clientWidth &&
                                start >= -1 && start + rect.width <= scroller.scrollWidth + 1) continue;
                        }
                    }
                    overflow.push(control.id || control.getAttribute('aria-label') || control.textContent.trim());
                }
                return overflow;
            })
            """);
        if (overflow.Length > 0)
            throw new InvalidOperationException($"Editor controls overflow horizontally at {page.ViewportSize?.Width}px: {string.Join(", ", overflow)}.");
    }

    private static async Task CheckSlideNavigationAsync(IPage page)
    {
        await CheckChromeWidthAsync(page);
        var next = page.GetByRole(AriaRole.Button, new() { Name = "Next slide", Exact = true });
        var zoom = page.GetByRole(AriaRole.Combobox, new() { Name = "Slide zoom", Exact = true });
        var slides = page.Locator("#thumbnails > button");
        await Expect(slides.First).ToHaveAttributeAsync("aria-current", "true");
        await Expect(next).ToBeInViewportAsync(new() { Ratio = 1 });
        await next.ClickAsync();
        await Expect(slides.Nth(1)).ToHaveAttributeAsync("aria-current", "true");

        await Expect(zoom).ToBeInViewportAsync(new() { Ratio = 1 });
        var canvas = page.Locator("#canvas");
        var width = await canvas.EvaluateAsync<double>("slide => slide.getBoundingClientRect().width");
        await zoom.SelectOptionAsync(new SelectOptionValue { Label = "125%" });
        if (await canvas.EvaluateAsync<double>("slide => slide.getBoundingClientRect().width") <= width)
            throw new InvalidOperationException("Zooming to 125% did not enlarge the slide.");
        await page.Locator("#zoom-slider").FillAsync("118");
        await Expect(zoom).ToHaveValueAsync("1.18");
        await page.Locator("#zoom-fit").ClickAsync();
        await Expect(zoom).ToHaveValueAsync("1");
        if (Math.Abs(await canvas.EvaluateAsync<double>("slide => slide.getBoundingClientRect().width") - width) > 1)
            throw new InvalidOperationException("Fit did not restore the slide to its original width.");
    }

    private static void Validate<T>(string path, Func<string, bool, T> open, Action<T> check) where T : OpenXmlPackage
    {
        using var package = open(path, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(package).ToArray();
        if (errors.Length > 0)
        {
            var details = errors.Select(error => $"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}");
            throw new InvalidOperationException($"Open XML validation failed for {path}.{Environment.NewLine}{string.Join(Environment.NewLine, details)}");
        }

        check(package);
    }

    private sealed record Scenario(string Name, string Format, string Extension, Func<IPage, Task> Edit,
        Action<string> CheckPackage, Func<byte[]>? CreateFixture = null)
    {
        public string DocumentName => $"browser-authoring-{Name}";
        public string FileName => $"{DocumentName}.{Extension}";
    }

    private sealed class PageFailures
    {
        private readonly ConcurrentQueue<string> errors = new();
        public string? DownloadUrl { get; set; }

        public PageFailures(IPage page)
        {
            page.PageError += (_, error) => Record($"JavaScript error: {error}");
            page.Crash += (_, _) => Record("Chromium page crashed.");
            page.Response += (_, response) =>
            {
                if (response.Status >= 400)
                    Record($"HTTP {response.Status} for {response.Request.Method} {response.Url}");
            };
            page.RequestFailed += (_, request) =>
            {
                if (request.Failure == "net::ERR_ABORTED" && IsExpectedAbort(request))
                    return;

                Record($"{request.Failure} for {request.Method} {request.Url}");
            };
        }

        public void Record(string message) => errors.Enqueue(message);

        private bool IsExpectedAbort(IRequest request)
        {
            // Chromium treats the download as an aborted navigation.
            if (request.Url == DownloadUrl)
                return true;

            var path = new Uri(request.Url).AbsolutePath;
            // The editors cancel presence requests on navigation. Excel also cancels stale previews.
            return request.Method == "POST" && path.StartsWith("/api/", StringComparison.Ordinal) &&
                (path.EndsWith("/presence", StringComparison.Ordinal) ||
                 path.StartsWith("/api/workbooks/", StringComparison.Ordinal) && path.EndsWith("/preview", StringComparison.Ordinal));
        }

        public bool Report(string stage)
        {
            var messages = errors.ToArray();
            foreach (var message in messages)
                Console.Error.WriteLine($"{stage} failed: {message}");
            return messages.Length > 0;
        }
    }
}
