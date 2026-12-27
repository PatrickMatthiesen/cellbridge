using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Client.Word;

namespace CellBridge.Client.Tests;

public sealed class NativeDocumentClientTests
{
    private static readonly Uri Origin = new("https://cellbridge.example");
    private static readonly Guid DocumentId = Guid.Parse("cc1d6885-ffd1-4f66-9a9b-99d8d1d93d13");

    [Fact]
    public async Task WorkbookReadsWithCsrfAndPostsAnUnmodifiedVersionAndTypedBatch()
    {
        int posts = 0;
        using var client = new NativeDocumentClient(Origin, "/demo", "/editors", new Respond(async (request, ct) =>
        {
            Assert.Equal(new Uri(Origin, $"/demo/editors/api/workbooks/{DocumentId:D}/operations"), request.RequestUri);
            Assert.Null(request.Headers.Authorization);
            if (request.Method == HttpMethod.Get)
                return Snapshot("observed-version");

            var body = await ReadCommandAsync(request, ct);
            if (++posts == 1)
            {
                Assert.Equal("listSheets", body.GetProperty("operation").GetString());
                return Json(HttpStatusCode.OK, new
                {
                    status = "success", version = "observed-version", canEdit = true,
                    sheets = new[] { new { sheetId = 3, name = "Data" } },
                });
            }

            Assert.Equal("setCells", body.GetProperty("operation").GetString());
            Assert.Equal("observed-version", body.GetProperty("version").GetString());
            var sheets = body.GetProperty("sheets");
            Assert.Equal(2, sheets.GetArrayLength());
            Assert.Equal(3, sheets[0].GetProperty("sheetId").GetInt32());
            Assert.Equal(4, sheets[1].GetProperty("sheetId").GetInt32());
            var value = sheets[0].GetProperty("edits")[0].GetProperty("value");
            Assert.Equal("number", value.GetProperty("type").GetString());
            Assert.Equal("42", value.GetProperty("rawValue").GetString());
            return Json(HttpStatusCode.OK, new { status = "success", version = "saved-version", canEdit = true });
        }));
        var workbook = client.ForWorkbook(new Uri(Origin, $"/demo/editors/workbooks/{DocumentId:D}").ToString());

        var list = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        Assert.Equal(ExcelDocumentStatus.Success, list.Status);
        Assert.True(list.CanEdit);
        Assert.Equal(new ExcelSheet(3, "Data"), Assert.Single(list.Sheets!));

        var saved = await workbook.ExecuteAsync(new(ExcelDocumentOperation.SetCells, list.Version, Sheets:
        [
            new(3, [new("B2", ExcelCellValue.Number(42))]),
            new(4, [new("A1", ExcelCellValue.Boolean(true))]),
        ]));
        Assert.Equal(ExcelDocumentStatus.Success, saved.Status);
        Assert.Equal("saved-version", saved.Version);
        Assert.Equal(2, posts);
    }

    [Fact]
    public async Task ReadAndWriteReuseTheTokenButAlwaysCheckTheReturnedVersion()
    {
        int gets = 0, posts = 0;
        using var client = new NativeDocumentClient(Origin, handler: new Respond(async (request, ct) =>
        {
            if (request.Method == HttpMethod.Get)
                return Snapshot(++gets == 1 ? "one" : "peer");

            var body = await ReadCommandAsync(request, ct);
            posts++;
            if (posts == 2)
            {
                Assert.Equal("one", body.GetProperty("version").GetString());
                return Json(HttpStatusCode.OK, new { status = "success", version = "two", canEdit = true });
            }
            return Json(HttpStatusCode.OK, new { status = "success", version = posts == 1 ? "one" : "peer", canEdit = true });
        }));
        var workbook = client.ForWorkbook(DocumentId);
        var first = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        var saved = await workbook.ExecuteAsync(new(ExcelDocumentOperation.AddSheet, first.Version, SheetName: "Draft"));
        Assert.Equal("two", saved.Version);
        var stale = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets, saved.Version));
        Assert.Equal(ExcelDocumentStatus.Conflict, stale.Status);
        Assert.Equal("peer", stale.Version);
        Assert.Equal(1, gets);
        Assert.Equal(3, posts);

        var fresh = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        Assert.Equal("peer", fresh.Version);
        Assert.Equal(2, gets);
        Assert.Equal(4, posts);
    }

    [Fact]
    public async Task RepeatedReadOnlyOperationsFetchLiveResultsWithoutRepeatingMetadata()
    {
        int gets = 0, posts = 0;
        using var client = new NativeDocumentClient(Origin, handler: new Respond(async (request, ct) =>
        {
            if (request.Method == HttpMethod.Get)
            {
                gets++;
                return Snapshot("one", canEdit: false);
            }
            await ReadCommandAsync(request, ct);
            return Json(HttpStatusCode.OK, new { status = "success", version = ++posts == 1 ? "one" : "two", canEdit = false });
        }));
        var presentation = client.ForPresentation(DocumentId);
        Assert.Equal("one", (await presentation.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides))).Version);
        Assert.Equal("two", (await presentation.ExecuteAsync(new(PowerPointDocumentOperation.ListSlides))).Version);
        Assert.Equal(1, gets);
        Assert.Equal(2, posts);
    }

    [Fact]
    public async Task NewSignInInvalidatesAllBoundSessionsIncludingWord()
    {
        var origin = new Uri("http://127.0.0.1:8080");
        int account = 0, workbookGets = 0, reviewGets = 0;
        using var client = new NativeDocumentClient(origin, handler: new Respond((request, _) =>
        {
            var path = request.RequestUri!.AbsolutePath;
            if (path == "/auth/login")
            {
                if (request.Method == HttpMethod.Get)
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = new StringContent("""<input name="__RequestVerificationToken" value="login">"""),
                    });
                account++;
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.Found)
                {
                    Headers = { Location = new Uri("/auth/complete", UriKind.Relative) },
                });
            }
            if (path == "/auth/complete")
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { RequestMessage = request });
            if (path == $"/api/word/{DocumentId:D}/revisions")
            {
                Assert.Equal(HttpMethod.Get, request.Method);
                reviewGets++;
                return Task.FromResult(Json(HttpStatusCode.OK, new
                {
                    version = "one", canReview = account == 1, csrfToken = $"word-{account}",
                    revisions = new[] { new WordTrackedChange("id", 1, "insert", "draft", "author", null, 0, 5, true) },
                }));
            }
            if (request.Method == HttpMethod.Get)
            {
                workbookGets++;
                return Task.FromResult(Json(HttpStatusCode.OK, new { version = "one", canEdit = true, csrfToken = $"token-{account}" }));
            }
            Assert.Equal($"token-{account}", Assert.Single(request.Headers.GetValues("X-CellBridge-CSRF")));
            return Task.FromResult(Json(HttpStatusCode.OK, new { status = "success", version = "one", canEdit = true }));
        }));
        var workbook = client.ForWorkbook(DocumentId);
        var review = client.ForWordReview($"{origin}word/{DocumentId:D}");
        await client.SignInAsync("first", "test");
        Assert.Equal("one", (await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets))).Version);
        Assert.True((await review.ListAsync()).CanReview);
        await client.SignInAsync("second", "test");
        Assert.Equal("one", (await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets))).Version);
        Assert.Equal(WordReviewStatus.Unsupported, (await review.DecideAsync("one", 1, "id", WordReviewDecision.Accept)).Status);
        Assert.Equal(2, workbookGets);
        Assert.Equal(2, reviewGets);
    }

    [Theory]
    [InlineData(HttpStatusCode.BadRequest)]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.Conflict)]
    [InlineData(HttpStatusCode.BadGateway)]
    public async Task RejectedWriteDropsCachedTokenWithoutReplay(HttpStatusCode code)
    {
        int gets = 0, posts = 0;
        using var client = new NativeDocumentClient(Origin, handler: new Respond((request, _) =>
        {
            if (request.Method == HttpMethod.Get)
                return Task.FromResult(Json(HttpStatusCode.OK, new { version = "one", canEdit = true, csrfToken = $"token-{++gets}" }));
            Assert.Equal($"token-{gets}", Assert.Single(request.Headers.GetValues("X-CellBridge-CSRF")));
            if (++posts == 2)
                return Task.FromResult(Json(code, new { error = "secret-server-message" }));
            return Task.FromResult(Json(HttpStatusCode.OK, new { status = "success", version = "one", canEdit = true }));
        }));
        var workbook = client.ForWorkbook(DocumentId);
        await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        var failed = await workbook.ExecuteAsync(new(ExcelDocumentOperation.AddSheet, "one", SheetName: "Draft"));
        Assert.NotEqual(ExcelDocumentStatus.Success, failed.Status);
        Assert.DoesNotContain("secret-server-message", failed.Message);
        Assert.Equal(1, gets);
        Assert.Equal(2, posts);
        Assert.Equal("one", (await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets))).Version);
        Assert.Equal(2, gets);
        Assert.Equal(3, posts);
    }

    [Fact]
    public async Task OversizedMetadataStopsBeforePosting()
    {
        using var client = new NativeDocumentClient(Origin, handler: new Respond((request, _) =>
        {
            Assert.Equal(HttpMethod.Get, request.Method);
            return Task.FromResult(Snapshot(new string('x', 64 * 1024)));
        }));
        var result = await client.ForWorkbook(DocumentId).ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        Assert.Equal(ExcelDocumentStatus.RequestFailed, result.Status);
        Assert.Contains("size limit", result.Message);
    }

    [Fact]
    public async Task SignInCannotChangeTheAccountBetweenMetadataAndPost()
    {
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        using var client = new NativeDocumentClient(Origin, handler: new Respond(async (request, ct) =>
        {
            if (request.Method == HttpMethod.Get)
            {
                entered.SetResult();
                await release.Task.WaitAsync(ct);
                return Snapshot("one");
            }
            await ReadCommandAsync(request, ct);
            return Json(HttpStatusCode.OK, new { status = "success", version = "two", canEdit = true });
        }));
        var write = client.ForWorkbook(DocumentId).ExecuteAsync(
            new(ExcelDocumentOperation.AddSheet, "one", SheetName: "Draft"), timeout.Token);
        await entered.Task.WaitAsync(timeout.Token);
        try
        {
            await Assert.ThrowsAsync<InvalidOperationException>(() => client.SignInAsync("other", "test", timeout.Token));
        }
        finally
        {
            release.TrySetResult();
        }
        Assert.Equal("two", (await write).Version);
    }

    [Fact]
    public async Task CookieRotationRequiresNewMetadata()
    {
        int gets = 0;
        using var client = new NativeDocumentClient(Origin, handler: new Respond((request, _) =>
        {
            if (request.Method == HttpMethod.Get)
            {
                gets++;
                return Task.FromResult(Snapshot("one"));
            }
            var result = Json(HttpStatusCode.OK, new { status = "success", version = "one", canEdit = true });
            result.Headers.Add("Set-Cookie", "session=next");
            return Task.FromResult(result);
        }));
        var workbook = client.ForWorkbook(DocumentId);
        await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        Assert.Equal(2, gets);
    }

    [Fact]
    public async Task PresentationChecksVersionAndWritePermissionBeforePost()
    {
        var canEdit = true;
        using var client = new NativeDocumentClient(Origin, "", "", new Respond((request, _) =>
        {
            Assert.Equal(HttpMethod.Get, request.Method);
            Assert.Equal($"/api/slides/{DocumentId:D}/operations", request.RequestUri!.AbsolutePath);
            return Task.FromResult(Snapshot("Current", canEdit));
        }));
        var presentation = client.ForPresentation(DocumentId);

        var stale = await presentation.ExecuteAsync(new(PowerPointDocumentOperation.DeleteSlide, "current", SlideId: 256));
        Assert.Equal(PowerPointDocumentStatus.Conflict, stale.Status);
        Assert.Equal("Current", stale.Version);

        canEdit = false;
        var denied = await presentation.ExecuteAsync(new(PowerPointDocumentOperation.DeleteSlide, "Current", SlideId: 256));
        Assert.Equal(PowerPointDocumentStatus.AccessDenied, denied.Status);
        Assert.False(denied.CanEdit);
    }

    [Fact]
    public async Task PresentationAllowsReadOnlyAccessAndPreservesTypedServerFailures()
    {
        using var client = new NativeDocumentClient(Origin, "", "", new Respond(async (request, ct) =>
        {
            if (request.Method == HttpMethod.Get)
                return Snapshot("initial", canEdit: false);
            var body = await ReadCommandAsync(request, ct);
            Assert.Equal("readSlide", body.GetProperty("operation").GetString());
            return Json(HttpStatusCode.OK, new { status = "notFound", version = "initial", canEdit = false });
        }));

        var result = await client.ForPresentation(DocumentId).ExecuteAsync(new(PowerPointDocumentOperation.ReadSlide, SlideId: 256));

        Assert.Equal(PowerPointDocumentStatus.NotFound, result.Status);
        Assert.Equal("initial", result.Version);
        Assert.False(result.CanEdit);
    }

    [Theory]
    [InlineData(HttpStatusCode.Conflict, PowerPointDocumentStatus.Conflict)]
    [InlineData(HttpStatusCode.Locked, PowerPointDocumentStatus.Conflict)]
    [InlineData(HttpStatusCode.Forbidden, PowerPointDocumentStatus.AccessDenied)]
    [InlineData(HttpStatusCode.NotFound, PowerPointDocumentStatus.NotFound)]
    [InlineData(HttpStatusCode.UnsupportedMediaType, PowerPointDocumentStatus.Unsupported)]
    [InlineData(HttpStatusCode.ServiceUnavailable, PowerPointDocumentStatus.OutcomeUnknown)]
    public async Task PresentationMapsHttpFailuresAfterPreflight(HttpStatusCode code, PowerPointDocumentStatus expected)
    {
        int posts = 0;
        using var client = new NativeDocumentClient(Origin, "", "", new Respond(async (request, ct) =>
        {
            if (request.Method == HttpMethod.Get)
                return Snapshot("initial");
            posts++;
            var body = await ReadCommandAsync(request, ct);
            Assert.Equal("setSlideNotes", body.GetProperty("operation").GetString());
            Assert.Equal("initial", body.GetProperty("version").GetString());
            Assert.Equal(256, body.GetProperty("slideId").GetInt32());
            Assert.Equal("Draft", body.GetProperty("text").GetString());
            return Json(code, new { error = "An operation failure." });
        }));

        var result = await client.ForPresentation(DocumentId).ExecuteAsync(
            new(PowerPointDocumentOperation.SetSlideNotes, "initial", SlideId: 256, Text: "Draft"));

        Assert.Equal(expected, result.Status);
        Assert.Equal(1, posts);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("""{"version":"saved"}""")]
    [InlineData("""{"status":0,"version":"saved"}""")]
    public async Task WorkbookDoesNotReplayAnAmbiguousWrite(string? responseBody)
    {
        int writes = 0;
        using var client = new NativeDocumentClient(Origin, "", "", new Respond(async (request, ct) =>
        {
            var version = writes == 0 ? "initial" : "saved";
            if (request.Method == HttpMethod.Get)
                return Snapshot(version);

            var body = await ReadCommandAsync(request, ct);
            if (body.GetProperty("operation").GetString() == "listSheets")
                return Json(HttpStatusCode.OK, new { status = "success", version, sheets = Array.Empty<ExcelSheet>() });

            writes++;
            if (responseBody is null)
                throw new HttpRequestException("The response was lost.");
            return new(HttpStatusCode.OK) { Content = new StringContent(responseBody, Encoding.UTF8, "application/json") };
        }));
        var workbook = client.ForWorkbook(DocumentId);

        var result = await workbook.ExecuteAsync(new(ExcelDocumentOperation.AddSheet, "initial", SheetName: "Draft"));
        Assert.Equal(ExcelDocumentStatus.OutcomeUnknown, result.Status);
        var next = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets));
        Assert.Equal(ExcelDocumentStatus.Success, next.Status);
        Assert.Equal("saved", next.Version);
        Assert.Equal(1, writes);
    }

    [Fact]
    public async Task InvalidCommandAndUnsafeEditorUrlsNeverReachTheServer()
    {
        using var client = new NativeDocumentClient(Origin, "/demo", "/editors",
            new Respond((_, _) => throw new InvalidOperationException("Unexpected HTTP request.")));

        Assert.Throws<ArgumentException>(() => client.ForWorkbook($"https://other.example/demo/editors/workbooks/{DocumentId:D}"));
        Assert.Throws<ArgumentException>(() => client.ForWorkbook($"https://cellbridge.example/demo/editors/slides/{DocumentId:D}"));
        Assert.Throws<ArgumentException>(() => client.ForPresentation(Guid.Empty));
        var result = await client.ForWorkbook(DocumentId).ExecuteAsync(new(ExcelDocumentOperation.AddSheet, SheetName: "Draft"));
        Assert.Equal(ExcelDocumentStatus.InvalidCommand, result.Status);
    }

    private static async Task<JsonElement> ReadCommandAsync(HttpRequestMessage request, CancellationToken ct)
    {
        Assert.Equal(HttpMethod.Post, request.Method);
        Assert.Equal("csrf-token", Assert.Single(request.Headers.GetValues("X-CellBridge-CSRF")));
        return await request.Content!.ReadFromJsonAsync<JsonElement>(ct);
    }

    private static HttpResponseMessage Snapshot(string version, bool canEdit = true) =>
        Json(HttpStatusCode.OK, new { version, canEdit, csrfToken = "csrf-token" });

    private static HttpResponseMessage Json(HttpStatusCode status, object payload) =>
        new(status) { Content = JsonContent.Create(payload) };

    private sealed class Respond(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> send) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            send(request, cancellationToken);
    }
}
