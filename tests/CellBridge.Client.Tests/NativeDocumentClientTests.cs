using System.Net;
using System.Net.Http.Json;
using System.Text;
using System.Text.Json;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;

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
