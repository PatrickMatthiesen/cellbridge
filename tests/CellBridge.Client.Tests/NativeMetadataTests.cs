using System.Net;
using System.Net.Http.Json;
using CellBridge.Client.Excel;
using CellBridge.Client.Word;

namespace CellBridge.Client.Tests;

public sealed class NativeMetadataTests
{
    private static readonly Uri Origin = new("https://client.test/");
    private static readonly WordTrackedChange Change = new("insert:8", 2, "insert", "Draft", "Author", null, 0, 5, true);

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public async Task WordRefreshesDeniedPermissionsAtTheSameVersion(bool documentAllowed, bool targetAllowed)
    {
        int gets = 0, posts = 0;
        using var client = new NativeWordReviewClient(Origin, handler: new Respond((request, _) =>
        {
            if (request.Method == HttpMethod.Get)
                return Task.FromResult(++gets == 1
                    ? Review("old", documentAllowed, targetAllowed)
                    : Review("fresh", true, true));

            posts++;
            Assert.Equal("fresh", Assert.Single(request.Headers.GetValues(NativeEditorHttp.CsrfHeader)));
            return Task.FromResult(Json(new { version = "saved", canReview = true, revisions = Array.Empty<WordTrackedChange>() }));
        }));
        var review = client.ForDocument(Guid.NewGuid());
        var listed = await review.ListAsync();
        Assert.Equal(documentAllowed, listed.CanReview);
        Assert.Equal(targetAllowed, Assert.Single(listed.Revisions!).CanReview);
        var result = await review.DecideAsync(listed.Version!, Change.Source, Change.Id, WordReviewDecision.Accept);
        Assert.Equal(WordReviewStatus.Success, result.Status);
        Assert.Equal(2, gets);
        Assert.Equal(1, posts);
    }

    [Theory]
    [InlineData(HttpStatusCode.OK)]
    [InlineData(HttpStatusCode.BadRequest)]
    [InlineData(HttpStatusCode.Forbidden)]
    public async Task LateWordListCannotReuseTokenAfterOtherSessionChangesIdentity(HttpStatusCode status)
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        int gets = 0;
        using var client = new NativeDocumentClient(Origin, handler: new Respond(async (request, ct) =>
        {
            if (request.RequestUri!.AbsolutePath.Contains("/workbooks/", StringComparison.Ordinal))
            {
                if (request.Method == HttpMethod.Get)
                    return Json(new { version = "v1", canEdit = true, csrfToken = "initial" });
                if (status != HttpStatusCode.OK)
                    return new(status);
                var response = Json(new { status = "success", version = "v1", canEdit = true });
                response.Headers.Add("Set-Cookie", "session=rotated");
                return response;
            }
            if (request.Method == HttpMethod.Get)
            {
                if (++gets != 1)
                    return Review("fresh", true, true);
                started.SetResult();
                await release.Task.WaitAsync(ct);
                return Review("stale", true, true);
            }
            Assert.Equal("fresh", Assert.Single(request.Headers.GetValues(NativeEditorHttp.CsrfHeader)));
            return Json(new { version = "saved", canReview = true, revisions = Array.Empty<WordTrackedChange>() });
        }));

        var review = client.ForWordReview(Guid.NewGuid());
        var pending = review.ListAsync(timeout.Token);
        await started.Task.WaitAsync(timeout.Token);
        var workbook = client.ForWorkbook(Guid.NewGuid());
        var result = await workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets), timeout.Token);
        release.SetResult();
        Assert.Equal(status == HttpStatusCode.OK, result.Status == ExcelDocumentStatus.Success);
        var listed = await pending;
        var saved = await review.DecideAsync(listed.Version!, Change.Source, Change.Id, WordReviewDecision.Accept, timeout.Token);
        Assert.Equal(WordReviewStatus.Success, saved.Status);
        Assert.Equal(2, gets);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task LateWorkbookResponseCannotOverwriteNewerSuccessOrRepopulateAfterConflict(bool conflict)
    {
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(10));
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var release = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        int gets = 0, posts = 0;
        using var client = new NativeDocumentClient(Origin, handler: new Respond(async (request, ct) =>
        {
            if (request.Method == HttpMethod.Get)
                return Json(new { version = "v1", canEdit = true, csrfToken = $"token-{++gets}" });
            var token = Assert.Single(request.Headers.GetValues(NativeEditorHttp.CsrfHeader));
            switch (++posts)
            {
                case 1:
                    started.SetResult();
                    await release.Task.WaitAsync(ct);
                    break;
                case 2 when conflict:
                    return new(HttpStatusCode.Conflict);
                case 3:
                    Assert.Equal(conflict ? "token-3" : "token-2", token);
                    break;
            }
            return Json(new { status = "success", version = "v1", canEdit = true });
        }));

        var workbook = client.ForWorkbook(Guid.NewGuid());
        Task<ExcelDocumentResult> ReadAsync() => workbook.ExecuteAsync(new(ExcelDocumentOperation.ListSheets), timeout.Token);
        var pending = ReadAsync();
        await started.Task.WaitAsync(timeout.Token);
        var next = await ReadAsync();
        release.SetResult();
        Assert.Equal(conflict ? ExcelDocumentStatus.Conflict : ExcelDocumentStatus.Success, next.Status);
        Assert.Equal(ExcelDocumentStatus.Success, (await pending).Status);
        Assert.Equal(ExcelDocumentStatus.Success, (await ReadAsync()).Status);
        Assert.Equal(conflict ? 3 : 2, gets);
    }

    private static HttpResponseMessage Review(string csrfToken, bool canReview, bool targetAllowed) =>
        Json(new { version = "v1", canReview, csrfToken, revisions = new[] { Change with { CanReview = targetAllowed } } });

    private static HttpResponseMessage Json(object value) =>
        new(HttpStatusCode.OK) { Content = JsonContent.Create(value) };

    private sealed class Respond(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> send) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            send(request, cancellationToken);
    }
}
