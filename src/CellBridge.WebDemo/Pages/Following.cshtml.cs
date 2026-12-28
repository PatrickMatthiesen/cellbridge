using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.AspNetCore;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace CellBridge.WebDemo.Pages;

public sealed class FollowingModel(ILogger<FollowingModel> logger) : PageModel
{
    internal FollowRow[] Rows { get; private set; } = [];
    internal FollowCandidate? Candidate { get; private set; }
    internal string? Error { get; private set; }
    internal int UnreadDocuments => Rows.Count(row => row.Unread > 0);

    public Task<IActionResult> OnGetAsync(Guid? document, CancellationToken ct) =>
        RunAsync(async (follows, actor) =>
        {
            if (!ModelState.IsValid || Request.Query.ContainsKey(nameof(document)) && document is null)
                return NotFound();
            var page = await follows.ReadAsync(document, actor, ct);
            if (page is null) return NotFound();
            Rows = page.Rows;
            Candidate = page.Candidate;
            return Page();
        });

    public Task<IActionResult> OnPostFollowAsync([FromForm] string? token, CancellationToken ct) =>
        ApplyAsync(FollowAction.Follow, token, ct);

    public Task<IActionResult> OnPostUnfollowAsync([FromForm] string? token, CancellationToken ct) =>
        ApplyAsync(FollowAction.Unfollow, token, ct);

    public Task<IActionResult> OnPostMarkReadAsync([FromForm] string? token, CancellationToken ct) =>
        ApplyAsync(FollowAction.MarkRead, token, ct);

    private Task<IActionResult> ApplyAsync(FollowAction action, string? token, CancellationToken ct) =>
        RunAsync(async (follows, actor) => (await follows.ApplyAsync(action, token, actor, ct)) switch
        {
            FollowResult.Hidden => NotFound(),
            FollowResult.Invalid => BadRequest(),
            FollowResult.Full => ShowError(StatusCodes.Status409Conflict,
                $"You can follow up to {DocumentFollowStore.Limit} documents. Unfollow a document to make room."),
            _ => RedirectToPage("/Following"),
        });

    private async Task<IActionResult> RunAsync(Func<DocumentFollows, CellBridgeActor, Task<IActionResult>> run)
    {
        Response.Headers.CacheControl = "no-store";
        var actor = CellBridgeActor.FromPrincipal(User);
        if (actor is null) return Unauthorized();
        try
        {
            var follows = HttpContext.RequestServices.GetService<DocumentFollows>();
            return follows is null ? NotFound() : await run(follows, actor);
        }
        catch (Exception exception) when (exception is IOException or CryptographicException or JsonException or UnauthorizedAccessException)
        {
            logger.LogWarning(exception, "Document follow activity is unavailable.");
            return ShowError(StatusCodes.Status503ServiceUnavailable, "Followed documents are unavailable. Try again.");
        }
    }

    private IActionResult ShowError(int status, string message)
    {
        Response.StatusCode = status;
        Error = message;
        return Page();
    }
}
