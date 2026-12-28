using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace CellBridge.WebDemo.Pages;

public sealed class NotesModel(DocumentWorkspace workspace, CellBridgeDocumentService service,
    IDataProtectionProvider protection, ILogger<NotesModel> logger) : PageModel
{
    [BindProperty(SupportsGet = true)] public string? Search { get; set; }
    [BindProperty(SupportsGet = true)] public string? Tag { get; set; }
    [BindProperty(SupportsGet = true)] public Guid? Backlinks { get; set; }
    [BindProperty(SupportsGet = true)] public string? Cursor { get; set; }
    [TempData] public string? NoteCreateError { get; set; }

    internal IReadOnlyList<NoteResult> Notes { get; private set; } = [];
    internal string? NextCursor { get; private set; }
    internal string? TargetName { get; private set; }
    internal string? Error { get; private set; }
    internal bool CanCreate { get; private set; }

    public async Task<IActionResult> OnGetAsync(CancellationToken ct)
    {
        Response.Headers.CacheControl = "private, no-store";
        Response.Headers["Referrer-Policy"] = "no-referrer";
        Response.Headers.ContentSecurityPolicy =
            "default-src 'self'; base-uri 'none'; form-action 'self'; frame-ancestors 'self'";

        var actor = CellBridgeActor.FromPrincipal(User);
        if (actor is null) return Unauthorized();
        CanCreate = actor.CanCreate;
        Search = Search?.Trim();
        Tag = Tag?.Trim().ToLowerInvariant();
        if (Tag?.StartsWith('#') == true) Tag = Tag[1..];
        if (Search?.Length > 120 || Tag is { Length: > 0 } && !NoteDiscovery.TagValue().IsMatch(Tag))
            return ShowError(400, "Use up to 120 characters for search and a tag such as #project-alpha.");
        Search = string.IsNullOrEmpty(Search) ? null : Search;
        Tag = string.IsNullOrEmpty(Tag) ? null : Tag;
        if (Request.Query.ContainsKey(nameof(Backlinks)) && (Backlinks is null || Backlinks == Guid.Empty))
            return ShowError(404, "This note is unavailable.");

        var protector = protection.CreateProtector("CellBridge.WebDemo.Notes.v1", actor.Identity.Subject,
            Search ?? "", Tag ?? "", Backlinks?.ToString("N") ?? "").ToTimeLimitedDataProtector();
        DocumentCatalogKey? after = null;
        if (Cursor is not null)
        {
            try
            {
                var key = protector.Unprotect(Cursor);
                if (key.Length <= 32 || !Guid.TryParseExact(key.AsSpan(0, 32), "N", out var id))
                    return InvalidCursor();
                after = new(key[32..], id);
            }
            catch (CryptographicException) { return InvalidCursor(); }
        }

        try
        {
            if (Backlinks is { } id && await ReadTargetNameAsync(id, actor, ct) is null)
                return ShowError(404, "This note is unavailable.");

            var (notes, next) = await NoteDiscovery.ReadWindowAsync(service, actor, after, Search, Tag, Backlinks, ct);
            if (Backlinks is { } target)
            {
                TargetName = await ReadTargetNameAsync(target, actor, ct);
                if (TargetName is null) return ShowError(404, "This note is unavailable.");
            }
            Notes = notes;
            if (next is not null)
                NextCursor = protector.Protect($"{next.ResourceId:N}{next.PathKey}", TimeSpan.FromHours(1));
            return Page();
        }
        catch (IOException exception)
        {
            logger.LogWarning(exception, "Unable to search the notes library.");
            return ShowError(503, "Notes are temporarily unavailable. Try again.");
        }
    }

    private async Task<string?> ReadTargetNameAsync(Guid id, CellBridgeActor actor, CancellationToken ct)
    {
        var target = await workspace.FindAsync(id, actor, ct);
        return target is not null && NoteDiscovery.IsNote(target.Path) ? target.Name : null;
    }

    private IActionResult InvalidCursor() =>
        ShowError(400, "This page link is invalid or expired. Start again from the first page.");

    private IActionResult ShowError(int status, string message)
    {
        Response.StatusCode = status;
        Error = message;
        return Page();
    }
}
