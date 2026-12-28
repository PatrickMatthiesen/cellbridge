using System.Buffers;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.DataProtection;

namespace CellBridge.Editors.AspNetCore;

internal static class BrowserNoteEndpoints
{
    private const int MaxNoteBytes = 256 * 1024;
    private const int MaxRequestBytes = 6 * MaxNoteBytes + 1024; // JSON can escape a byte as six ASCII characters.
    private const int VersionPageSize = 25;
    private const DocumentAccess EditAccess = DocumentAccess.Read | DocumentAccess.Write;
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);

    public static void Map(RouteGroupBuilder routes, bool discussions)
    {
        routes.MapGet("", (HttpContext context, Guid id, CellBridgeDocumentService documents, IAntiforgery antiforgery) =>
            RunAsync(context, id, actor => ReadAsync(context, id, actor, documents, antiforgery, null, discussions)));
        routes.MapPost("", (HttpContext context, Guid id, CellBridgeDocumentService documents, IAntiforgery antiforgery) =>
            RunAsync(context, id, actor => WriteAsync(context, id, actor, documents, antiforgery, null, discussions)));
        routes.MapPost(BrowserDocumentEndpoints.DraftKeySuffix, (HttpContext context, Guid id,
            CellBridgeDocumentService documents, IAntiforgery antiforgery, IDataProtectionProvider protection) =>
            RunAsync(context, id, actor => BrowserDocumentEndpoints.DraftKeyAsync(context, id, documents, antiforgery,
                protection, actor, "note", head => CheckFormat(head) ?? (head.Package.Length > MaxNoteBytes ? TooLarge() : null),
                head => RevisionText(head.LatestRevisionNumber))));
        routes.MapGet("/versions", (HttpContext context, Guid id, CellBridgeDocumentService documents) =>
            RunAsync(context, id, actor => ListAsync(context, id, actor, documents)));
        routes.MapGet("/versions/{revision}", (HttpContext context, Guid id, string revision,
            CellBridgeDocumentService documents, IAntiforgery antiforgery) =>
            RunAsync(context, id, actor => ReadAsync(context, id, actor, documents, antiforgery, ParseRevision(revision), false)));
        routes.MapPost("/versions/{revision}/restore", (HttpContext context, Guid id, string revision,
            CellBridgeDocumentService documents, IAntiforgery antiforgery) =>
            RunAsync(context, id, actor => WriteAsync(context, id, actor, documents, antiforgery, ParseRevision(revision), discussions)));
    }

    private static async Task<IResult> ReadAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, ulong? revision, bool discussions)
    {
        var ct = context.RequestAborted;
        var (note, access, error) = await ReadContentAsync(documents, id, actor, revision, ct);
        if (note is null) return error!;
        if (!documents.UsesStoredGrants)
            access = await documents.GetAccessAsync(actor, note.Current, ct);
        if (!access.HasFlag(DocumentAccess.Read)) throw new UnauthorizedAccessException();

        var canWrite = revision is null && access.HasFlag(EditAccess);
        return Results.Json(new NoteView(Path.GetFileName(note.Current.Path), Format(note.Current), note.Text, canWrite,
            RevisionText(note.Package.RevisionNumber), GenerationText(note.Package.LifecycleGeneration), MaxNoteBytes,
            canWrite || discussions ? antiforgery.GetAndStoreTokens(context).RequestToken : null,
            discussions ? BrowserDocumentEndpoints.Version(note.Package) : null,
            canWrite ? BrowserDocumentEndpoints.DraftScope(context.Request, actor, note.Package) : null),
            JsonSerializerOptions.Web);
    }

    private static async Task<IResult> ListAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents)
    {
        var offset = 0;
        if (context.Request.Query.TryGetValue("offset", out var values) &&
            (values.Count != 1 || !int.TryParse(values[0], NumberStyles.None, CultureInfo.InvariantCulture, out offset) ||
             offset > int.MaxValue - VersionPageSize))
            return Error(400, "Send a non-negative version history offset.");

        var ct = context.RequestAborted;
        var head = await ReadHeadAsync(documents, id, actor, ct);
        if (CheckFormat(head) is { } error) return error;
        var scoped = Scope(actor, head, DocumentAccess.Read);
        var page = await documents.ListRevisionSummariesAsync(id, offset, VersionPageSize, scoped, ct);
        var latest = await ReadHeadAsync(documents, id, scoped, ct);
        if (latest.Path != head.Path || latest.LatestRevisionNumber != head.LatestRevisionNumber)
            return Conflict();

        return Results.Json(new
        {
            revision = RevisionText(head.LatestRevisionNumber),
            lifecycleGeneration = GenerationText(head.LifecycleGeneration),
            items = page.Revisions.Select(item => new
            {
                revision = RevisionText(item.RevisionNumber),
                modifiedUtc = DateTime.SpecifyKind(item.CreatedUtc, DateTimeKind.Utc),
                author = item.Author.DisplayName,
                size = item.Package.Length,
            }),
            page.NextOffset,
        }, JsonSerializerOptions.Web);
    }

    private static async Task<IResult> WriteAsync(HttpContext context, Guid id, CellBridgeActor actor,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, ulong? restoreRevision, bool discussions)
    {
        var ct = context.RequestAborted;
        var head = await ReadHeadAsync(documents, id, actor, ct);
        var scoped = Scope(actor, head, EditAccess);
        if (!(await documents.GetAccessAsync(scoped, head, ct)).HasFlag(EditAccess))
            throw new UnauthorizedAccessException();
        if (CheckFormat(head) is { } formatError) return formatError;
        if (!context.Request.HasJsonContentType())
            return Error(415, "Send the note changes as JSON.");
        if (context.Request.ContentLength > MaxRequestBytes)
            return Error(413, "The note request is too large.");

        await BrowserDocumentEndpoints.ValidateAntiforgeryAsync(context, antiforgery);
        var (command, requestError) = await ReadCommandAsync(context.Request, ct);
        if (requestError is not null) return requestError;
        if (command is null || !Guid.TryParseExact(command.OperationId, "N", out var operationId) || operationId == Guid.Empty ||
            !long.TryParse(command.LifecycleGeneration, NumberStyles.None, CultureInfo.InvariantCulture, out var generation) ||
            generation <= 0 || !TryRevision(command.Revision, out var revision))
            return Error(400, "Send the operation ID, lifecycle generation and revision.");
        if (generation != head.LifecycleGeneration) return Conflict();

        WholeFileSaveResult result;
        if (restoreRevision is { } source)
        {
            if (command.Text is not null) return Error(400, "Send only the version information when restoring a note.");
            if (source == revision) return Error(409, "This revision is already current.");

            result = await documents.RestoreNoteIfCurrentAsync(id, source, operationId, scoped, generation, revision,
                async token =>
                {
                    var (historical, _, error) = await ReadContentAsync(documents, id, scoped, source, token);
                    if (historical is null) throw new NoteRestoreRejectedException(error!);
                    return new MemoryStream(StrictUtf8.GetBytes(historical.Text), writable: false);
                }, ct);
        }
        else
        {
            if (command.Text is null) return Error(400, "Send the note text.");
            if (command.Text.Contains('\0')) return Error(422, "A note cannot contain NUL characters.");
            if (StrictUtf8.GetByteCount(command.Text) > MaxNoteBytes) return TooLarge();
            using var content = new MemoryStream(StrictUtf8.GetBytes(command.Text), writable: false);
            result = await documents.SaveWholeFileIfCurrentAsync(id, content, $"notes:save:{operationId:D}", scoped,
                generation, revision, cancellationToken: ct);
        }

        return Results.Json(new
        {
            revision = RevisionText(result.Revision.RevisionNumber),
            lifecycleGeneration = GenerationText(result.Revision.LifecycleGeneration),
            discussionVersion = discussions ? BrowserDocumentEndpoints.Version(result.Revision.Package) : null,
        }, JsonSerializerOptions.Web);
    }

    private static async Task<(NoteCommand? Command, IResult? Error)> ReadCommandAsync(HttpRequest request, CancellationToken ct)
    {
        var capacity = (int)(request.ContentLength ?? MaxRequestBytes) + 1;
        var buffer = ArrayPool<byte>.Shared.Rent(request.ContentLength.HasValue ? capacity : Math.Min(capacity, 8192));
        try
        {
            var length = 0;
            while (true)
            {
                var available = Math.Min(capacity, buffer.Length) - length;
                var read = await request.Body.ReadAtLeastAsync(buffer.AsMemory(length, available), available, false, ct);
                length += read;
                if (read < available || length == capacity) break;

                var expanded = ArrayPool<byte>.Shared.Rent(Math.Min(capacity, buffer.Length * 2));
                buffer.AsSpan(0, length).CopyTo(expanded);
                ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
                buffer = expanded;
            }
            if (length > MaxRequestBytes) return (null, Error(413, "The note request is too large."));
            if (request.ContentLength is long expected && length != expected)
                return (null, Error(400, "The note request length is invalid."));

            var body = buffer.AsSpan(0, length);
            _ = StrictUtf8.GetCharCount(body);
            return (JsonSerializer.Deserialize<NoteCommand>(body, JsonSerializerOptions.Web), null);
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    internal sealed record NoteContent(DocumentHead Current, DocumentPackage Package, string Text);

    internal static async ValueTask<(NoteContent? Note, DocumentAccess Access, IResult? Error)> ReadContentAsync(
        CellBridgeDocumentService documents, Guid id, CellBridgeActor actor, ulong? revision, CancellationToken ct)
    {
        IResult? error = null;
        int length = 0;
        string? text = null;
        var (download, access) = await documents.OpenDocumentIfAsync(new DocumentIdentity.Resource(id), revision,
            actor, (head, package, _) =>
            {
                error = CheckFormat(head) ?? (package.Length > MaxNoteBytes ? TooLarge() : null);
                if (error is not null) return false;
                length = checked((int)package.Length);
                return true;
            }, ct, prepareTransfer: async (stream, token) =>
            {
                // Finish all storage reads before the final access and lifecycle check.
                var bytes = new byte[length];
                await stream.ReadExactlyAsync(bytes, token);
                text = StrictUtf8.GetString(bytes);
            }, includeZipIndex: false);
        if (download is null) return (null, access, error);
        await using (download)
            return (new(download.Current, download.Package, text!), access, null);
    }

    internal static async ValueTask<DocumentHead> ReadHeadAsync(CellBridgeDocumentService documents, Guid id,
        CellBridgeActor actor, CancellationToken ct) =>
        await documents.GetDocumentMetadataAsync(id, actor, ct);

    private static CellBridgeActor Scope(CellBridgeActor actor, DocumentHead head, DocumentAccess access) =>
        actor with { AccessLimit = new(head.ResourceId, access & (actor.AccessLimit?.Access ?? EditAccess))
        {
            LifecycleGeneration = head.LifecycleGeneration,
        } };

    internal static IResult? CheckFormat(DocumentHead head) =>
        Format(head) is null ? Error(415, "Open a .md or .txt file in Notes.") : null;

    private static string? Format(DocumentHead head) => Path.GetExtension(head.Path).ToLowerInvariant() switch
    {
        ".md" => "markdown",
        ".txt" => "text",
        _ => null,
    };

    private static ulong ParseRevision(string value) =>
        TryRevision(value, out var revision) ? revision : throw new KeyNotFoundException();

    private static bool TryRevision(string? value, out ulong revision) =>
        ulong.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out revision) && revision > 0;

    private static string RevisionText(ulong revision) => revision.ToString(CultureInfo.InvariantCulture);
    private static string GenerationText(long generation) => generation.ToString(CultureInfo.InvariantCulture);

    internal static async Task<IResult> RunAsync(HttpContext context, Guid id, Func<CellBridgeActor, Task<IResult>> action)
    {
        try
        {
            return CellBridgeActor.FromPrincipal(context.User) is { } actor
                ? await action(actor) : Error(401, "Sign in to open this note.");
        }
        catch (UnauthorizedAccessException) { return Error(403, "You do not have permission for this note operation."); }
        catch (KeyNotFoundException) { return Error(404, "The note or revision could not be found."); }
        catch (AntiforgeryValidationException) { return Error(400, "The note request token is missing or invalid."); }
        catch (JsonException) { return Error(400, "The note changes contain invalid JSON."); }
        catch (DecoderFallbackException) { return Error(422, "The note and its changes must use valid UTF-8."); }
        catch (EncoderFallbackException) { return Error(422, "The note changes contain invalid characters."); }
        catch (BadHttpRequestException e) { return Error(e.StatusCode, "The note request body is invalid."); }
        catch (NoteRestoreRejectedException e) { return e.Result; }
        catch (WholeFileSaveConflictException) { return Conflict(); }
        catch (DocumentOperationLockException) { return Error(423, "Another session has the note locked."); }
        catch (StorageQuotaExceededException) { return Error(507, "The note exceeds the document storage limit."); }
        catch (StorageUnavailableException) { return Error(503, "Note storage is temporarily unavailable."); }
        catch (Exception exception) when (exception is not OperationCanceledException || !context.RequestAborted.IsCancellationRequested)
        {
            context.RequestServices.GetRequiredService<ILoggerFactory>().CreateLogger(typeof(BrowserNoteEndpoints))
                .LogError(exception, "Browser note operation failed for {ResourceId}.", id);
            return Error(500, "The note operation failed.");
        }
        finally
        {
            context.Response.Headers.CacheControl = "private, no-store";
            context.Response.Headers.XContentTypeOptions = "nosniff";
        }
    }

    private static IResult Conflict() => Error(409, "The note changed. Keep a copy of your edits before reopening it.");
    private static IResult TooLarge() => Error(413, "The note exceeds the 256 KiB browser limit.");
    private static IResult Error(int status, string message) =>
        Results.Json(new { error = message }, JsonSerializerOptions.Web, statusCode: status);

    private sealed record NoteView(string Name, string? Format, string Text, bool CanWrite, string Revision,
        string LifecycleGeneration, int MaxBytes, string? CsrfToken, string? DiscussionVersion,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? DraftScope);
    private sealed record NoteCommand(string? OperationId, string? LifecycleGeneration, string? Revision, string? Text);

    private sealed class NoteRestoreRejectedException(IResult result) : Exception
    {
        public IResult Result { get; } = result;
    }
}
