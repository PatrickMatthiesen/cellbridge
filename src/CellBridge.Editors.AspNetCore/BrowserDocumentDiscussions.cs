using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.WebUtilities;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const int DiscussionBodyLimit = 16 * 1024;
    private const int DiscussionTextLimit = 2000;
    private const int DiscussionThreadLimit = 40;
    private const int DiscussionReplyLimit = 23;
    private const int DiscussionNoticeLimit = 200;
    private const int DiscussionCandidateLimit = 64;
    private const int DiscussionMentionLimit = 8;
    private const int DiscussionInboxLimit = 100;
    private const int DiscussionNameLimit = 128;
    private const int DiscussionSubjectLimit = 1024;
    private static readonly EditorDiscussionSnapshot EmptyDiscussion = new(0, [], []);
    private static readonly JsonSerializerOptions DiscussionJson = new(JsonSerializerOptions.Web)
    {
        AllowDuplicateProperties = false,
        MaxDepth = 8,
        PropertyNameCaseInsensitive = false,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
    };

    internal static void MapBrowserDiscussions(this IEndpointRouteBuilder app, CellBridgeEditorOptions options)
    {
        if (options.EnableWord) app.MapBrowserDiscussion("word", ".docx");
        if (options.EnableWorkbook) app.MapBrowserDiscussion("workbooks", ".xlsx");
        if (options.EnableSlides) app.MapBrowserDiscussion("slides", ".pptx");
    }

    internal static void MapBrowserDiscussion(this IEndpointRouteBuilder app, string section, string extension)
    {
        var route = new DiscussionRoute(section, new("discussion", extension, "", DiscussionBodyLimit, "16 KiB", ""));
        app.MapPost(route.Pattern,
            (Guid id, HttpContext context, CellBridgeDocumentService documents, IAntiforgery antiforgery,
                IEditorDiscussionStore store) => RunDiscussionAsync(context, id, route, documents, antiforgery, store))
            .WithMetadata(route)
            .RequireAuthorization();
    }

    private static async Task<IResult> RunDiscussionAsync(HttpContext context, Guid id, DiscussionRoute route,
        CellBridgeDocumentService documents, IAntiforgery antiforgery, IEditorDiscussionStore store)
    {
        try
        {
            var actor = CellBridgeActor.FromPrincipal(context.User);
            if (actor is null) return Results.Unauthorized();
            if (actor.Identity.Subject.Length > DiscussionSubjectLimit) return Results.StatusCode(403);
            var ct = context.RequestAborted;
            var (command, error) = await ReadJsonCommandAsync<DiscussionCommand>(
                context, antiforgery, route.Format, DiscussionJson, "Send the discussion request as JSON.");
            if (error is not null) return error;
            if (command is null) return InvalidDiscussion();
            var head = await documents.GetDocumentMetadataAsync(id, actor, ct);
            if (head.IsDeleted || head.ReplacedBy is not null) return Results.NotFound();
            if (route.CheckFormat(head) is { } wrongFormat) return wrongFormat;
            var key = DiscussionKey(head);

            if (command.Action == "inbox")
                return await ReadDiscussionInboxAsync(context, actor, key, route, documents, store, ct);

            var snapshot = await store.ReadAsync(key, ct) ?? EmptyDiscussion;
            head = await RecheckDiscussionAsync(documents, actor, key, ct);
            if (route.CheckFormat(head) is { } changedFormat) return changedFormat;
            var access = await RequireFreshDiscussionAccessAsync(documents, actor, head, DocumentAccess.Read, ct);

            if (command.Action == "readNotice")
                return await ReadNoticeAsync(store, key, snapshot, actor, command.Notice, RecheckReadAsync, ct);

            var policy = context.RequestServices.GetService<IEditorDiscussionReaderPolicy>();
            var canPost = await CanPostDiscussionAsync(head, actor, access, policy, ct);
            var directory = context.RequestServices.GetService<IEditorDiscussionDirectory>();
            if (command.Action == "read")
            {
                var canWrite = access.HasFlag(DocumentAccess.Write);
                var candidates = canPost ? await DiscussionCandidatesAsync(documents, head, actor, directory, ct) : [];
                var reviewers = canWrite && !route.IsNote ? await EligibleReviewersAsync(documents, head, actor, candidates, policy, ct) : [];
                var hadPostReadIo = !documents.UsesStoredGrants ||
                    (!canWrite && policy is not null) ||
                    (canPost && directory is not null) ||
                    (canWrite && !route.IsNote && policy is not null && candidates.Length > 0);
                DocumentHead latest;
                DocumentAccess currentAccess;
                if (hadPostReadIo)
                {
                    latest = await RecheckDiscussionAsync(documents, actor, key, ct);
                    currentAccess = await RequireFreshDiscussionAccessAsync(documents, actor, latest, DocumentAccess.Read, ct);
                    if (!SameDiscussionAuthority(head, latest) || access != currentAccess ||
                        canPost != await CanPostDiscussionAsync(latest, actor, currentAccess, policy, ct))
                        return DiscussionConflict();
                }
                else
                {
                    latest = head;
                    currentAccess = access;
                }
                var documentVersion = Version(latest.Package);
                return Results.Json(new
                {
                    snapshot.Version,
                    canPost,
                    canWrite,
                    documentVersion,
                    documentRevision = latest.Package.RevisionNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    recipients = candidates.Select(candidate => new { id = CandidateId(candidate.Subject), name = candidate.DisplayName }),
                    reviewRecipients = reviewers.Select(candidate => new { id = CandidateId(candidate.Subject), name = candidate.DisplayName }),
                    reviewRequests = route.IsNote ? Array.Empty<object>() : ReviewRequestsView(snapshot, documentVersion, actor, canPost),
                    threads = snapshot.Threads.Select(thread => new
                    {
                        thread.Id, thread.Anchor, thread.Messages, thread.Resolved,
                        suggestion = route.IsNote ? null : SuggestionView(thread, documentVersion),
                        assignedTo = thread.Assignee?.Name,
                        assignee = thread.Assignee is { } person && candidates.Any(candidate => candidate.Subject == person.Subject)
                            ? CandidateId(person.Subject) : null,
                    }),
                }, DiscussionJson);
            }

            var reviewAction = command.Action is "requestReview" or "approve" or "requestChanges" or
                "acceptSuggestion" or "dismissSuggestion";
            if (route.IsNote && (reviewAction || command.Action == "propose")) return InvalidDiscussion();
            if (!canPost) return Error(403, "You do not have permission to post to this discussion.");
            if (command.Version != snapshot.Version) return DiscussionConflict();
            if (reviewAction)
                return await ChangeReviewAsync(command, context, actor, head, snapshot, access, documents, directory, policy, store, ct);
            return await ChangeDiscussionAsync(command, context, actor, head, route, snapshot, documents, directory, policy, store, ct);

            async ValueTask RecheckReadAsync(CancellationToken token)
            {
                var current = await RecheckDiscussionAsync(documents, actor, key, token);
                if (route.CheckFormat(current) is not null) throw new KeyNotFoundException();
                await RequireFreshDiscussionAccessAsync(documents, actor, current, DocumentAccess.Read, token);
            }
        }
        catch (DiscussionChangedException change)
        {
            return change.AnchorChanged ? DiscussionAnchorConflict() : DiscussionConflict();
        }
        catch (ReviewRevisionChangedException)
        {
            return ReviewRevisionConflict();
        }
        catch (DiscussionRecipientException)
        {
            return RecipientUnavailable();
        }
        catch (Exception exception) when (exception is JsonException or AntiforgeryValidationException or BadHttpRequestException)
        {
            if (exception is BadHttpRequestException { StatusCode: 413 }) return RequestTooLarge(route.Format);
            return Error(400, "The discussion request or request token is invalid.");
        }
        catch (Exception exception) when (exception is UnauthorizedAccessException or
            HttpRequestException { StatusCode: System.Net.HttpStatusCode.Forbidden })
        {
            return Error(403, "You do not have access to this discussion.");
        }
        catch (KeyNotFoundException)
        {
            return Results.NotFound();
        }
        catch (Exception exception) when (exception is InvalidDataException or DecoderFallbackException)
        {
            return Error(422, "The browser cannot validate the selected discussion location.");
        }
        catch (Exception exception) when (exception is IOException or CryptographicException or StorageUnavailableException)
        {
            return Error(503, "Discussion storage is temporarily unavailable.");
        }
        catch (Exception exception) when (exception is not OperationCanceledException || !context.RequestAborted.IsCancellationRequested)
        {
            Logger(context).LogError("A browser discussion operation failed.");
            return Error(500, "The discussion request failed.");
        }
        finally
        {
            context.Response.Headers.CacheControl = "private, no-store";
        }
    }

    private static async Task<IResult> ChangeDiscussionAsync(DiscussionCommand command, HttpContext context,
        CellBridgeActor actor, DocumentHead head, DiscussionRoute route, EditorDiscussionSnapshot snapshot,
        CellBridgeDocumentService documents, IEditorDiscussionDirectory? directory, IEditorDiscussionReaderPolicy? policy,
        IEditorDiscussionStore store, CancellationToken ct)
    {
        var creating = command.Action is "create" or "propose";
        var posting = creating || command.Action == "reply";
        var assigning = command.Action == "assign";
        if (command.Review is not null || !posting && !assigning && command.Action is not ("resolve" or "reopen"))
            return InvalidDiscussion();
        if (creating ? command.Thread is not null : command.Anchor is not null || command.DocumentVersion is not null)
            return InvalidDiscussion();
        if (!posting && (command.Text is not null || command.Mentions is not null) ||
            !creating && !assigning && command.Assignee is not null) return InvalidDiscussion();
        if (posting && (command.Text is not { Length: > 0 and <= DiscussionTextLimit } || string.IsNullOrWhiteSpace(command.Text)))
            return Error(400, $"Enter a discussion message of up to {DiscussionTextLimit} characters.");
        if (command.Mentions is { } requestedMentions &&
            (requestedMentions.Length > DiscussionMentionLimit || requestedMentions.Any(id => !ValidCandidateId(id)) ||
                requestedMentions.Distinct(StringComparer.Ordinal).Count() != requestedMentions.Length) ||
            command.Assignee is { } requestedAssignment && !ValidCandidateId(requestedAssignment))
            return InvalidDiscussion();

        var threads = snapshot.Threads.ToList();
        var index = -1;
        EditorDiscussionThread thread;
        if (creating)
        {
            if (threads.Count >= DiscussionThreadLimit) return DiscussionFull();
            if (command.DocumentVersion is not { Length: 43 } || command.Anchor is null) return InvalidDiscussion();
            if (command.DocumentVersion != Version(head.Package)) return DiscussionAnchorConflict();
            EditorDiscussionAnchor? anchor;
            if (route.IsNote)
            {
                var (note, _, noteError) = await BrowserNoteEndpoints.ReadContentAsync(documents, head.ResourceId, actor, null, ct);
                if (note is null) return noteError!;
                if (note.Package != head.Package || DiscussionKey(note.Current) != DiscussionKey(head))
                    return DiscussionAnchorConflict();
                anchor = NoteAnchor(command.Anchor, command.DocumentVersion, note.Package.RevisionNumber, note.Text);
            }
            else
            {
                if (CheckDocument(head, route.Format) is { } packageError) return packageError;
                await using var opened = await documents.OpenDocumentAsync(new DocumentIdentity.Resource(head.ResourceId), null, actor, ct);
                if (opened.Package != head.Package || DiscussionKey(opened.Current) != DiscussionKey(head))
                    return DiscussionAnchorConflict();
                anchor = MakeDiscussionAnchor(command.Anchor, command.DocumentVersion, opened.Package.RevisionNumber,
                    route.Format.Extension, opened.Content);
            }
            if (anchor is null) return Error(422, "Select a supported location in this document.");
            thread = new(Guid.NewGuid(), anchor, []) { Suggestion = command.Action == "propose" ? new() : null };
        }
        else
        {
            index = threads.FindIndex(thread => thread.Id == command.Thread);
            if (index < 0) return Results.NotFound();
            thread = threads[index];
            if (command.Action == "resolve" && thread.Resolved || command.Action == "reopen" && !thread.Resolved ||
                thread.Resolved && (posting || assigning)) return DiscussionConflict();
            if (posting && thread.Messages.Length > DiscussionReplyLimit) return DiscussionFull();
        }

        var candidates = command.Mentions is { Length: > 0 } || command.Assignee is not null
            ? await DiscussionCandidatesAsync(documents, head, actor, directory, ct) : [];
        var mentioned = new List<SubjectIdentity>();
        foreach (var id in command.Mentions ?? [])
        {
            if (candidates.FirstOrDefault(candidate => CandidateId(candidate.Subject) == id) is not { } person)
                return RecipientUnavailable();
            mentioned.Add(person);
        }
        var assignee = candidates.FirstOrDefault(candidate => CandidateId(candidate.Subject) == command.Assignee);
        if (command.Assignee is not null && assignee is null) return RecipientUnavailable();

        var key = DiscussionKey(head);
        var now = (context.RequestServices.GetService<TimeProvider>() ?? TimeProvider.System).GetUtcNow();
        var notices = snapshot.Notices.ToList();
        if (posting)
        {
            thread = thread with { Messages = [.. thread.Messages,
                new(DiscussionName(actor.Identity.DisplayName), command.Text!.Trim(), now,
                    mentioned.Select(person => person.DisplayName).ToArray())] };
            foreach (var person in mentioned) Notify(person.Subject, "mention");
        }

        if (assigning || creating)
        {
            if (assignee is not null && assignee.Subject != thread.Assignee?.Subject)
                Notify(assignee.Subject, "assignment");
            thread = thread with { Assignee = assignee is null ? null : new(assignee.Subject, assignee.DisplayName) };
        }
        if (command.Action is "resolve" or "reopen") thread = thread with { Resolved = command.Action == "resolve" };
        if (creating) threads.Add(thread);
        else threads[index] = thread;

        if (!TrimDiscussionNotices(notices)) return DiscussionFull();
        return DiscussionResult(await store.TryCommitAsync(key, snapshot.Version,
            snapshot with { Version = checked(snapshot.Version + 1), Threads = [.. threads], Notices = [.. notices] },
            RecheckPostAsync, ct), thread.Id);

        async ValueTask RecheckPostAsync(CancellationToken token)
        {
            var latest = await RecheckDiscussionAsync(documents, actor, key, token);
            var access = await RequireFreshDiscussionAccessAsync(documents, actor, latest, DocumentAccess.Read, token);
            if (!await CanPostDiscussionAsync(latest, actor, access, policy, token)) throw new UnauthorizedAccessException();
            if (!SameDiscussionAuthority(head, latest)) throw new DiscussionChangedException();
            if (creating && latest.Package != head.Package) throw new DiscussionChangedException(anchorChanged: true);

            if (mentioned.Count == 0 && assignee is null) return;
            var current = await DiscussionCandidatesAsync(documents, latest, actor, directory, token);
            var authorized = current.Select(person => person.Subject).ToHashSet(StringComparer.Ordinal);
            if (mentioned.Any(person => !authorized.Contains(person.Subject)) ||
                assignee is not null && !authorized.Contains(assignee.Subject))
                throw new DiscussionRecipientException();
            var afterDirectory = await RecheckDiscussionAsync(documents, actor, key, token);
            if (!SameDiscussionAuthority(latest, afterDirectory)) throw new DiscussionChangedException();
            if (creating && afterDirectory.Package != latest.Package) throw new DiscussionChangedException(anchorChanged: true);
            access = await RequireFreshDiscussionAccessAsync(documents, actor, afterDirectory, DocumentAccess.Read, token);
            if (!await CanPostDiscussionAsync(afterDirectory, actor, access, policy, token)) throw new UnauthorizedAccessException();
        }

        void Notify(string subject, string kind)
        {
            if (subject == actor.Identity.Subject) return;
            notices.RemoveAll(notice => notice.Subject == subject && notice.ThreadId == thread.Id && notice.Kind == kind);
            notices.Add(new(Guid.NewGuid(), thread.Id, subject, kind, now));
        }
    }

    private static bool TrimDiscussionNotices(List<EditorDiscussionNotice> notices)
    {
        while (notices.Count > DiscussionNoticeLimit)
        {
            var oldestRead = notices.FindIndex(notice => notice.Read);
            if (oldestRead < 0) return false;
            notices.RemoveAt(oldestRead);
        }
        return true;
    }

    private static async Task<IResult> ReadNoticeAsync(IEditorDiscussionStore store, EditorDiscussionKey key,
        EditorDiscussionSnapshot snapshot, CellBridgeActor actor, Guid? id,
        Func<CancellationToken, ValueTask> recheck, CancellationToken ct)
    {
        var index = Array.FindIndex(snapshot.Notices, notice => notice.Id == id && notice.Subject == actor.Identity.Subject);
        if (index < 0) return Results.NotFound();
        if (snapshot.Notices[index].Read) return Results.NoContent();
        var notices = (EditorDiscussionNotice[])snapshot.Notices.Clone();
        notices[index] = notices[index] with { Read = true };
        var next = snapshot with { Version = checked(snapshot.Version + 1), Notices = notices };
        return DiscussionResult(await store.TryCommitAsync(key, snapshot.Version, next, recheck, ct));
    }

    private static async Task<IResult> ReadDiscussionInboxAsync(HttpContext context, CellBridgeActor actor, EditorDiscussionKey source,
        DiscussionRoute sourceRoute, CellBridgeDocumentService documents, IEditorDiscussionStore store, CancellationToken ct)
    {
        var requestPath = context.Request.Path.Value!;
        var mount = context.Request.PathBase.Add(new PathString(requestPath[..requestPath.LastIndexOf("/api/", StringComparison.OrdinalIgnoreCase)]));
        // Include only sibling editor routes, regardless of which mapping registered first.
        var sourcePattern = RoutePattern((RouteEndpoint)context.GetEndpoint()!);
        var mountPattern = sourcePattern[..^sourceRoute.Pattern.Length];
        var sections = context.RequestServices.GetRequiredService<EndpointDataSource>().Endpoints.OfType<RouteEndpoint>()
            .Select(endpoint => (Route: endpoint.Metadata.GetMetadata<DiscussionRoute>(), Endpoint: endpoint))
            .Where(item => item.Route is { } route && RoutePattern(item.Endpoint) == mountPattern + route.Pattern)
            .Select(item => item.Route!)
            .Distinct()
            .ToArray();
        var inbox = await store.ReadInboxAsync(actor.Identity.Subject, ct);
        var visible = new List<DiscussionInboxItem>();
        foreach (var item in inbox)
        {
            ct.ThrowIfCancellationRequested();
            DocumentHead head;
            try
            {
                head = await RecheckDiscussionAsync(documents, actor, item.Key, ct);
                await RequireFreshDiscussionAccessAsync(documents, actor, head, DocumentAccess.Read, ct);
            }
            catch (Exception exception) when (exception is KeyNotFoundException or UnauthorizedAccessException or
                HttpRequestException { StatusCode: System.Net.HttpStatusCode.Forbidden })
            {
                continue;
            }

            var extension = Path.GetExtension(head.Path);
            if (extension.Equals(".md", StringComparison.OrdinalIgnoreCase)) extension = ".txt";
            var targetRoute = sections.FirstOrDefault(route => route.Format.SupportsExtension(extension));
            if (targetRoute is null) continue;
            var route = $"/{targetRoute.Section}/{head.ResourceId:D}";
            var page = mount.Add(new PathString(route)).ToUriComponent();
            var api = mount.Add(new PathString($"/api{route}/discussions")).ToUriComponent();
            if (page.StartsWith("//", StringComparison.Ordinal) || api.StartsWith("//", StringComparison.Ordinal)) continue;
            foreach (var notice in item.Notices)
            {
                if (notice.Subject != actor.Identity.Subject || targetRoute.IsNote && notice.Kind == "reviewRequest") continue;
                var target = notice.Kind == "reviewRequest" ? "review" : "discussion";
                visible.Add(new(notice.Id, notice.Kind, notice.Read, notice.Updated, Path.GetFileName(head.Path),
                    $"{page}?{target}={notice.ThreadId:D}", api));
            }
        }
        await RecheckDiscussionAsync(documents, actor, source, ct);
        return Results.Json(new
        {
            unread = visible.Count(notice => !notice.Read),
            notices = visible.OrderBy(notice => notice.Read).ThenByDescending(notice => notice.Updated).Take(DiscussionInboxLimit),
            more = visible.Count > DiscussionInboxLimit,
        }, DiscussionJson);

        static string RoutePattern(RouteEndpoint endpoint) => "/" + endpoint.RoutePattern.RawText!.TrimStart('/');
    }

    private static async ValueTask<SubjectIdentity[]> DiscussionCandidatesAsync(CellBridgeDocumentService documents,
        DocumentHead head, CellBridgeActor actor, IEditorDiscussionDirectory? directory, CancellationToken ct)
    {
        if (directory is null) return [];
        var candidates = await directory.ListCandidatesAsync(head, actor, DiscussionCandidateLimit, ct);
        var result = new List<SubjectIdentity>(DiscussionCandidateLimit);
        foreach (var candidate in candidates.Take(DiscussionCandidateLimit).DistinctBy(candidate => candidate.Subject, StringComparer.Ordinal))
        {
            if (candidate.Subject.Length is 0 or > DiscussionSubjectLimit) continue;
            try
            {
                var person = new CellBridgeActor(candidate);
                var access = documents.UsesStoredGrants
                    ? documents.Access(person, head)
                    : await documents.GetAccessAsync(person, head, ct);
                if (access.HasFlag(DocumentAccess.Read))
                    result.Add(candidate with { DisplayName = DiscussionName(candidate.DisplayName) });
            }
            catch (Exception exception) when (exception is UnauthorizedAccessException or KeyNotFoundException or
                HttpRequestException { StatusCode: System.Net.HttpStatusCode.Forbidden })
            {
                // Directory membership does not establish access to this document.
            }
        }
        return [.. result];
    }

    private static async ValueTask<DocumentHead> RecheckDiscussionAsync(CellBridgeDocumentService documents,
        CellBridgeActor actor, EditorDiscussionKey key, CancellationToken ct)
    {
        var head = await documents.GetDocumentMetadataAsync(key.ResourceId, actor, ct);
        if (head.IsDeleted || head.ReplacedBy is not null || DiscussionKey(head) != key) throw new KeyNotFoundException();
        return head;
    }

    // Stored-grant hosts already loaded the latest grants in RecheckDiscussionAsync immediately prior.
    private static ValueTask<DocumentAccess> RequireFreshDiscussionAccessAsync(CellBridgeDocumentService documents,
        CellBridgeActor actor, DocumentHead head, DocumentAccess required, CancellationToken ct)
    {
        if (!documents.UsesStoredGrants)
            return RequireAccessAsync(documents, actor, head, required, ct);
        var access = documents.Access(actor, head);
        if (!access.HasFlag(required)) throw new UnauthorizedAccessException();
        return ValueTask.FromResult(access);
    }

    private static bool SameDiscussionAuthority(DocumentHead previous, DocumentHead current) =>
        previous.AuthorityGeneration == current.AuthorityGeneration && previous.PathKey == current.PathKey &&
        previous.Security.AuthorizationPolicy == current.Security.AuthorizationPolicy;

    private static async ValueTask<bool> CanPostDiscussionAsync(DocumentHead head, CellBridgeActor actor,
        DocumentAccess access, IEditorDiscussionReaderPolicy? policy, CancellationToken ct) =>
        access.HasFlag(DocumentAccess.Write) || policy is not null && await policy.CanPostAsync(head, actor, ct);

    private static EditorDiscussionKey DiscussionKey(DocumentHead head) => new(head.ResourceId, head.LifecycleGeneration);
    private static string CandidateId(string subject) => WebEncoders.Base64UrlEncode(SHA256.HashData(Encoding.UTF8.GetBytes(subject)));
    private static bool ValidCandidateId(string? id) => id is { Length: 43 };
    private static string DiscussionName(string value) =>
        string.IsNullOrWhiteSpace(value) ? "CellBridge user" : value[..Math.Min(value.Length, DiscussionNameLimit)].Trim();

    private static IResult DiscussionResult(EditorDiscussionCommit result, Guid? thread = null) => result switch
    {
        EditorDiscussionCommit.Saved when thread is not null => Results.Json(new { thread }, DiscussionJson),
        EditorDiscussionCommit.Saved => Results.NoContent(),
        EditorDiscussionCommit.Conflict => DiscussionConflict(),
        _ => DiscussionFull(),
    };

    private static IResult DiscussionConflict() => Error(409, "The discussion or its access changed. Refresh and try again.");
    private static IResult DiscussionAnchorConflict() => Error(409, "The document changed. Choose a location in the current revision.");
    private static IResult DiscussionFull() => Error(507, "The discussion has reached its storage limit.");
    private static IResult RecipientUnavailable() => Error(422, "A selected recipient no longer has access to this document.");
    private static IResult InvalidDiscussion() => Error(400, "The discussion request is invalid.");

    private sealed record DiscussionCommand(string? Action, long? Version, string? DocumentVersion, DiscussionLocation? Anchor,
        Guid? Thread, string? Text, string[]? Mentions, string? Assignee, Guid? Notice, Guid? Review);
    private sealed record DiscussionInboxItem(Guid Id, string Kind, bool Read, DateTimeOffset Updated,
        string Document, string Url, string Api);
    private sealed record DiscussionRoute(string Section, DocumentFormat Format)
    {
        internal string Pattern => $"/api/{Section}/{{id:guid}}/discussions";
        internal bool IsNote => Section == "notes";
        internal IResult? CheckFormat(DocumentHead head) => IsNote
            ? BrowserNoteEndpoints.CheckFormat(head) : BrowserDocumentEndpoints.CheckFormat(head, Format);
    }
    private sealed class DiscussionRecipientException : Exception;
    private sealed class DiscussionChangedException(bool anchorChanged = false) : Exception
    {
        internal bool AnchorChanged { get; } = anchorChanged;
    }
}
