using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserDocumentEndpoints
{
    private const int ReviewRequestLimit = 40;

    private static object? SuggestionView(EditorDiscussionThread thread, string version) =>
        thread.Suggestion is not { } suggestion ? null : new
        {
            state = suggestion.Outcome switch
            {
                EditorSuggestionOutcome.Accepted => "accepted",
                EditorSuggestionOutcome.Dismissed => "dismissed",
                _ => "pending",
            },
            suggestion.DecidedBy, suggestion.DecidedAt,
            obsolete = thread.Anchor.Version != version,
        };

    private static object ReviewRequestsView(EditorDiscussionSnapshot snapshot, string version, CellBridgeActor actor, bool canPost) =>
        snapshot.ReviewRequests.Reverse().Select((request, index) => new
        {
            request.Id, request.Version,
            revision = request.Revision.ToString(System.Globalization.CultureInfo.InvariantCulture),
            request.RequestedBy, request.Created,
            reviewer = request.Reviewer?.Name,
            state = request.Decision?.Outcome switch
            {
                EditorReviewOutcome.Approved => "approved",
                EditorReviewOutcome.ChangesRequested => "changesRequested",
                _ => "pending",
            },
            decidedBy = request.Decision?.Author,
            decidedAt = request.Decision?.Created,
            obsolete = request.Version != version,
            superseded = index != 0 && request.Version == version,
            canDecide = index == 0 && request.Version == version && request.Decision is null &&
                canPost && IsReviewer(request, actor),
        });

    private static bool IsReviewer(EditorReviewRequest request, CellBridgeActor actor) =>
        request.RequesterSubject != actor.Identity.Subject &&
        (request.Reviewer is null || request.Reviewer.Subject == actor.Identity.Subject);

    private static async ValueTask<SubjectIdentity[]> EligibleReviewersAsync(CellBridgeDocumentService documents,
        DocumentHead head, CellBridgeActor requester, SubjectIdentity[] candidates, IEditorDiscussionReaderPolicy? policy,
        CancellationToken ct)
    {
        var reviewers = new List<SubjectIdentity>();
        foreach (var person in candidates)
        {
            if (person.Subject == requester.Identity.Subject) continue;
            try
            {
                var actor = new CellBridgeActor(person);
                var access = documents.UsesStoredGrants
                    ? documents.Access(actor, head)
                    : await documents.GetAccessAsync(actor, head, ct);
                if (access.HasFlag(DocumentAccess.Read) && await CanPostDiscussionAsync(head, actor, access, policy, ct))
                    reviewers.Add(person);
            }
            catch (Exception exception) when (exception is UnauthorizedAccessException or KeyNotFoundException or
                HttpRequestException { StatusCode: System.Net.HttpStatusCode.Forbidden })
            {
                // The candidate may have lost access since the discussion directory was read.
            }
        }
        return [.. reviewers];
    }

    private static async Task<IResult> ChangeReviewAsync(DiscussionCommand command, HttpContext context, CellBridgeActor actor,
        DocumentHead head, EditorDiscussionSnapshot snapshot, DocumentAccess access, CellBridgeDocumentService documents,
        IEditorDiscussionDirectory? directory, IEditorDiscussionReaderPolicy? policy, IEditorDiscussionStore store, CancellationToken ct)
    {
        var requesting = command.Action == "requestReview";
        var deciding = command.Action is "approve" or "requestChanges";
        var decidingSuggestion = command.Action is "acceptSuggestion" or "dismissSuggestion";
        if (!deciding && !access.HasFlag(DocumentAccess.Write))
            return Error(403, "You need document write access to manage review.");
        if (command.DocumentVersion is not { Length: 43 } || command.Anchor is not null || command.Notice is not null ||
            command.Text is not null || command.Mentions is not null ||
            command.Assignee is not null && (!requesting || !ValidCandidateId(command.Assignee)) ||
            deciding != command.Review.HasValue || decidingSuggestion != command.Thread.HasValue)
            return InvalidDiscussion();
        if (command.DocumentVersion != Version(head.Package)) return ReviewRevisionConflict();

        var name = DiscussionName(actor.Identity.DisplayName);
        var now = (context.RequestServices.GetService<TimeProvider>() ?? TimeProvider.System).GetUtcNow();
        var key = DiscussionKey(head);
        var next = snapshot with { Version = checked(snapshot.Version + 1) };
        SubjectIdentity? reviewer = null;
        Guid? reviewId = null, threadId = null;
        if (requesting)
        {
            if (snapshot.ReviewRequests.Length >= ReviewRequestLimit) return DiscussionFull();
            if (command.Assignee is { } id)
            {
                reviewer = await FindReviewerAsync(head, id, ct);
                if (reviewer is null) return RecipientUnavailable();
            }
            var request = new EditorReviewRequest(Guid.NewGuid(), command.DocumentVersion, head.Package.RevisionNumber,
                name, actor.Identity.Subject, now, reviewer is null ? null : new(reviewer.Subject, reviewer.DisplayName));
            reviewId = request.Id;
            next = next with { ReviewRequests = [.. snapshot.ReviewRequests, request] };
            if (reviewer is not null)
            {
                var notices = snapshot.Notices.ToList();
                notices.Add(new(Guid.NewGuid(), request.Id, reviewer.Subject, "reviewRequest", now));
                if (!TrimDiscussionNotices(notices)) return DiscussionFull();
                next = next with { Notices = [.. notices] };
            }
        }
        else if (deciding)
        {
            var index = Array.FindIndex(snapshot.ReviewRequests, request => request.Id == command.Review);
            if (index < 0) return Results.NotFound();
            var request = snapshot.ReviewRequests[index];
            if (!IsReviewer(request, actor)) return Error(403, "This review must be completed by an eligible reviewer.");
            if (request.Version != command.DocumentVersion) return ReviewRevisionConflict();
            if (index != snapshot.ReviewRequests.Length - 1 || request.Decision is not null) return DiscussionConflict();
            var decision = command.Action == "approve" ? EditorReviewOutcome.Approved : EditorReviewOutcome.ChangesRequested;
            var requests = (EditorReviewRequest[])snapshot.ReviewRequests.Clone();
            requests[index] = request with { Decision = new(decision, name, now) };
            next = next with { ReviewRequests = requests };
            reviewId = request.Id;
        }
        else
        {
            var index = Array.FindIndex(snapshot.Threads, thread => thread.Id == command.Thread);
            if (index < 0 || snapshot.Threads[index].Suggestion is not { } suggestion) return Results.NotFound();
            var thread = snapshot.Threads[index];
            if (thread.Anchor.Version != command.DocumentVersion) return ReviewRevisionConflict();
            if (suggestion.Outcome is not null) return DiscussionConflict();
            var outcome = command.Action == "acceptSuggestion" ? EditorSuggestionOutcome.Accepted : EditorSuggestionOutcome.Dismissed;
            var threads = (EditorDiscussionThread[])snapshot.Threads.Clone();
            threads[index] = thread with { Suggestion = new(outcome, name, now) };
            next = next with { Threads = threads };
            threadId = thread.Id;
        }

        var result = await store.TryCommitAsync(key, snapshot.Version, next, AuthorizeCommitAsync, ct);
        return result == EditorDiscussionCommit.Saved && reviewId is not null
            ? Results.Json(new { review = reviewId }, DiscussionJson)
            : DiscussionResult(result, threadId);

        async ValueTask<SubjectIdentity?> FindReviewerAsync(DocumentHead current, string id, CancellationToken token)
        {
            var candidates = await DiscussionCandidatesAsync(documents, current, actor, directory, token);
            var selected = candidates.FirstOrDefault(person => CandidateId(person.Subject) == id);
            if (selected is null) return null;
            var eligible = await EligibleReviewersAsync(documents, current, actor, [selected], policy, token);
            return eligible.FirstOrDefault();
        }

        async ValueTask AuthorizeCommitAsync(CancellationToken token)
        {
            var current = await RequireCurrentReviewAsync(token);
            if (reviewer is null) return;
            var eligible = await FindReviewerAsync(current, CandidateId(reviewer.Subject), token);
            if (eligible?.Subject != reviewer.Subject) throw new DiscussionRecipientException();
            await RequireCurrentReviewAsync(token);
        }

        async ValueTask<DocumentHead> RequireCurrentReviewAsync(CancellationToken token)
        {
            var current = await RecheckDiscussionAsync(documents, actor, key, token);
            var required = deciding ? DocumentAccess.Read : DocumentAccess.Read | DocumentAccess.Write;
            var currentAccess = await RequireAccessAsync(documents, actor, current, required, token);
            if (deciding && !await CanPostDiscussionAsync(current, actor, currentAccess, policy, token))
                throw new UnauthorizedAccessException();
            if (!SameDiscussionAuthority(head, current)) throw new DiscussionChangedException();
            if (current.Package != head.Package) throw new ReviewRevisionChangedException();
            return current;
        }
    }

    private static IResult ReviewRevisionConflict() => Error(409, "The review refers to an earlier saved revision. Refresh to see the current revision.");
    private sealed class ReviewRevisionChangedException : Exception;
}
