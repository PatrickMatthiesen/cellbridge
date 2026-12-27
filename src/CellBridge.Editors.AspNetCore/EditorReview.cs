using System.Text.Json.Serialization;

namespace CellBridge.Editors.AspNetCore;

public enum EditorSuggestionOutcome { Accepted, Dismissed }

public sealed record EditorSuggestion(EditorSuggestionOutcome? Outcome = null, string? DecidedBy = null,
    DateTimeOffset? DecidedAt = null);

public enum EditorReviewOutcome { Approved, ChangesRequested }

public sealed record EditorReviewDecision(EditorReviewOutcome Outcome, string Author, DateTimeOffset Created);

/// <summary>One request for a review of a saved revision, optionally addressed to a specific reviewer.</summary>
public sealed record EditorReviewRequest(Guid Id, string Version,
    [property: JsonNumberHandling(JsonNumberHandling.WriteAsString | JsonNumberHandling.AllowReadingFromString)] ulong Revision,
    string RequestedBy, string RequesterSubject, DateTimeOffset Created, EditorDiscussionAssignee? Reviewer,
    EditorReviewDecision? Decision = null);
