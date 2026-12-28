using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.DependencyInjection.Extensions;

namespace CellBridge.Editors.AspNetCore;

/// <summary>Scopes discussion data to one lifetime of a document resource.</summary>
public readonly record struct EditorDiscussionKey(Guid ResourceId, long LifecycleGeneration);

/// <summary>Coordinates in one saved revision. The editor format determines the supported coordinates.</summary>
public sealed record EditorDiscussionAnchor(string Version,
    [property: JsonNumberHandling(JsonNumberHandling.WriteAsString | JsonNumberHandling.AllowReadingFromString)] ulong Revision,
    string Label,
    int? Paragraph = null, int? Sheet = null, int? Row = null, int? Column = null,
    int? EndRow = null, int? EndColumn = null, int? Slide = null, int? Shape = null)
{
    /// <summary>The first one-based source line of a browser note anchor.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? Line { get; init; }

    /// <summary>The last one-based source line of a browser note anchor, inclusive.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? EndLine { get; init; }
}

public sealed record EditorDiscussionMessage(string Author, string Text, DateTimeOffset Created,
    string[] Mentions);

public sealed record EditorDiscussionAssignee(string Subject, string Name);

public sealed record EditorDiscussionThread(Guid Id, EditorDiscussionAnchor Anchor, EditorDiscussionMessage[] Messages,
    bool Resolved = false, EditorDiscussionAssignee? Assignee = null)
{
    public EditorSuggestion? Suggestion { get; init; }
}

public sealed record EditorDiscussionNotice(Guid Id, Guid ThreadId, string Subject, string Kind,
    DateTimeOffset Updated, bool Read = false);

public sealed record EditorDiscussionSnapshot(long Version, EditorDiscussionThread[] Threads, EditorDiscussionNotice[] Notices)
{
    public EditorReviewRequest[] ReviewRequests { get; init; } = [];
}

public sealed record EditorDiscussionInboxDocument(EditorDiscussionKey Key, EditorDiscussionNotice[] Notices);

public enum EditorDiscussionCommit { Saved, Conflict, Full }

/// <summary>
/// Stores review data independently of document bytes. Snapshots must be detached or immutable to readers.
/// A commit must atomically compare the current version (zero for a missing key) and replace the entire
/// snapshot, including threads, review requests and notifications. Call the authorization callback
/// immediately before publication and abandon the commit if it throws. Keep the inbox query bounded
/// and return only notifications for its requested subject.
/// </summary>
public interface IEditorDiscussionStore
{
    ValueTask<EditorDiscussionSnapshot?> ReadAsync(EditorDiscussionKey key, CancellationToken cancellationToken);
    ValueTask<IReadOnlyList<EditorDiscussionInboxDocument>> ReadInboxAsync(string subject, CancellationToken cancellationToken);
    ValueTask<EditorDiscussionCommit> TryCommitAsync(EditorDiscussionKey key, long expectedVersion,
        EditorDiscussionSnapshot snapshot, Func<CancellationToken, ValueTask> authorizeCommit, CancellationToken cancellationToken);
}

/// <summary>
/// Returns trusted people from the current document's sharing scope. Return at most the requested limit.
/// CellBridge checks each candidate's current document access before offering or notifying them.
/// </summary>
public interface IEditorDiscussionDirectory
{
    ValueTask<IReadOnlyList<SubjectIdentity>> ListCandidatesAsync(DocumentHead document, CellBridgeActor actor,
        int limit, CancellationToken cancellationToken);
}

/// <summary>Explicitly permits a current reader to post discussion changes, without granting document writes.</summary>
public interface IEditorDiscussionReaderPolicy
{
    ValueTask<bool> CanPostAsync(DocumentHead document, CellBridgeActor actor, CancellationToken cancellationToken);
}

public static class EditorDiscussionExtensions
{
    /// <summary>Opts the host's browser editors into discussions using the registered store.</summary>
    public static IServiceCollection AddCellBridgeEditorDiscussions<TStore>(this IServiceCollection services)
        where TStore : class, IEditorDiscussionStore
    {
        services.TryAddSingleton<IEditorDiscussionStore, TStore>();
        return services;
    }
}
