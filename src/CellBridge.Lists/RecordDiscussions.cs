namespace CellBridge.Lists;

public sealed record StartRecordDiscussionRequest(Guid ThreadId, long ExpectedRecordRevision, string Text);
public sealed record ReplyToRecordDiscussionRequest(Guid MessageId, long ExpectedVersion, string Text);
public sealed record SetRecordDiscussionResolutionRequest(long ExpectedVersion, bool Resolved);

public sealed record RecordDiscussionState(Guid Id, long AnchorRevision, long Version, bool Resolved);
public sealed record RecordDiscussionMessage(Guid Id, string Text, string? AuthorDisplayName, DateTimeOffset CreatedUtc);
public sealed record RecordDiscussionThread(RecordDiscussionState State, IReadOnlyList<RecordDiscussionMessage> Messages);
public sealed record RecordDiscussions(long RecordRevision, IReadOnlyList<RecordDiscussionThread> Threads);

/// <summary>Optional discussion threads on live Lists records. All message content is plain text.</summary>
public interface IListRecordDiscussions
{
    Task<RecordDiscussions> GetRecordDiscussionsAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        CancellationToken ct = default);
    Task<RecordDiscussionState> StartRecordDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        StartRecordDiscussionRequest request, CancellationToken ct = default);
    Task<RecordDiscussionState> ReplyToRecordDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        Guid threadId, ReplyToRecordDiscussionRequest request, CancellationToken ct = default);
    Task<RecordDiscussionState> SetRecordDiscussionResolutionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, Guid threadId, SetRecordDiscussionResolutionRequest request, CancellationToken ct = default);
}
