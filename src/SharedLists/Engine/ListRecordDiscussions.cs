using System.Text;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;

public sealed partial class SqlServerListEngine : IListRecordDiscussions
#else
namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListRecordDiscussions
#endif
{
    public Task<RecordDiscussions> GetRecordDiscussionsAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        CancellationToken ct = default) => _engine.GetRecordDiscussionsAsync(actor, workspaceId, listId, recordId, ct);

    public Task<RecordDiscussionState> StartRecordDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, StartRecordDiscussionRequest request, CancellationToken ct = default) =>
        _engine.StartRecordDiscussionAsync(actor, workspaceId, listId, recordId, request, ct);

    public Task<RecordDiscussionState> ReplyToRecordDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, Guid threadId, ReplyToRecordDiscussionRequest request, CancellationToken ct = default) =>
        _engine.ReplyToRecordDiscussionAsync(actor, workspaceId, listId, recordId, threadId, request, ct);

    public Task<RecordDiscussionState> SetRecordDiscussionResolutionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, Guid threadId, SetRecordDiscussionResolutionRequest request, CancellationToken ct = default) =>
        _engine.SetRecordDiscussionResolutionAsync(actor, workspaceId, listId, recordId, threadId, request, ct);
}

internal sealed partial class EfListEngine : IListRecordDiscussions
{
    private const int MaxDiscussionThreads = 16;
    private const int MaxDiscussionMessages = 16;
    internal const int MaxDiscussionTextLength = 2048;
    private const int MaxDiscussionTextBytes = 4096;
    internal const int MaxDiscussionAuthorLength = 128;

    private const string DiscussionStart = "record.discussion.start";
    private const string DiscussionReply = "record.discussion.reply";
    private const string DiscussionResolve = "record.discussion.resolve";
    private const string DiscussionReopen = "record.discussion.reopen";

    public Task<RecordDiscussions> GetRecordDiscussionsAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, CancellationToken ct = default) =>
        ReadAsync<RecordDiscussions>(actor, workspaceId, async (db, _, _, _, authorization) =>
        {
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read, ct, authorization);
            // Hold the existing record coordination lock so these reads agree on the live record and thread versions.
            var revision = await LockLiveDiscussionRecordAsync(db, workspaceId, listId, recordId, ct);
            var threads = await DiscussionThreads(db, workspaceId, listId, recordId).AsNoTracking()
                .OrderBy(row => row.AnchorRevision).ThenBy(row => row.ThreadId).Take(MaxDiscussionThreads + 1)
                .ToListAsync(ct);
            if (threads.Count == 0) return new(revision, []);
            if (threads.Count > MaxDiscussionThreads) throw InvalidPublication();

            var messages = await db.Set<RecordDiscussionMessageRow>().AsNoTracking()
                .Where(row => row.WorkspaceId == workspaceId && row.ListId == listId && row.RecordId == recordId)
                .OrderBy(row => row.ThreadId).ThenBy(row => row.Ordinal)
                .Take(MaxDiscussionThreads * MaxDiscussionMessages + 1).ToListAsync(ct);
            if (messages.Count > MaxDiscussionThreads * MaxDiscussionMessages) throw InvalidPublication();
            var byThread = messages.ToLookup(row => row.ThreadId);
            return new(revision, threads.Select(thread =>
            {
                var matching = byThread[thread.ThreadId].Select(row =>
                    new RecordDiscussionMessage(row.MessageId, row.Text, row.AuthorDisplayName, row.CreatedUtc)).ToArray();
                if (matching.Length != thread.MessageCount) throw InvalidPublication();
                return new RecordDiscussionThread(DiscussionState(thread), matching);
            }).ToArray());
        }, [(listId, ListAuthorizationAction.Read)], ct);

    public Task<RecordDiscussionState> StartRecordDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, StartRecordDiscussionRequest request, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (request.ThreadId == Guid.Empty || request.ExpectedRecordRevision < 1)
            throw Validation("A thread ID and positive record revision are required.");
        ValidateDiscussionMessage(request.Text, actor);
        return WriteDiscussionAsync(actor, workspaceId, listId, recordId, DiscussionStart,
            async (db, threads, revision, now) =>
            {
                if (revision != request.ExpectedRecordRevision) throw Conflict("The record revision changed.");
                var existing = await threads.Select(row => row.ThreadId).Take(MaxDiscussionThreads).ToListAsync(ct);
                if (existing.Contains(request.ThreadId)) throw Conflict("The discussion thread ID was already used.");
                if (existing.Count == MaxDiscussionThreads) throw Limit("The record has reached its discussion thread limit.");

                var thread = new RecordDiscussionRow { WorkspaceId = workspaceId, ListId = listId,
                    RecordId = recordId, ThreadId = request.ThreadId, AnchorRevision = revision, Version = 1, MessageCount = 1 };
                db.Add(thread);
                var bytes = AddDiscussionMessage(db, thread, request.ThreadId, request.Text, actor.DisplayName, now);
                return (thread, bytes + 96L);
            }, ct);
    }

    public Task<RecordDiscussionState> ReplyToRecordDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, Guid threadId, ReplyToRecordDiscussionRequest request, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (threadId == Guid.Empty || request.MessageId == Guid.Empty || request.ExpectedVersion < 1)
            throw Validation("A thread ID, message ID and positive discussion version are required.");
        ValidateDiscussionMessage(request.Text, actor);
        return WriteDiscussionAsync(actor, workspaceId, listId, recordId, DiscussionReply,
            async (db, threads, _, now) =>
            {
                var thread = await RequireDiscussionVersionAsync(threads, threadId, request.ExpectedVersion, ct);
                if (thread.Resolved) throw Conflict("Reopen the discussion before replying.");
                if (await db.Set<RecordDiscussionMessageRow>().AnyAsync(row => row.WorkspaceId == workspaceId &&
                    row.ListId == listId && row.RecordId == recordId && row.ThreadId == threadId &&
                    row.MessageId == request.MessageId, ct))
                    throw Conflict("The discussion message ID was already used.");
                if (thread.MessageCount >= MaxDiscussionMessages)
                    throw Limit("The discussion thread has reached its message limit.");

                thread.Version = checked(thread.Version + 1);
                thread.MessageCount++;
                return (thread, AddDiscussionMessage(db, thread, request.MessageId, request.Text, actor.DisplayName, now));
            }, ct);
    }

    public Task<RecordDiscussionState> SetRecordDiscussionResolutionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, Guid threadId, SetRecordDiscussionResolutionRequest request, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (threadId == Guid.Empty || request.ExpectedVersion < 1)
            throw Validation("A thread ID and positive discussion version are required.");
        return WriteDiscussionAsync(actor, workspaceId, listId, recordId, request.Resolved ? DiscussionResolve : DiscussionReopen,
            async (_, threads, _, _) =>
            {
                var thread = await RequireDiscussionVersionAsync(threads, threadId, request.ExpectedVersion, ct);
                if (thread.Resolved == request.Resolved) throw Conflict("The discussion already has the requested state.");
                thread.Resolved = request.Resolved;
                thread.Version = checked(thread.Version + 1);
                return (thread, 0);
            }, ct);
    }

    private async Task<RecordDiscussionState> WriteDiscussionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, string action,
        Func<ListDbContext, IQueryable<RecordDiscussionRow>, long, DateTimeOffset, Task<(RecordDiscussionRow Thread, long Bytes)>> apply,
        CancellationToken ct)
    {
        ValidateActor(actor);
        var authorization = await AuthorizeOperationAsync(actor, workspaceId,
            [(listId, ListAuthorizationAction.Read), (listId, ListAuthorizationAction.Write)], ct);
        return await InTransactionAsync(workspaceId, false, authorization, async (db, _, _) =>
        {
            await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, authorization);
            await RequireAccessAsync(db, workspaceId, listId, actor.Subject, ListAccess.Read | ListAccess.Write, ct, authorization);
            var revision = await LockLiveDiscussionRecordAsync(db, workspaceId, listId, recordId, ct);
            // The feed uses audit identity order. Keep the same quota lock through audit allocation and commit.
            var state = await _locks.LockedQuota(db, workspaceId)
                .Select(row => new { Workspace = row, Now = ListDbContext.ClockTimestamp() }).SingleAsync(ct);
            var (thread, bytes) = await apply(db, DiscussionThreads(db, workspaceId, listId, recordId).AsTracking(), revision, state.Now);
            try
            {
                RequireAuditCapacity(state.Workspace);
                var storageDelta = checked(bytes + AuditStorageBytes(actor.Subject, action, 0));
                if (_limits.MaxWorkspaceBytes is { } maximum && state.Workspace.StoredBytes + storageDelta > maximum)
                    await PruneExpiredReceiptsAsync(db, state.Workspace, state.Now, storageDelta, ct);
                state.Workspace.StoredBytes = checked(state.Workspace.StoredBytes + storageDelta);
                state.Workspace.AuditCount = checked(state.Workspace.AuditCount + 1);
                RequireWorkspaceQuota(state.Workspace);
                db.AuditEvents.Add(new AuditEventRow { WorkspaceId = workspaceId, Utc = state.Now, Actor = actor.Subject,
                    Action = action, ListId = listId, RecordId = recordId, Revision = revision, FieldIds = [] });
                await SaveRequiredAsync(db, ct);
            }
            catch (DbUpdateConcurrencyException) { throw Conflict("The discussion version changed."); }
            return DiscussionState(thread);
        }, ct, mutation: true);
    }

    private async Task<long> LockLiveDiscussionRecordAsync(ListDbContext db, Guid workspaceId, Guid listId,
        Guid recordId, CancellationToken ct)
    {
        await _locks.RecordAsync(db, workspaceId, listId, recordId, false, ct);
        return await LiveRecord(db, workspaceId, listId, recordId).Select(row => (long?)row.Revision)
            .SingleOrDefaultAsync(ct) ?? throw NotFound();
    }

    private static IQueryable<RecordDiscussionRow> DiscussionThreads(ListDbContext db, Guid workspaceId, Guid listId,
        Guid recordId) => db.Set<RecordDiscussionRow>().Where(row => row.WorkspaceId == workspaceId &&
            row.ListId == listId && row.RecordId == recordId);

    private static async Task<RecordDiscussionRow> RequireDiscussionVersionAsync(IQueryable<RecordDiscussionRow> threads,
        Guid threadId, long expectedVersion, CancellationToken ct)
    {
        var thread = await threads.SingleOrDefaultAsync(row => row.ThreadId == threadId, ct) ?? throw NotFound();
        if (thread.Version != expectedVersion) throw Conflict("The discussion version changed.");
        return thread;
    }

    private static RecordDiscussionState DiscussionState(RecordDiscussionRow thread) =>
        new(thread.ThreadId, thread.AnchorRevision, thread.Version, thread.Resolved);

    private static long AddDiscussionMessage(ListDbContext db, RecordDiscussionRow thread, Guid id, string text,
        string? displayName, DateTimeOffset now)
    {
        db.Add(new RecordDiscussionMessageRow { WorkspaceId = thread.WorkspaceId, ListId = thread.ListId,
            RecordId = thread.RecordId, ThreadId = thread.ThreadId, MessageId = id, Ordinal = thread.MessageCount,
            Text = text, AuthorDisplayName = displayName, CreatedUtc = now });
        return 112L + Encoding.UTF8.GetByteCount(text) + (displayName is null ? 0 : Encoding.UTF8.GetByteCount(displayName));
    }

    private static void ValidateDiscussionMessage(string text, ListActor actor)
    {
        ArgumentNullException.ThrowIfNull(actor);
        ListValidation.Text(text, MaxDiscussionTextLength, "Discussion text", allowNewlines: true);
        if (Encoding.UTF8.GetByteCount(text) > MaxDiscussionTextBytes)
            throw Limit("The discussion message exceeds its byte limit.");
        if (actor.DisplayName is { } displayName)
            ListValidation.Text(displayName, MaxDiscussionAuthorLength, "Discussion author name");
    }
}
