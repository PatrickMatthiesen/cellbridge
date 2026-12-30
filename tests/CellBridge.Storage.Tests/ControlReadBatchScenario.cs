using System.Collections.Immutable;
using System.Data.Common;
using System.Text.Json;
using CellBridge.AspNetCore;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;
using CellBridge.TestFixtures;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.Tests;

public static class ControlReadBatchScenario
{
    public static async Task CollaborationSnapshotAsync(StorageProvider provider, Func<IInterceptor[], IDocumentRepository> observed)
    {
        var actor = new CellBridgeActor(new("ocs:owner", "owner", "Owner"), CanCreate: true);
        var head = (await new CellBridgeDocumentService(provider)
            .CreateAsync("/room-snapshot.xlsx", MinimalXlsx.Create(), actor))!;
        var id = head.ResourceId;
        var writer = Assert.IsAssignableFrom<ICollaborationRepository>(provider.Documents);
        var first = new CollaborationState(new(Guid.NewGuid(), 1), head.LifecycleGeneration, head.ContentVersion,
            new DateTime(2030, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        var second = first with { Cursor = new(first.Cursor.Epoch, 2), ExpiresUtc = null };
        Assert.True(await writer.TryApplyCollaborationAsync(id, head.StateVersion,
            new(null, first, [new("room", new byte[] { 1 }, []), new("s:upload", new byte[] { 1 }, []),
                new("r:receipt:01", new byte[] { 1 }, [])], [])));
        var trace = new ControlCommands(async () =>
        {
            // Change both authorization and the room after selecting the cursor
            // but before materializing its pages on the polling connection.
            var admission = new DocumentActorAdmission(actor.Identity, id, head.LifecycleGeneration,
                head.Security.AuthorizationPolicy, DocumentAccess.Write)
            { AuthorityGeneration = head.AuthorityGeneration, StateVersion = head.StateVersion };
            var changed = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.SetPermissions(id,
                admission, head.Security with { Grants = head.Security.Grants.Add("other", DocumentAccess.Read) },
                head.AuthorityGeneration));
            Assert.True(changed.Changed);
            Assert.True(await writer.TryApplyCollaborationAsync(id, changed.Current.Head.StateVersion,
                new(first.Cursor, second, [new("room", new byte[] { 2 }, [])], [])));
        });
        var savepoints = new SavepointCount();
        var reader = Assert.IsAssignableFrom<ICollaborationSnapshotRepository>(observed([trace, savepoints]));
        var cold = (await reader.ReadCollaborationPollAsync(id, null, default))!;
        Assert.True(trace.Injected);
        Assert.Equal(head.StateVersion, cold.Head.StateVersion);
        Assert.Equal(first, cold.Room.State);
        Assert.Equal(1, Assert.Single(Assert.Single(cold.Room.Records).Header.ToArray()));
        Assert.True(cold.Room.IsSnapshot);
        Assert.Equal([true, true], trace.Transactions);

        trace.Clear();
        var changed = (await reader.ReadCollaborationPollAsync(id, first.Cursor, default))!;
        Assert.True(changed.Head.Security.Grants.ContainsKey("other"));
        Assert.Equal(second, changed.Room.State);
        Assert.Equal(2, Assert.Single(Assert.Single(changed.Room.Records).Header.ToArray()));
        Assert.False(changed.Room.IsSnapshot);
        Assert.Equal([false, true, true], trace.Transactions);
        Assert.Contains("repository_heads", trace.Sql[1]);
        Assert.Contains("repository_collaboration_pages", trace.Sql[2]);

        trace.Clear();
        var before = DateTime.UtcNow.AddSeconds(-1);
        var full = await reader.ReadCollaborationSnapshotAsync(id, null, forPoll: false, default);
        var admissionSql = Assert.Single(trace.Sql, sql => sql.Contains("repository_heads", StringComparison.Ordinal));
        Assert.Contains("repository_coordination", admissionSql);
        Assert.Contains("repository_collaboration", admissionSql);
        Assert.DoesNotContain("repository_editors", admissionSql);
        Assert.Equal(changed.Head.StateVersion, full.Control!.Head.StateVersion);
        Assert.Equal(changed.Head.CoordinationGeneration, full.Control.Coordination.Generation);
        Assert.Equal(DateTimeKind.Utc, full.Control.UtcNow.Kind);
        Assert.InRange(full.Control.UtcNow, before, DateTime.UtcNow.AddSeconds(1));
        Assert.Equal(full.Control.FileKnowledge, changed.FileKnowledge);
        Assert.Equal(second, full.Room.State);
        Assert.Equal(["r:receipt:01", "room", "s:upload"], full.Room.Records.Select(r => r.Key));
        trace.Clear();
        var warm = (await reader.ReadCollaborationPollAsync(id, second.Cursor, default))!;
        Assert.Equal(second, warm.Room.State);
        Assert.Empty(warm.Room.Records);
        Assert.Empty(warm.Room.Removed);
        var poll = Assert.Single(trace.Sql);
        Assert.False(Assert.Single(trace.Transactions));
        Assert.Empty(trace.NonQueries);
        Assert.Contains("repository_heads", poll);
        Assert.Contains("repository_collaboration", poll);
        Assert.DoesNotContain("repository_collaboration_pages", poll);
        Assert.DoesNotContain("repository_editors", poll);
        Assert.DoesNotContain("repository_coordination", poll);
        Assert.Null(await reader.ReadCollaborationPollAsync(Guid.NewGuid(), null, default));

        trace.Clear();
        var third = second with { Cursor = new(first.Cursor.Epoch, 3) };
        Assert.True(await reader.TryApplyCollaborationAsync(id, changed.Head.StateVersion,
            new(second.Cursor, third, [new("room", new byte[] { 3 }, [])], [])));
        var check = Assert.Single(trace.Sql, sql => sql.TrimStart().StartsWith("SELECT", StringComparison.OrdinalIgnoreCase));
        Assert.Contains("repository_heads", check);
        Assert.Contains("repository_collaboration", check);
        Assert.True(check.Contains("FOR UPDATE OF h", StringComparison.Ordinal) ||
            check.Contains("UPDLOCK", StringComparison.Ordinal));
        Assert.DoesNotContain(trace.NonQueries, sql => sql.Contains("repository_heads", StringComparison.Ordinal));
        Assert.DoesNotContain("repository_collaboration_pages", check);
        Assert.DoesNotContain("clock_timestamp", check, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("SYSUTCDATETIME", check, StringComparison.OrdinalIgnoreCase);

        // Change grants and edit again between the autocommit probe and
        // the transaction. Both the grant and pages must come from the retry.
        var fourth = third with { Cursor = new(first.Cursor.Epoch, 4) };
        var retry = new ControlCommands(async () =>
        {
            var old = changed.Head;
            var owner = new DocumentActorAdmission(actor.Identity, id, old.LifecycleGeneration,
                old.Security.AuthorizationPolicy, DocumentAccess.Write)
            { AuthorityGeneration = old.AuthorityGeneration, StateVersion = old.StateVersion };
            var revoked = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.SetPermissions(id,
                owner, old.Security with { Grants = old.Security.Grants.Remove("other") }, old.AuthorityGeneration));
            Assert.True(revoked.Changed);
            Assert.True(await writer.TryApplyCollaborationAsync(id, revoked.Current.Head.StateVersion,
                new(third.Cursor, fourth, [new("room", new byte[] { 4 }, [])], [])));
        });
        var observer = Assert.IsAssignableFrom<ICollaborationSnapshotRepository>(observed([retry]));
        var latest = (await observer.ReadCollaborationPollAsync(id, second.Cursor, default))!;
        Assert.True(retry.Injected);
        Assert.False(latest.Head.Security.Grants.ContainsKey("other"));
        Assert.Equal(fourth, latest.Room.State);
        Assert.Equal(4, Assert.Single(Assert.Single(latest.Room.Records).Header.ToArray()));

        await CheckRetainedDeletesAsync(latest.Head, fourth, reader, trace);
        Assert.Equal(0, savepoints.Count);
    }

    public static async Task ConcurrentCollaborationCatchUpAsync(StorageProvider provider,
        Func<IInterceptor[], IDocumentRepository> observed)
    {
        const int followerCount = 3;
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        var ct = timeout.Token;
        var actor = new CellBridgeActor(new("ocs:owner", "owner", "Owner"), CanCreate: true);
        var head = (await new CellBridgeDocumentService(provider)
            .CreateAsync("/room-catch-up.xlsx", MinimalXlsx.Create(), actor, cancellationToken: ct))!;
        var id = head.ResourceId;
        var writer = Assert.IsAssignableFrom<ICollaborationRepository>(provider.Documents);
        var first = new CollaborationState(new(Guid.NewGuid(), 1), head.LifecycleGeneration, head.ContentVersion, null);
        var second = first with { Cursor = first.Cursor with { Version = 2 } };
        var third = first with { Cursor = first.Cursor with { Version = 3 } };
        var pages = Enumerable.Range(1, 4)
            .Select(i => (ReadOnlyMemory<byte>)Enumerable.Repeat((byte)i, CollaborationChange.MaxPageBytes).ToArray())
            .ToArray();
        Assert.True(await writer.TryApplyCollaborationAsync(id, head.StateVersion,
            new(null, first, [new("retired", new byte[] { 1 }, [])], []), ct));
        Assert.True(await writer.TryApplyCollaborationAsync(id, head.StateVersion,
            new(first.Cursor, second, [new("room", new byte[] { 2 }, pages), new("s:upload", new byte[] { 1 }, [])],
                ["retired"]), ct));

        var commands = new CatchUpCommands();
        var transactions = new FollowerTransactions(followerCount);
        var reader = Assert.IsAssignableFrom<ICollaborationSnapshotRepository>(observed([commands, transactions]));
        var polls = new List<Task<CollaborationPoll?>> { reader.ReadCollaborationPollAsync(id, first.Cursor, ct).AsTask() };
        var leader = polls[0];
        try
        {
            await commands.FirstPageQuery.WaitAsync(ct);
            var admission = new DocumentActorAdmission(actor.Identity, id, head.LifecycleGeneration,
                head.Security.AuthorizationPolicy, DocumentAccess.Write)
                { AuthorityGeneration = head.AuthorityGeneration, StateVersion = head.StateVersion };
            var changed = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.SetPermissions(id,
                admission, head.Security with { Grants = head.Security.Grants.Add("other", DocumentAccess.Read) },
                head.AuthorityGeneration), ct);
            Assert.True(changed.Changed);

            using var cancelFollower = CancellationTokenSource.CreateLinkedTokenSource(ct);
            var canceled = reader.ReadCollaborationPollAsync(id, first.Cursor, cancelFollower.Token).AsTask();
            polls.Add(canceled);
            for (var i = 1; i < followerCount; i++)
                polls.Add(reader.ReadCollaborationPollAsync(id, first.Cursor, ct).AsTask());

            // The leader's transaction is still paused. Each follower has selected its own
            // head and finished its transaction, so any duplicate page queries are observable.
            await transactions.Completed.WaitAsync(ct);
            Assert.Equal(1 + followerCount, commands.HeadQueries);
            Assert.Equal(1, commands.PageQueries);
            await cancelFollower.CancelAsync();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => canceled.WaitAsync(ct));
            Assert.False(leader.IsCompleted);

            var mutation = await reader.ReadCollaborationSnapshotAsync(id, first.Cursor, forPoll: false, ct);
            Assert.Equal(second, mutation.Room.State);
            Assert.Contains(mutation.Room.Records, record => record.Key == "s:upload");
            Assert.Equal(2, commands.PageQueries);

            Assert.True(await writer.TryApplyCollaborationAsync(id, changed.Current.Head.StateVersion,
                new(second.Cursor, third, [new("room", new byte[] { 3 }, [])], []), ct));
            var latest = await reader.ReadCollaborationPollAsync(id, first.Cursor, ct);
            Assert.NotNull(latest);
            Assert.Equal(third, latest.Room.State);
            Assert.Equal(new byte[] { 3 }, Assert.Single(latest.Room.Records).Header.ToArray());
            Assert.Equal(DocumentAccess.Read, latest.Head.Security.Grants["other"]);
            Assert.Equal(3, commands.PageQueries);

            commands.Release();
            CheckCatchUp(await leader, head, granted: false);
            foreach (var follower in polls.Skip(2))
                CheckCatchUp(await follower, changed.Current.Head, granted: true);
            Assert.Equal(3, commands.PageQueries);
        }
        finally
        {
            commands.Release();
            Task allPolls = Task.WhenAll(polls);
            await allPolls.ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
        }

        // A cold poll that needs schema leases shares the same public pages.
        // If the original reader cancels, the survivor must retry its snapshot.
        var blocked = new CatchUpCommands();
        var joined = new FollowerTransactions(1);
        var cold = Assert.IsAssignableFrom<ICollaborationSnapshotRepository>(observed([blocked, joined]));
        using var stop = CancellationTokenSource.CreateLinkedTokenSource(ct);
        var original = cold.ReadCollaborationPollAsync(id, null, stop.Token).AsTask();
        try
        {
            await blocked.FirstPageQuery.WaitAsync(ct);
            var other = cold.ReadCollaborationSnapshotAsync(id, null, forPoll: true, ct).AsTask();
            await joined.Completed.WaitAsync(ct);
            Assert.Equal(1, blocked.PageQueries);
            await stop.CancelAsync();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => original);
            var resumed = await other;
            Assert.Equal(third, resumed.Room.State);
            Assert.True(resumed.Room.IsSnapshot);
            Assert.Equal("room", Assert.Single(resumed.Room.Records).Key);
            Assert.Equal(2, blocked.PageQueries);
        }
        finally { blocked.Release(); }

        void CheckCatchUp(CollaborationPoll? poll, DocumentHead expectedHead, bool granted)
        {
            Assert.NotNull(poll);
            Assert.Equal(expectedHead.StateVersion, poll.Head.StateVersion);
            Assert.Equal(expectedHead.AuthorityGeneration, poll.Head.AuthorityGeneration);
            Assert.Equal(granted, poll.Head.Security.Grants.ContainsKey("other"));
            Assert.Equal(second, poll.Room.State);
            Assert.False(poll.Room.IsSnapshot);
            Assert.Equal(["retired"], poll.Room.Removed);
            var record = Assert.Single(poll.Room.Records);
            Assert.Equal("room", record.Key);
            Assert.Equal(new byte[] { 2 }, record.Header.ToArray());
            Assert.Equal(pages.Length, record.Pages.Count);
            for (var i = 0; i < pages.Length; i++)
                Assert.True(pages[i].Span.SequenceEqual(record.Pages[i].Span));
        }
    }

    private static async Task CheckRetainedDeletesAsync(DocumentHead head, CollaborationState state,
        ICollaborationRepository writer, ControlCommands trace)
    {
        await AdvanceAsync([], ["retired"]);
        for (int i = 1; i < CollaborationChange.RetainedVersions; i++) await AdvanceAsync([], []);

        trace.Clear();
        // The first batch deletes the old room record and the expired
        // tombstone. The second batch only checks its one remaining key.
        var extra = Enumerable.Range(1, 256).Select(i => new CollaborationRecord($"page:{i}", new byte[] { 1 }, []));
        await AdvanceAsync([new("room", new byte[] { 5 }, []), .. extra], []);
        Assert.Equal([2, 0], trace.PageDeleteCounts);

        async Task AdvanceAsync(CollaborationRecord[] records, string[] removed)
        {
            var next = state with { Cursor = state.Cursor with { Version = state.Cursor.Version + 1 } };
            Assert.True(await writer.TryApplyCollaborationAsync(head.ResourceId, head.StateVersion,
                new(state.Cursor, next, records, removed)));
            state = next;
        }
    }

    public static async Task RunAsync(StorageProvider provider, Func<IInterceptor[], IDocumentRepository> observed,
        bool combinedControlSnapshot = false)
    {
        var actor = new CellBridgeActor(new("control:owner", "owner", "Owner"), CanCreate: true);
        var seed = await IndexedDocumentPublicationBuilder.CreateAsync(Guid.NewGuid(), "/control-batch.docx", MinimalDocx.Create(),
            DocumentSecurity.Create(actor.Identity), provider.Content, provider.Limits);
        var now = DateTime.UtcNow;
        seed = seed with { Coordination = seed.Coordination with { Generation = 9 }, Editors = Enumerable.Range(1, 3)
            .Select(number => new EditorState(Guid.NewGuid(), "editor" + number, now, now, now.AddHours(1), 3600, true, number,
                ImmutableDictionary<string, ImmutableArray<byte>>.Empty, actor.Identity)).ToImmutableArray() };
        Assert.True((await provider.Documents.CreateAsync(seed)).Created);
        var initial = (await provider.Documents.ReadControlAsync(seed.Head.ResourceId))!;
        var trace = new ControlCommands(async () =>
        {
            var changed = await provider.Documents.ExecuteControlAsync(new DocumentControlCommand.SetPermissions(initial.Head.ResourceId,
                Admit(initial.Head), initial.Head.Security with { Grants = initial.Head.Security.Grants.Add("other", DocumentAccess.Read) }, initial.Head.AuthorityGeneration));
            Assert.True(changed.Changed);
        });
        var repository = observed([trace]);
        var beforeReadUtc = DateTime.UtcNow.AddSeconds(-1);
        var selected = (await repository.ReadControlAsync(initial.Head.ResourceId))!;
        Assert.True(trace.Injected);
        Assert.Equal(initial.Head.StateVersion, selected.Head.StateVersion);
        Assert.Equal(initial.Head.AuthorityGeneration, selected.Head.AuthorityGeneration);
        Assert.Equal(initial.Coordination.Generation, selected.Coordination.Generation);
        Assert.False(selected.Head.Security.Grants.ContainsKey("other"));
        Assert.Equal(DateTimeKind.Utc, selected.UtcNow.Kind);
        Assert.InRange(selected.UtcNow, beforeReadUtc, DateTime.UtcNow.AddSeconds(1));
        Assert.Equal(3, selected.Editors.Length);
        Assert.Equal(3, selected.Editors.Select(editor => editor.ClientId).Distinct().Count());
        Assert.Equal(initial.Editors.Select(editor => editor.ClientId), selected.Editors.Select(editor => editor.ClientId));
        Assert.Equal(JsonSerializer.Serialize(initial.Partitions), JsonSerializer.Serialize(selected.Partitions));
        string readTag = combinedControlSnapshot ? "CellBridge coherent control snapshot" : "CellBridge coherent control batch";
        var batch = Assert.Single(trace.Sql, sql => sql.Contains(readTag, StringComparison.Ordinal));
        Assert.Equal(1, trace.ControlRows);
        Assert.Contains("UNION ALL", batch, StringComparison.Ordinal);
        Assert.DoesNotContain("repository_collaboration", batch, StringComparison.Ordinal);
        Assert.Equal(combinedControlSnapshot ? 1 : 2, trace.Sql.Count(sql => sql.TrimStart().StartsWith("SELECT", StringComparison.OrdinalIgnoreCase) || sql.Contains(readTag, StringComparison.Ordinal)));
        var current = (await provider.Documents.ReadControlAsync(initial.Head.ResourceId))!;
        Assert.True(current.Head.Security.Grants.ContainsKey("other"));
        Assert.True(current.Coordination.Generation > selected.Coordination.Generation);

        trace.Clear();
        var preparation = (await repository.PrepareSaveAsync(initial.Head.ResourceId, new(0,
            new(initial.Head.LifecycleGeneration, SaveOperationFamily.Protocol, 0, "control-batch"), [])))!;
        Assert.Equal(current.Head.StateVersion, preparation.Control.Head.StateVersion);
        var reused = Assert.Single(trace.Sql, sql => sql.Contains("CellBridge coherent control batch", StringComparison.Ordinal));
        Assert.DoesNotContain("repository_partitions", reused, StringComparison.Ordinal);
        Assert.Equal(1, trace.Sql.Count(sql => sql.Contains("repository_partitions", StringComparison.Ordinal)));
        Assert.Equal(JsonSerializer.Serialize(initial.Partitions), JsonSerializer.Serialize(preparation.Control.Partitions));

        trace.Clear();
        var command = new DocumentControlCommand.SetPermissions(current.Head.ResourceId, Admit(current.Head),
            current.Head.Security with { Grants = current.Head.Security.Grants.Add("third", DocumentAccess.Read) }, current.Head.AuthorityGeneration);
        Assert.True((await repository.ExecuteControlAsync(command)).Changed);
        var guardedBatch = Assert.Single(trace.Sql, sql => sql.Contains("CellBridge coherent control batch", StringComparison.Ordinal));
        Assert.DoesNotContain("clock_timestamp", guardedBatch, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("SYSUTCDATETIME", guardedBatch, StringComparison.OrdinalIgnoreCase);
        Assert.Single(trace.Sql, sql => sql.Contains("clock_timestamp", StringComparison.OrdinalIgnoreCase) || sql.Contains("SYSUTCDATETIME", StringComparison.OrdinalIgnoreCase));

        DocumentActorAdmission Admit(DocumentHead head) => new(actor.Identity, head.ResourceId, head.LifecycleGeneration,
            head.Security.AuthorizationPolicy, DocumentAccess.Write) { AuthorityGeneration = head.AuthorityGeneration, StateVersion = head.StateVersion };
    }

    private sealed class CatchUpCommands : DbCommandInterceptor
    {
        private readonly TaskCompletionSource firstPageQuery = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int headQueries;
        private int pageQueries;

        public Task FirstPageQuery => firstPageQuery.Task;
        public int HeadQueries => Volatile.Read(ref headQueries);
        public int PageQueries => Volatile.Read(ref pageQueries);
        public void Release() => release.TrySetResult();

        public override async ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            var sql = command.CommandText;
            if (command.Transaction is not null && sql.Contains("repository_heads", StringComparison.Ordinal))
                Interlocked.Increment(ref headQueries);
            if (sql.TrimStart().StartsWith("SELECT", StringComparison.OrdinalIgnoreCase) &&
                sql.Contains("repository_collaboration_pages", StringComparison.Ordinal) &&
                Interlocked.Increment(ref pageQueries) == 1)
            {
                firstPageQuery.SetResult();
                await release.Task.WaitAsync(cancellationToken);
            }
            return result;
        }
    }

    private sealed class FollowerTransactions(int followerCount) : DbTransactionInterceptor
    {
        private readonly TaskCompletionSource completed = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private int transactions;

        public Task Completed => completed.Task;

        public override Task TransactionCommittedAsync(DbTransaction transaction, TransactionEndEventData eventData,
            CancellationToken cancellationToken = default)
        {
            if (Interlocked.Increment(ref transactions) == followerCount)
                completed.SetResult();
            return Task.CompletedTask;
        }
    }

    private sealed class SavepointCount : DbTransactionInterceptor
    {
        internal int Count;
        public override ValueTask<InterceptionResult> CreatingSavepointAsync(DbTransaction transaction,
            TransactionEventData eventData, InterceptionResult result, CancellationToken cancellationToken = default)
        {
            Count++;
            return ValueTask.FromResult(result);
        }
    }

    private sealed class ControlCommands(Func<Task> inject) : DbCommandInterceptor
    {
        public List<string> Sql { get; } = [];
        public List<bool> Transactions { get; } = [];
        public List<string> NonQueries { get; } = [];
        public List<int> PageDeleteCounts { get; } = [];
        public bool Injected;
        public int ControlRows;
        public void Clear() { Sql.Clear(); NonQueries.Clear(); Transactions.Clear(); PageDeleteCounts.Clear(); ControlRows = 0; }
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command, CommandEventData data,
            InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            Sql.Add(command.CommandText);
            Transactions.Add(command.Transaction is not null);
            return ValueTask.FromResult(result);
        }
        public override ValueTask<InterceptionResult<int>> NonQueryExecutingAsync(DbCommand command, CommandEventData data,
            InterceptionResult<int> result, CancellationToken cancellationToken = default)
        { NonQueries.Add(command.CommandText); return ValueTask.FromResult(result); }
        public override ValueTask<int> NonQueryExecutedAsync(DbCommand command, CommandExecutedEventData data, int result,
            CancellationToken cancellationToken = default)
        {
            if (command.CommandText.Contains("DELETE", StringComparison.OrdinalIgnoreCase) &&
                command.CommandText.Contains("repository_collaboration_pages", StringComparison.Ordinal))
                PageDeleteCounts.Add(result);
            return ValueTask.FromResult(result);
        }
        public override async ValueTask<DbDataReader> ReaderExecutedAsync(DbCommand command, CommandExecutedEventData data,
            DbDataReader result, CancellationToken cancellationToken = default)
        {
            if (!Injected && command.CommandText.Contains("repository_heads", StringComparison.Ordinal))
            { Injected = true; try { await inject(); } catch { await result.DisposeAsync(); throw; } }
            if (command.CommandText.Contains("CellBridge coherent control snapshot", StringComparison.Ordinal) ||
                command.CommandText.Contains("CellBridge coherent control batch", StringComparison.Ordinal)) ControlRows++;
            return result;
        }
    }
}
