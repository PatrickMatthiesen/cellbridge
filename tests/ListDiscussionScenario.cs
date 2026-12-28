using System.Text.Json.Nodes;
using Xunit;

namespace CellBridge.Lists.Tests;

internal static class ListDiscussionScenario
{
    public static async Task VerifyLifecycleAsync(IListEngine engine, ListActor actor, Guid workspace)
    {
        actor = actor with { DisplayName = "Example author" };
        var discussions = (IListRecordDiscussions)engine;
        var feed = (IListChangeFeed)engine;
        var field = new ListField(Guid.NewGuid(), "Title", ListFieldType.Text);
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Discussed records", [field]));
        var record = await engine.CreateRecordAsync(actor, workspace, list.Id,
            new(Guid.NewGuid(), 1, new() { [field.Id.ToString("D")] = "Original title" }));
        var other = await engine.CreateRecordAsync(actor, workspace, list.Id, new(Guid.NewGuid(), 1, new()));
        var baseline = (await feed.ReadListChangesAsync(actor, workspace, list.Id)).Checkpoint;
        Assert.Empty((await ReadAsync()).Threads);
        var start = new StartRecordDiscussionRequest(Guid.NewGuid(), 1, "<b>Literal text</b>\n😀");
        await Fails(ListFailure.Conflict, () => StartAsync(start with { ExpectedRecordRevision = 2 }));
        var started = await StartAsync(start);
        Assert.Equal(new(start.ThreadId, 1, 1, false), started);
        await Fails(ListFailure.Conflict, () => StartAsync(start));
        Assert.Empty((await discussions.GetRecordDiscussionsAsync(actor, workspace, list.Id, other.Id)).Threads);

        var initial = await engine.GetRecordAsync(actor, workspace, list.Id, record.Id);
        var message = Assert.Single(Assert.Single((await ReadAsync()).Threads).Messages);
        Assert.Equal((start.ThreadId, start.Text, "Example author"), (message.Id, message.Text, message.AuthorDisplayName));
        Assert.True(message.CreatedUtc >= initial.CreatedUtc);

        var reply = new ReplyToRecordDiscussionRequest(Guid.NewGuid(), 1, "Reply");
        var attempts = await Task.WhenAll(TryReplyAsync(reply), TryReplyAsync(reply with { MessageId = Guid.NewGuid() }));
        var winningReply = Assert.Single(attempts.OfType<Guid>());
        await Fails(ListFailure.Conflict, () => ReplyAsync(new(winningReply, 2, "Duplicate")));
        await Fails(ListFailure.Conflict, () => ResolveAsync(1, true));
        Assert.Equal(3, (await ResolveAsync(2, true)).Version);
        await Fails(ListFailure.Conflict, () => ResolveAsync(3, true));
        await Fails(ListFailure.Conflict, () => ReplyAsync(reply with { ExpectedVersion = 3 }));
        Assert.False((await ResolveAsync(3, false)).Resolved);

        var unchanged = await engine.GetRecordAsync(actor, workspace, list.Id, record.Id);
        Assert.True(JsonNode.DeepEquals(initial.Values, unchanged.Values));
        Assert.Equal(initial with { Values = unchanged.Values }, unchanged);
        var untouched = await engine.GetRecordAsync(actor, workspace, list.Id, other.Id);
        Assert.Equal(1, untouched.Revision);
        Assert.Empty(untouched.Values);
        Assert.Equal(1, Assert.Single((await ((IListRecordHistory)engine)
            .GetRecordHistoryAsync(actor, workspace, list.Id, record.Id)).Revisions).Revision);

        // Force a feed page boundary between discussion events, then mix in a record update and another discussion action.
        var firstPage = await feed.ReadListChangesAsync(actor, workspace, list.Id, baseline, limit: 2);
        Assert.True(firstPage.HasMore);
        Assert.All(firstPage.Changes, change => Assert.Equal(("record.discussion", record.Id, 1L),
            (change.Kind, change.RecordId!.Value, change.Revision!.Value)));
        await engine.UpdateRecordAsync(actor, workspace, list.Id, record.Id,
            new(1, 1, [new(field.Id, JsonValue.Create("Updated title"))]));
        await Fails(ListFailure.Conflict, () => StartAsync(new(Guid.NewGuid(), 1, "Old revision")));
        Assert.Equal(5, (await ReplyAsync(new(Guid.NewGuid(), 4, "After record edit"))).Version);
        var secondPage = await feed.ReadListChangesAsync(actor, workspace, list.Id, firstPage.Checkpoint);
        Assert.False(secondPage.HasMore);
        Assert.Equal([("record.discussion", 1L), ("record.discussion", 1L), ("record.update", 2L), ("record.discussion", 2L)],
            secondPage.Changes.Select(change => (change.Kind, change.Revision!.Value)));
        Assert.All(secondPage.Changes, change => Assert.Equal(record.Id, change.RecordId));

        var beforeArchive = Assert.Single((await ReadAsync()).Threads);
        Assert.Equal(1, beforeArchive.State.AnchorRevision);
        var archive = (IListArchive)engine;
        var archived = await archive.ArchiveListAsync(actor, workspace, list.Id, new(1, list.LifecycleVersion));
        await Fails(ListFailure.NotFound, ReadAsync);
        await Fails(ListFailure.NotFound, () => ReplyAsync(new(Guid.NewGuid(), 5, "Archived")));
        await archive.RestoreListAsync(actor, workspace, list.Id, new(1, archived.LifecycleVersion));
        Assert.True((await feed.ReadListChangesAsync(actor, workspace, list.Id, secondPage.Checkpoint)).ResetRequired);

        await engine.DeleteRecordAsync(actor, workspace, list.Id, record.Id, 2);
        await Fails(ListFailure.NotFound, ReadAsync);
        await Fails(ListFailure.NotFound, () => StartAsync(new(Guid.NewGuid(), 3, "Deleted")));
        await Fails(ListFailure.NotFound, () => ResolveAsync(5, true));
        var history = (IListRecordHistory)engine;
        await Fails(ListFailure.Conflict, () => history.RestoreRecordAsync(actor, workspace, list.Id, record.Id, new(2, 2, 1)));
        await Fails(ListFailure.NotFound, ReadAsync);
        await history.RestoreRecordAsync(actor, workspace, list.Id, record.Id, new(2, 3, 1));
        var restored = await ReadAsync();
        Assert.Equal(4, restored.RecordRevision);
        Assert.Equal(beforeArchive.State, Assert.Single(restored.Threads).State);
        Assert.Equal(beforeArchive.Messages.ToArray(), restored.Threads[0].Messages.ToArray());
        await Fails(ListFailure.Conflict, () => StartAsync(start with { ExpectedRecordRevision = 4 }));
        await Fails(ListFailure.Conflict, () => ReplyAsync(new(winningReply, 5, "Duplicate after restore")));
        var audit = (await engine.GetAuditAsync(actor, workspace)).Where(row => row.Action.StartsWith("record.discussion.", StringComparison.Ordinal))
            .OrderBy(row => row.Id).ToArray();
        Assert.Equal(["record.discussion.start", "record.discussion.reply", "record.discussion.resolve",
            "record.discussion.reopen", "record.discussion.reply"], audit.Select(row => row.Action));
        Assert.All(audit, row =>
        {
            Assert.Equal((actor.Subject, list.Id, record.Id), (row.Actor, row.ListId!.Value, row.RecordId!.Value));
            Assert.Empty(row.FieldIds);
        });

        Task<RecordDiscussions> ReadAsync() => discussions.GetRecordDiscussionsAsync(actor, workspace, list.Id, record.Id);
        Task<RecordDiscussionState> StartAsync(StartRecordDiscussionRequest request) =>
            discussions.StartRecordDiscussionAsync(actor, workspace, list.Id, record.Id, request);
        Task<RecordDiscussionState> ReplyAsync(ReplyToRecordDiscussionRequest request) =>
            discussions.ReplyToRecordDiscussionAsync(actor, workspace, list.Id, record.Id, start.ThreadId, request);
        Task<RecordDiscussionState> ResolveAsync(long version, bool resolved) =>
            discussions.SetRecordDiscussionResolutionAsync(actor, workspace, list.Id, record.Id, start.ThreadId, new(version, resolved));
        async Task<Guid?> TryReplyAsync(ReplyToRecordDiscussionRequest request)
        {
            try { await ReplyAsync(request); return request.MessageId; }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict) { return null; }
        }
    }

    public static async Task VerifyBoundsAsync(IListEngine engine, ListActor actor, Guid workspace,
        Func<Guid, Task<long>> getBytes, Func<ListLimits, IListRecordDiscussions> restrictedEngine)
    {
        var discussions = (IListRecordDiscussions)engine;
        var feed = (IListChangeFeed)engine;
        var list = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Bounded discussions", []));
        var record = await engine.CreateRecordAsync(actor, workspace, list.Id, new(Guid.NewGuid(), 1, new()));
        var operation = new StartRecordDiscussionRequest(Guid.NewGuid(), 1, "Quota test");
        var baseline = (await feed.ReadListChangesAsync(actor, workspace, list.Id)).Checkpoint;
        var bytes = await getBytes(list.Id);
        await Fails(ListFailure.Limit, () => restrictedEngine(new() { MaxWorkspaceBytes = bytes + 1 })
            .StartRecordDiscussionAsync(actor, workspace, list.Id, record.Id, operation));
        await Fails(ListFailure.Limit, () => restrictedEngine(new() { MaxAuditEvents = 1 })
            .StartRecordDiscussionAsync(actor, workspace, list.Id, record.Id, operation));
        Assert.Equal(bytes, await getBytes(list.Id));
        Assert.Empty((await feed.ReadListChangesAsync(actor, workspace, list.Id, baseline)).Changes);
        await Fails(ListFailure.Validation, () => StartAsync(operation with { Text = new string('a', 2049) }));
        await Fails(ListFailure.Validation, () => StartAsync(operation with { Text = "NUL\0" }));
        await Fails(ListFailure.Limit, () => StartAsync(operation with { Text = new string('€', 1366) }));
        var started = await StartAsync(operation);
        var after = await getBytes(list.Id);
        Assert.True(after - bytes >= operation.Text.Length);

        var reply = new ReplyToRecordDiscussionRequest(Guid.NewGuid(), started.Version, new string('é', 2048));
        await Fails(ListFailure.Limit, () => restrictedEngine(new() { MaxWorkspaceBytes = after + 1 })
            .ReplyToRecordDiscussionAsync(actor, workspace, list.Id, record.Id, started.Id, reply));
        Assert.Equal(after, await getBytes(list.Id));
        var current = started;
        for (var i = 1; i < 16; i++)
            current = await ReplyAsync(reply with { ExpectedVersion = current.Version, MessageId = Guid.NewGuid() });
        await Fails(ListFailure.Limit, () => ReplyAsync(reply with { ExpectedVersion = current.Version }));
        for (var i = 1; i < 16; i++) await StartAsync(operation with { ThreadId = Guid.NewGuid() });
        await Fails(ListFailure.Limit, () => StartAsync(operation with { ThreadId = Guid.NewGuid() }));
        var page = await discussions.GetRecordDiscussionsAsync(actor, workspace, list.Id, record.Id);
        Assert.Equal(16, page.Threads.Count);
        Assert.Equal(16, page.Threads.Single(thread => thread.State.Id == started.Id).Messages.Count);

        Task<RecordDiscussionState> StartAsync(StartRecordDiscussionRequest request) =>
            discussions.StartRecordDiscussionAsync(actor, workspace, list.Id, record.Id, request);
        Task<RecordDiscussionState> ReplyAsync(ReplyToRecordDiscussionRequest request) =>
            discussions.ReplyToRecordDiscussionAsync(actor, workspace, list.Id, record.Id, started.Id, request);
    }

    private static async Task Fails(ListFailure expected, Func<Task> operation) =>
        Assert.Equal(expected, (await Assert.ThrowsAsync<ListException>(operation)).Failure);
}
