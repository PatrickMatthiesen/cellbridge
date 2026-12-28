using System.Reflection;
using System.Text.Json.Nodes;
using CellBridge.Lists;

namespace CellBridge.Lists.Tests;

public sealed class ListPageRefreshTests
{
    private static readonly Guid Workspace = Id(101);
    private static readonly Guid ListId = Id(102);
    private static readonly ListField Title = new(Id(103), "Title", ListFieldType.Text);
    private static readonly ListField Rank = new(Id(104), "Rank", ListFieldType.Integer);
    private static readonly ListField Open = new(Id(105), "Open", ListFieldType.Boolean);
    private static readonly ListActor Actor = new("test:reader", "test:tenant");

    [Fact]
    public async Task Takes_baseline_before_query_and_an_idle_poll_only_advances_the_feed()
    {
        var (engine, stub) = Create();
        var record = Record(1);
        stub.Rows = [record];

        var initial = await Refresh(engine);

        Assert.Equal(ListPageRefreshStatus.Reloaded, initial.Status);
        Assert.Same(record, Assert.Single(initial.Page!.Records));
        Assert.Equal(Checkpoint(1), initial.Checkpoint);
        Assert.Equal(["feed", "query"], stub.Calls);
        Assert.Null(Assert.Single(stub.FeedCalls).Checkpoint);

        stub.Calls.Clear();
        stub.Batch = Batch(7);
        var idle = await Refresh(engine, initial.Checkpoint);

        Assert.Equal(ListPageRefreshStatus.Unchanged, idle.Status);
        Assert.Null(idle.Page);
        Assert.Equal(Checkpoint(7), idle.Checkpoint);
        Assert.Equal(["feed"], stub.Calls);
        Assert.Equal(initial.Checkpoint!.Feed, stub.FeedCalls[^1].Checkpoint);
        Assert.False(idle.HasMore);
    }

    [Fact]
    public async Task A_change_during_initial_loading_remains_available_to_the_next_poll()
    {
        var (engine, stub) = Create();
        var row = Record(1);
        stub.OnCall = operation =>
        {
            if (operation != "query") return;
            stub.Rows = [row];
            stub.Batch = Batch(2, Change("record.create", row.Id, row.Revision));
        };

        var initial = await Refresh(engine);
        var refreshed = await Refresh(engine, initial.Checkpoint);

        Assert.Equal(Checkpoint(1), initial.Checkpoint);
        Assert.Same(row, Assert.Single(initial.Page!.Records));
        Assert.Equal(ListPageRefreshStatus.Reloaded, refreshed.Status);
        Assert.Same(row, Assert.Single(refreshed.Page!.Records));
        Assert.Equal(Checkpoint(2), refreshed.Checkpoint);
        Assert.Equal(["feed", "query", "feed", "query"], stub.Calls);
    }

    [Theory]
    [InlineData("record.create")]
    [InlineData("record.update")]
    [InlineData("record.restore")]
    [InlineData("record.delete")]
    public async Task Mutations_reload_the_same_filtered_sorted_keyset_window(string kind)
    {
        var (engine, stub) = Create();
        var anchor = Record(1, rank: 0);
        var previous = Record(2, rank: 2);
        var later = Record(3, rank: 3);
        var incoming = Record(4, rank: 1, revision: 3);
        var hidden = Record(5, rank: 1, open: false);
        var query = new ListQuery([new(Open.Id, FilterOperator.Equal, JsonValue.Create(true))],
            AfterRecordId: anchor.Id, Limit: 1, SortFields: [new(Rank.Id)]);
        stub.Rows = [later, hidden, anchor, previous];
        var initial = await Refresh(engine, query: query);
        Assert.Same(previous, Assert.Single(initial.Page!.Records));

        stub.Calls.Clear();
        if (kind == "record.delete")
        {
            stub.Rows = [later, hidden, anchor];
            stub.Batch = Batch(2, Change(kind, previous.Id, 2));
        }
        else
        {
            stub.Rows = [later, hidden, incoming, anchor, previous];
            stub.Batch = Batch(2, Change(kind, incoming.Id, incoming.Revision)) with { HasMore = kind == "record.create" };
        }

        var refreshed = await Refresh(engine, initial.Checkpoint, query, [new(previous.Id, previous.Revision)]);

        Assert.Equal(ListPageRefreshStatus.Reloaded, refreshed.Status);
        Assert.Same(kind == "record.delete" ? later : incoming, Assert.Single(refreshed.Page!.Records));
        Assert.Equal(kind == "record.delete" ? null : incoming.Id, refreshed.Page.NextRecordId);
        Assert.Equal(new ListPageRefreshDraftImpact(previous.Id, false, kind == "record.delete"),
            Assert.Single(refreshed.AffectedDrafts));
        Assert.Equal(kind == "record.create", refreshed.HasMore);
        Assert.Equal(["feed", "query"], stub.Calls);
        Assert.All(stub.Queries, used => Assert.Same(query, used));
    }

    [Fact]
    public async Task Previews_divergent_edits_and_keeps_server_values_and_caller_drafts_separate()
    {
        var (engine, stub) = Create();
        var original = Record(1, title: "before", rank: 1);
        var filtered = Record(2, rank: 2);
        var unchanged = Record(3, rank: 3);
        var current = Record(1, title: "server", rank: 1, revision: 2);
        stub.Rows = [current, filtered with { Values = Record(2, open: false).Values, Revision = 2 }, unchanged];
        stub.Batch = Batch(3, Change("record.update", current.Id), Change("record.update", filtered.Id));
        var query = new ListQuery([new(Open.Id, FilterOperator.Equal, JsonValue.Create(true))]);
        var localTitle = JsonValue.Create("draft");
        var localRank = JsonValue.Create(9);
        var edit = new MergeRequest(1, original.Values, [new(Title.Id, localTitle), new(Rank.Id, localRank)]);

        var refreshed = await Refresh(engine, Checkpoint(1), query,
            [new(original.Id, 1, edit), new(filtered.Id, 1), new(unchanged.Id, 1)]);

        Assert.Equal(["feed", "query", "schema"], stub.Calls);
        Assert.Collection(refreshed.Page!.Records, row => Assert.Same(current, row), row => Assert.Same(unchanged, row));
        Assert.Collection(refreshed.AffectedDrafts,
            impact =>
            {
                Assert.Equal(original.Id, impact.RecordId);
                Assert.True(impact.InWindow);
                Assert.False(impact.DeleteObserved);
                Assert.Null(impact.PreviewFailure);
                var preview = Assert.IsType<MergePreview>(impact.Preview);
                Assert.Equal(current.Revision, preview.CurrentRevision);
                var conflict = Assert.Single(preview.Fields, field => field.Conflict);
                Assert.Equal(Title.Id, conflict.FieldId);
                Assert.Equal("before", conflict.OriginalValue!.GetValue<string>());
                Assert.Equal("server", conflict.CurrentValue!.GetValue<string>());
                Assert.Equal("draft", conflict.ProposedValue!.GetValue<string>());
                var suggestion = Assert.Single(preview.SuggestedChanges);
                Assert.Equal(Rank.Id, suggestion.FieldId);
                Assert.Equal(9, suggestion.Value!.GetValue<int>());
            },
            impact => Assert.Equal(new ListPageRefreshDraftImpact(filtered.Id, false, false), impact));
        Assert.Equal("server", current.Values[Title.Id.ToString()]!.GetValue<string>());
        Assert.Equal(1, current.Values[Rank.Id.ToString()]!.GetValue<int>());
        Assert.Equal("before", edit.OriginalValues[Title.Id.ToString()]!.GetValue<string>());
        Assert.Equal("draft", localTitle!.GetValue<string>());
        Assert.Equal(9, localRank!.GetValue<int>());
    }

    [Fact]
    public async Task Returns_the_page_when_a_draft_is_incomplete_or_needs_a_schema_rebase()
    {
        var (engine, stub) = Create();
        var row = Record(1, revision: 2);
        var other = Record(2);
        stub.Rows = [row, other];
        var incomplete = new MergeRequest(1, row.Values, [new(Id(999), JsonValue.Create("unknown"))]);
        var oldSchema = new MergeRequest(0, other.Values, []);

        var result = await Refresh(engine, drafts: [new(row.Id, 1, incomplete), new(other.Id, 1, oldSchema)]);

        Assert.Equal(ListPageRefreshStatus.Reloaded, result.Status);
        Assert.Equal([row, other], result.Page!.Records);
        Assert.Collection(result.AffectedDrafts,
            impact => Assert.Equal(new ListPageRefreshDraftImpact(row.Id, true, false,
                PreviewFailure: ListFailure.Validation), impact),
            impact => Assert.Equal(new ListPageRefreshDraftImpact(other.Id, true, false,
                PreviewFailure: ListFailure.Conflict), impact));
    }

    [Fact]
    public async Task Discussion_changes_at_the_same_revision_invalidate_without_a_query_and_keep_has_more()
    {
        var (engine, stub) = Create();
        var row = Record(1);
        stub.Batch = Batch(3, Change("record.discussion", row.Id, row.Revision),
            Change("record.discussion", row.Id, row.Revision)) with { HasMore = true };

        var first = await Refresh(engine, Checkpoint(1), drafts: [new(row.Id, row.Revision)], changeLimit: 2);

        Assert.Equal(ListPageRefreshStatus.Unchanged, first.Status);
        Assert.Equal([row.Id], first.InvalidatedDiscussions);
        Assert.Empty(first.AffectedDrafts);
        Assert.True(first.HasMore);
        Assert.Equal(["feed"], stub.Calls);
        Assert.Equal((Checkpoint(1).Feed, 2), Assert.Single(stub.FeedCalls));

        var other = Record(2);
        stub.Batch = Batch(4, Change("record.discussion", other.Id, other.Revision));
        var second = await Refresh(engine, first.Checkpoint, changeLimit: 2);
        Assert.Equal([other.Id], second.InvalidatedDiscussions);
        Assert.False(second.HasMore);
        Assert.Equal(Checkpoint(4), second.Checkpoint);
        Assert.Equal(["feed", "feed"], stub.Calls);
    }

    [Theory]
    [InlineData("reset")]
    [InlineData("schema.publish")]
    [InlineData("unknown")]
    [InlineData("different scope")]
    [InlineData("no progress")]
    [InlineData("too many changes")]
    public async Task Feed_invalidation_discards_the_entire_batch(string reason)
    {
        var (engine, stub) = Create();
        var id = Record(1).Id;
        var discussion = Change("record.discussion", id);
        stub.Batch = reason switch
        {
            "reset" => new([discussion], null, false, true),
            "schema.publish" => Batch(3, discussion, new("schema.publish", null, 2, default)),
            "unknown" => Batch(3, discussion, Change("new.kind", id)),
            "different scope" => Batch(2, discussion) with { Checkpoint = Checkpoint(2).Feed with { Scope = "other" } },
            "no progress" => Batch(1, discussion) with { HasMore = true },
            _ => Batch(4, discussion, discussion, discussion)
        };

        var result = await Refresh(engine, Checkpoint(1), changeLimit: 2);

        AssertInvalidated(ListPageRefreshStatus.RebaselineRequired, result);
        Assert.Equal(["feed"], stub.Calls);
    }

    [Theory]
    [InlineData("schema")]
    [InlineData("lifecycle")]
    [InlineData("missing anchor")]
    [InlineData("cross-workspace")]
    [InlineData("cross-list")]
    [InlineData("too many records")]
    public async Task A_stale_or_out_of_scope_query_returns_no_server_data(string reason)
    {
        var (engine, stub) = Create();
        var row = Record(1);
        stub.Batch = Batch(2, Change("record.update", row.Id));
        stub.Rows = [row];
        stub.AlterPage = page => reason switch
        {
            "schema" => page with { SchemaVersion = 2 },
            "lifecycle" => page with { LifecycleVersion = 3 },
            "cross-workspace" => page with { Records = [row with { WorkspaceId = Id(999) }] },
            "cross-list" => page with { Records = [row with { ListId = Id(999) }] },
            "too many records" => page with { Records = [row, Record(2)] },
            _ => page
        };
        var query = new ListQuery(AfterRecordId: reason == "missing anchor" ? Id(999) : null, Limit: 1);

        var result = await Refresh(engine, Checkpoint(1), query);

        AssertInvalidated(ListPageRefreshStatus.RebaselineRequired, result);
        Assert.Equal(["feed", "query"], stub.Calls);
    }

    [Theory]
    [InlineData("feed", ListFailure.NotFound, ListPageRefreshStatus.AccessLost)]
    [InlineData("feed", ListFailure.Validation, ListPageRefreshStatus.RebaselineRequired)]
    [InlineData("query", ListFailure.Forbidden, ListPageRefreshStatus.AccessLost)]
    [InlineData("schema", ListFailure.NotFound, ListPageRefreshStatus.AccessLost)]
    public async Task Fails_closed_when_authorization_declines_any_read(string operation, ListFailure failure,
        ListPageRefreshStatus status)
    {
        var (engine, stub) = Create();
        var row = Record(1, revision: 2);
        stub.Batch = Batch(2, Change("record.update", row.Id), Change("record.discussion", row.Id));
        stub.Rows = [row];
        stub.FailOperation = operation;
        stub.Failure = failure;

        var result = await Refresh(engine, Checkpoint(1), drafts: [new(row.Id, 1, new(1, row.Values, []))]);

        AssertInvalidated(status, result);
        Assert.Equal(operation, stub.Calls[^1]);
    }

    [Fact]
    public async Task Rejects_another_list_and_a_schema_changed_during_preview()
    {
        var (engine, stub) = Create();
        var checkpoint = Checkpoint(1);
        var other = checkpoint with { Feed = checkpoint.Feed with { ListId = Id(999) } };
        AssertInvalidated(ListPageRefreshStatus.RebaselineRequired, await Refresh(engine, other));
        Assert.Empty(stub.Calls);

        var row = Record(1, revision: 2);
        stub.Rows = [row];
        stub.Batch = Batch(2, Change("record.update", row.Id));
        stub.PreviewDefinition = stub.Definition with { SchemaVersion = 2 };
        AssertInvalidated(ListPageRefreshStatus.RebaselineRequired,
            await Refresh(engine, checkpoint, drafts: [new(row.Id, 1, new(1, row.Values, []))]));
        Assert.Equal(["feed", "query", "schema"], stub.Calls);
    }

    [Fact]
    public async Task Checks_bounds_before_reads_and_passes_custom_limits_to_the_feed()
    {
        var (engine, stub) = Create();
        var limits = new ListLimits { MaxPageSize = 1 };
        var query = new ListQuery(Limit: 1);

        await Reject(Refresh(engine, limits: limits));
        await Reject(Refresh(engine, query: query, changeLimit: 2, limits: limits));
        await Reject(Refresh(engine, query: query, changeLimit: 0, limits: limits));
        await Reject(Refresh(engine, query: query, drafts: [new(Id(1), 1), new(Id(2), 1)], limits: limits));
        Assert.Empty(stub.Calls);

        await Refresh(engine, query: query, limits: limits);
        Assert.Equal(((ListChangeCheckpoint?)null, 1), Assert.Single(stub.FeedCalls));

        static async Task Reject(Task<ListPageRefreshResult> task) =>
            Assert.Equal(ListFailure.Limit, (await Assert.ThrowsAsync<ListException>(() => task)).Failure);
    }

    [Fact]
    public async Task The_helper_requires_opt_in_feed_support_and_never_uses_an_untracked_query()
    {
        var engine = DispatchProxy.Create<IListEngine, EngineStub>();

        var error = await Assert.ThrowsAsync<ListException>(() => Refresh(engine));

        Assert.Equal(ListFailure.NotSupported, error.Failure);
        Assert.Empty(((EngineStub)(object)engine).Calls);
    }

    [Theory]
    [InlineData("feed")]
    [InlineData("query")]
    [InlineData("schema")]
    public async Task Observes_cancellation_at_each_read_and_stops_before_the_next_operation(string operation)
    {
        using var cancellation = new CancellationTokenSource();
        var (engine, stub) = Create();
        var row = Record(1, revision: 2);
        stub.Rows = [row];
        stub.ExpectedCancellation = cancellation.Token;
        stub.OnCall = name =>
        {
            if (name == operation) cancellation.Cancel();
        };
        stub.Batch = Batch(2, Change("record.update", row.Id));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            Refresh(engine, Checkpoint(1), drafts: [new(row.Id, 1, new(1, row.Values, []))], ct: cancellation.Token));

        Assert.Equal(operation, stub.Calls[^1]);
    }

    private static void AssertInvalidated(ListPageRefreshStatus status, ListPageRefreshResult result)
    {
        Assert.Equal(status, result.Status);
        Assert.Null(result.Page);
        Assert.Null(result.Checkpoint);
        Assert.Empty(result.AffectedDrafts);
        Assert.Empty(result.InvalidatedDiscussions);
        Assert.False(result.HasMore);
    }

    private static Guid Id(int number) => new(number, 0, 0, new byte[8]);

    private static ListRecord Record(int id, string title = "title", int rank = 1, bool open = true, long revision = 1) =>
        new(Id(id), Workspace, ListId, 1, revision, id, new JsonObject
        {
            [Title.Id.ToString()] = title,
            [Rank.Id.ToString()] = rank,
            [Open.Id.ToString()] = open
        }, default, default, Actor.Subject, Actor.Subject);

    private static ListChange Change(string kind, Guid id, long revision = 2) => new(kind, id, revision, default);

    private static ListPageRefreshCheckpoint Checkpoint(long position) =>
        new(new(Workspace, ListId, "actor-scope", position), 1, 2);

    private static ListChangePage Batch(long position, params ListChange[] changes) =>
        new(changes, Checkpoint(position).Feed, false, false);

    private static Task<ListPageRefreshResult> Refresh(IListEngine engine, ListPageRefreshCheckpoint? checkpoint = null,
        ListQuery? query = null, IReadOnlyList<ListPageRefreshDraft>? drafts = null, int? changeLimit = null,
        ListLimits? limits = null, CancellationToken ct = default) =>
        engine.RefreshPageAsync(Actor, Workspace, ListId, query ?? new(), checkpoint, drafts, changeLimit, limits, ct);

    private static (IListEngine Engine, EngineStub Stub) Create()
    {
        var engine = DispatchProxy.Create<IRefreshEngine, EngineStub>();
        return (engine, (EngineStub)(object)engine);
    }

    public interface IRefreshEngine : IListEngine, IListChangeFeed;

    public class EngineStub : DispatchProxy
    {
        internal ListDefinition Definition { get; } = new(ListId, Workspace, "Tasks", 1, [Title, Rank, Open])
        { LifecycleVersion = 2 };
        internal ListDefinition? PreviewDefinition { get; set; }
        internal ListChangePage Batch { get; set; } = ListPageRefreshTests.Batch(1);
        internal IReadOnlyList<ListRecord> Rows { get; set; } = [];
        internal Func<RecordPage, RecordPage>? AlterPage { get; set; }
        internal string? FailOperation { get; set; }
        internal ListFailure Failure { get; set; }
        internal CancellationToken ExpectedCancellation { get; set; }
        internal Action<string>? OnCall { get; set; }
        internal List<string> Calls { get; } = [];
        internal List<ListQuery> Queries { get; } = [];
        internal List<(ListChangeCheckpoint? Checkpoint, int Limit)> FeedCalls { get; } = [];

        protected override object Invoke(MethodInfo? method, object?[]? args)
        {
            Assert.Same(Actor, args![0]);
            Assert.Equal(Workspace, args[1]);
            Assert.Equal(ListId, args[2]);
            Assert.Equal(ExpectedCancellation, args[^1]);
            var operation = method!.Name switch
            {
                nameof(IListChangeFeed.ReadListChangesAsync) => "feed",
                nameof(IListEngine.QueryAsync) => "query",
                nameof(IListEngine.GetListAsync) => "schema",
                _ => throw new InvalidOperationException(method.Name)
            };
            Calls.Add(operation);
            OnCall?.Invoke(operation);
            if (FailOperation == operation) throw new ListException(Failure, "Simulated read failure.");
            if (operation == "feed")
            {
                FeedCalls.Add(((ListChangeCheckpoint?)args[3], (int)args[4]!));
                return Task.FromResult(Batch);
            }
            if (operation == "schema") return Task.FromResult(PreviewDefinition ?? Definition);

            var query = (ListQuery)args[3]!;
            Queries.Add(query);
            var page = ListQueryEvaluator.Query(Definition, Rows, query, new()) with
            { LifecycleVersion = Definition.LifecycleVersion };
            return Task.FromResult(AlterPage?.Invoke(page) ?? page);
        }
    }
}
