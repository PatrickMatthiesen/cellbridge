using System.Text.Json.Nodes;
using CellBridge.Lists.PostgreSql;
using CellBridge.Tests;

namespace CellBridge.Lists.PostgreSql.Tests;

[Collection("lists-postgresql")]
public sealed class ListRollupTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task Rollups_verify_the_currently_authorized_parent_selection() =>
        await ListRollupScenario.VerifyAsync(database.Engine, await database.NewWorkspaceAsync("List rollups"), database.AdminActor);

    [PostgreSqlFact]
    public async Task Rollups_honor_host_denials_and_detect_a_committed_revision_during_paging()
    {
        var workspace = Guid.NewGuid();
        var owner = new ListActor("rollup:owner", "rollup:tenant");
        var reader = owner with { Subject = "rollup:reader" };
        var policy = new RollupPolicy(reader.Subject);
        await PostgreSqlListSetup.RegisterHostWorkspaceAsync(database.AdminSource!, workspace,
            "Rollup host authorization", policy.PolicyDomain, owner.TenantId!);
        var limits = new ListLimits { MaxPageSize = 1 };
        var engine = new PostgreSqlListEngine(database.RuntimeSource!, limits, policy);
        var projects = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Projects",
            [new(Guid.NewGuid(), "Title", ListFieldType.Text)]));
        var project = await engine.CreateRecordAsync(owner, workspace, projects.Id, new(Guid.NewGuid(), 1, []));
        var reference = new ListField(Guid.NewGuid(), "Project", ListFieldType.Reference, ReferenceListId: projects.Id);
        var amount = new ListField(Guid.NewGuid(), "Budget", ListFieldType.Integer);
        var tasks = await engine.CreateListAsync(owner, workspace, new(Guid.NewGuid(), "Tasks", [reference, amount]));
        var first = await AddTask(new Guid("00000000-0000-0000-0000-000000000001"));
        await AddTask(new Guid("00000000-0000-0000-0000-000000000002"));
        var request = new ListRollupRequest(1, 1, reference.Id, [project.Id], new(Limit: 1),
            [new(amount.Id, ListSummaryOperator.Sum)]);

        foreach (var list in new[] { projects, tasks })
        {
            policy.DeniedList = list.Id;
            var denied = await Assert.ThrowsAsync<ListException>(() => Read());
            Assert.Equal(ListFailure.NotFound, denied.Failure);
        }
        policy.DeniedList = null;
        Assert.Equal("2", Assert.Single(Assert.Single((await Read()).Parents).Summary.Values));

        policy.GatedList = tasks.Id;
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var reading = Read(timeout.Token);
        try
        {
            await policy.SecondPage.Task.WaitAsync(timeout.Token);
            await engine.UpdateRecordAsync(owner, workspace, tasks.Id, first.Id,
                new(first.Revision, 1, [new(amount.Id, JsonValue.Create(9))]), timeout.Token);
        }
        finally { policy.Resume.TrySetResult(); }
        var changed = await Assert.ThrowsAsync<ListException>(() => reading);
        Assert.Equal(ListFailure.Conflict, changed.Failure);
        Assert.Equal("10", Assert.Single(Assert.Single((await Read()).Parents).Summary.Values));

        Task<ListRollupResult> Read(CancellationToken ct = default) =>
            engine.RollupAsync(reader, workspace, tasks.Id, request, limits, ct);
        Task<CreateRecordResult> AddTask(Guid id) => engine.CreateRecordAsync(owner, workspace, tasks.Id,
            new(id, 1, new() { [reference.Id.ToString("D")] = project.Id.ToString("D"), [amount.Id.ToString("D")] = 1 }));
    }

    private sealed class RollupPolicy(string reader) : IListAuthorizationProvider
    {
        private int childReads;
        public string PolicyDomain => "list-rollup-tests";
        public Guid? DeniedList { get; set; }
        public Guid? GatedList { get; set; }
        public TaskCompletionSource SecondPage { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Resume { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public async ValueTask<ListAuthorizationDecision> AuthorizeAsync(ListAuthorizationRequest request,
            CancellationToken ct = default)
        {
            if (request.Subject == reader && request.Action == ListAuthorizationAction.Read)
            {
                if (request.ListId == DeniedList) return new(false);
                // The child version, definition and first page precede the second page read.
                if (request.ListId == GatedList && Interlocked.Increment(ref childReads) == 4)
                {
                    SecondPage.TrySetResult();
                    await Resume.Task.WaitAsync(ct);
                }
            }
            return new(true);
        }
    }
}
