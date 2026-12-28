using System.Data.Common;
using System.Text;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.SqlServer;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task ArchiveAndRestoreCommitOncePreserveDataAndUseCurrentGrants()
    {
        var env = await SetupAsync();
        var engine = env.Engine;
        var list = await env.CreateListAsync();
        var request = Request(list);
        var row = await engine.CreateRecordAsync(Admin, env.Workspace, list.Id, request);
        var deleted = await engine.CreateRecordAsync(Admin, env.Workspace, list.Id, request with { Id = Guid.NewGuid() });
        await engine.DeleteRecordAsync(Admin, env.Workspace, list.Id, deleted.Id, 1);
        var view = await engine.SaveViewAsync(Admin, env.Workspace, list.Id,
            new(Guid.NewGuid(), "Retained", new(), [list.Fields[0].Id]));
        var designer = new ListActor("archive-designer");
        var reader = new ListActor("archive-reader");
        await engine.SetMembershipAsync(Admin, env.Workspace, designer.Subject, true, false, false);
        await engine.SetMembershipAsync(Admin, env.Workspace, reader.Subject, true, false, false);
        await engine.SetListGrantAsync(Admin, env.Workspace, list.Id, reader.Subject, ListAccess.Read);
        var before = await env.SnapshotAsync(list.Id);

        var archive = new ListLifecycleRequest(1, 1);
        var archived = Assert.Single((await Task.WhenAll(AttemptArchiveAsync(), AttemptArchiveAsync())).OfType<ArchivedList>());
        Assert.Equal((list.Id, list.SchemaVersion, 2L), (archived.Id, archived.SchemaVersion, archived.LifecycleVersion));
        Assert.Equal(before with { Audits = before.Audits + 1, Bytes = before.Bytes + AuditBytes(Admin, "list.archive") },
            await env.SnapshotAsync(list.Id));
        Assert.Empty(await engine.GetListsAsync(Admin, env.Workspace));
        Assert.Empty((await engine.GetArchivedListsPageAsync(reader, env.Workspace)).Lists);
        await Failure(ListFailure.NotFound, () => engine.GetListAsync(Admin, env.Workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.GetWriteDefinitionAsync(Admin, env.Workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.GetExportVersionAsync(Admin, env.Workspace, list.Id));
        await Failure(ListFailure.NotFound, () => engine.QueryAsync(Admin, env.Workspace, list.Id, new(AfterRecordId: row.Id)));
        await Failure(ListFailure.NotFound, () => engine.CreateRecordAsync(Admin, env.Workspace, list.Id, request));
        await Failure(ListFailure.NotFound, () => engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, row.Id, new(1, 1, [])));
        await Failure(ListFailure.NotFound, () => engine.DeleteViewAsync(Admin, env.Workspace, list.Id, view.Id, view.Version));
        await Failure(ListFailure.NotFound, () => engine.GetRecordHistoryAsync(Admin, env.Workspace, list.Id, deleted.Id));
        await Failure(ListFailure.NotFound, () => engine.GetRecordRevisionAsync(Admin, env.Workspace, list.Id, deleted.Id, 1));
        await Failure(ListFailure.NotFound, () => engine.RestoreRecordAsync(Admin, env.Workspace, list.Id, deleted.Id, new(1, 2, 1)));
        await Failure(ListFailure.Conflict, () => engine.CreateListAsync(Admin, env.Workspace,
            new(list.Id, "Same ID", list.Fields)));

        var recover = new ListLifecycleRequest(1, 2);
        var limited = new SqlServerListEngine(env.RuntimeOptions, new ListLimits { MaxAuditEvents = before.Audits + 1 });
        await Failure(ListFailure.Limit, () => limited.RestoreListAsync(Admin, env.Workspace, list.Id, recover));
        Assert.Equal(archived, Assert.Single((await engine.GetArchivedListsPageAsync(Admin, env.Workspace)).Lists));
        await engine.SetListGrantAsync(Admin, env.Workspace, list.Id, designer.Subject, ListAccess.Design);
        await engine.SetListGrantAsync(Admin, env.Workspace, list.Id, Admin.Subject, ListAccess.Read);
        await Failure(ListFailure.NotFound, () => engine.RestoreListAsync(Admin, env.Workspace, list.Id, recover));
        Assert.Equal(archived, Assert.Single((await engine.GetArchivedListsPageAsync(designer, env.Workspace)).Lists));
        var restored = await engine.RestoreListAsync(designer, env.Workspace, list.Id, recover);
        Assert.Equal((list.SchemaVersion, 3L), (restored.SchemaVersion, restored.LifecycleVersion));
        Assert.Equal(view.Id, Assert.Single(await engine.GetViewsAsync(reader, env.Workspace, list.Id)).Id);
        Assert.Equal(row.Number, (await engine.GetRecordAsync(reader, env.Workspace, list.Id, row.Id)).Number);
        Assert.Equal(deleted.Id, Assert.Single((await engine.GetDeletedRecordsAsync(reader, env.Workspace, list.Id)).Records).Id);
        Assert.Equal(deleted.Id, (await engine.GetRecordRevisionAsync(reader, env.Workspace, list.Id, deleted.Id, 1)).Id);
        Assert.Equal(new[] { ("list.restore", designer.Subject, 3L), ("list.archive", Admin.Subject, 2L) },
            (await engine.GetAuditAsync(Admin, env.Workspace)).Where(row => row.Action is "list.archive" or "list.restore")
                .Select(row => (row.Action, row.Actor, row.Revision!.Value)));

        async Task<ArchivedList?> AttemptArchiveAsync()
        {
            try { return await engine.ArchiveListAsync(Admin, env.Workspace, list.Id, archive); }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict) { return null; }
        }
    }

    [Fact]
    public async Task ArchiveAndCrossListReferenceAssignmentCannotBothCommit()
    {
        var env = await SetupAsync();
        var engine = env.Engine;
        var target = await env.CreateListAsync();
        var targetRecord = await engine.CreateRecordAsync(Admin, env.Workspace, target.Id, Request(target));
        var field = new ListField(Guid.NewGuid(), "Target", ListFieldType.Reference, ReferenceListId: target.Id);
        var source = await engine.CreateListAsync(Admin, env.Workspace, new(Guid.NewGuid(), "Source", [field]));
        var reference = new CreateRecordRequest(Guid.NewGuid(), 1,
            new JsonObject { [field.Id.ToString()] = targetRecord.Id.ToString() });
        var attemptArchive = ArchiveAsync();
        var attemptAssignment = AssignAsync();
        Assert.NotEqual(await attemptArchive, await attemptAssignment);

        if (await attemptAssignment)
        {
            await engine.ArchiveListAsync(Admin, env.Workspace, source.Id, new(1, 1));
            await engine.ArchiveListAsync(Admin, env.Workspace, target.Id, new(1, 1));
            await Failure(ListFailure.Conflict, () => engine.RestoreListAsync(Admin, env.Workspace, source.Id, new(1, 2)));
            await engine.RestoreListAsync(Admin, env.Workspace, target.Id, new(1, 2));
            await engine.RestoreListAsync(Admin, env.Workspace, source.Id, new(1, 2));
            Assert.Equal(targetRecord.Id, (await engine.ResolveReferenceAsync(Admin, env.Workspace, source.Id,
                reference.Id, field.Id)).RecordId);
        }
        else
        {
            await Failure(ListFailure.NotFound, () => engine.ResolveReferenceAsync(Admin, env.Workspace, source.Id,
                reference.Id, field.Id));
            await engine.RestoreListAsync(Admin, env.Workspace, target.Id, new(1, 2));
            await engine.CreateRecordAsync(Admin, env.Workspace, source.Id, reference);
        }

        async Task<bool> ArchiveAsync()
        {
            try { await engine.ArchiveListAsync(Admin, env.Workspace, target.Id, new(1, 1)); return true; }
            catch (ListException exception) when (exception.Failure == ListFailure.Conflict) { return false; }
        }

        async Task<bool> AssignAsync()
        {
            try { await engine.CreateRecordAsync(Admin, env.Workspace, source.Id, reference); return true; }
            catch (ListException exception) when (exception.Failure == ListFailure.NotFound) { return false; }
        }
    }

    [Fact]
    public async Task HostReferenceCreateWaitsForArchiveAfterInboundReferenceCheck()
    {
        var env = await SetupAsync();
        var workspace = Guid.NewGuid();
        var actor = new ListActor("host", "tenant");
        var policy = new HostPolicy("policy");
        await SqlServerListSetup.RegisterHostWorkspaceAsync(env.AdminOptions, workspace, "Host", policy.PolicyDomain, actor.TenantId!);
        var engine = new SqlServerListEngine(env.RuntimeOptions, null, policy);
        var target = await engine.CreateListAsync(actor, workspace, NewListRequest());
        var targetRecord = await engine.CreateRecordAsync(actor, workspace, target.Id, Request(target));
        var field = new ListField(Guid.NewGuid(), "Target", ListFieldType.Reference, ReferenceListId: target.Id);
        var source = await engine.CreateListAsync(actor, workspace, new(Guid.NewGuid(), "Source", [field]));
        var reference = new CreateRecordRequest(Guid.NewGuid(), 1,
            new JsonObject { [field.Id.ToString("D")] = targetRecord.Id.ToString("D") });

        // The archive found no inbound references but has yet to update the target list.
        var pause = new PauseBeforeArchiveUpdate();
        var archiver = new SqlServerListEngine(env.OptionsWith(pause), null, new HostPolicy(policy.PolicyDomain));
        var archive = archiver.ArchiveListAsync(actor, workspace, target.Id, new(1, 1));
        try
        {
            await pause.Reached.Task.WaitAsync(TimeSpan.FromSeconds(10));
            var limited = new SqlServerListEngine(env.RuntimeOptions,
                new ListLimits { StatementTimeout = TimeSpan.FromMilliseconds(500) }, policy);
            var failure = await Assert.ThrowsAsync<ListException>(() => limited.CreateRecordAsync(actor, workspace, source.Id, reference));
            Assert.Equal(ListFailure.Unavailable, failure.Failure);
            Assert.Contains("CellBridge Lists coordination failed.", failure.Message);
        }
        finally
        {
            pause.Release.TrySetResult();
            await archive;
        }

        Assert.Equal(target.Id, (await archive).Id);
        await Failure(ListFailure.NotFound, () => engine.CreateRecordAsync(actor, workspace, source.Id, reference));
        Assert.Empty((await engine.QueryAsync(actor, workspace, source.Id, new())).Records);
    }

    [Fact]
    public async Task HostArchivedPagingAndRecoveryRequireUseListsAndDesign()
    {
        var env = await SetupAsync();
        var workspace = Guid.NewGuid();
        var actor = new ListActor("host", "tenant");
        var policy = new HostPolicy("policy");
        await SqlServerListSetup.RegisterHostWorkspaceAsync(env.AdminOptions, workspace, "Host", "policy", "tenant");
        var engine = new SqlServerListEngine(env.RuntimeOptions, null, policy);
        var first = await engine.CreateListAsync(actor, workspace, NewListRequest() with
            { Id = Guid.Parse("10000000-0000-0000-0000-000000000001") });
        var second = await engine.CreateListAsync(actor, workspace, NewListRequest() with
            { Id = Guid.Parse("10000000-0000-0000-0000-000000000002") });
        await engine.ArchiveListAsync(actor, workspace, first.Id, new(1, 1));
        await engine.ArchiveListAsync(actor, workspace, second.Id, new(1, 1));

        policy.Allow = request => request.ListId != first.Id || request.Action != ListAuthorizationAction.Design;
        var denied = await engine.GetArchivedListsPageAsync(actor, workspace, candidateLimit: 1);
        Assert.Empty(denied.Lists);
        Assert.NotNull(denied.Continuation);
        var allowed = await engine.GetArchivedListsPageAsync(actor, workspace, denied.Continuation, candidateLimit: 1);
        Assert.Equal(second.Id, Assert.Single(allowed.Lists).Id);
        Assert.Null(allowed.Continuation);
        await Failure(ListFailure.Validation, () => engine.GetListsPageAsync(actor, workspace, denied.Continuation));
        Assert.Empty(await engine.GetListsAsync(actor, workspace));
        await Failure(ListFailure.NotFound, () => engine.RestoreListAsync(actor, workspace, first.Id, new(1, 2)));
        policy.Allow = request => request.Action != ListAuthorizationAction.UseLists;
        await Failure(ListFailure.Forbidden, () => engine.GetArchivedListsPageAsync(actor, workspace));
        await Failure(ListFailure.Forbidden, () => engine.RestoreListAsync(actor, workspace, second.Id, new(1, 2)));
        policy.Allow = request => request.Action != ListAuthorizationAction.Read;
        Assert.Equal(second.Id, (await engine.RestoreListAsync(actor, workspace, second.Id, new(1, 2))).Id);
        await Failure(ListFailure.NotFound, () => engine.GetListAsync(actor, workspace, second.Id));
    }

    private static long AuditBytes(ListActor actor, string action) =>
        96 + Encoding.UTF8.GetByteCount(actor.Subject) + Encoding.UTF8.GetByteCount(action);

    private sealed class PauseBeforeArchiveUpdate : DbCommandInterceptor
    {
        public TaskCompletionSource Reached { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public TaskCompletionSource Release { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public override async ValueTask<InterceptionResult<int>> NonQueryExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<int> result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.Contains("UPDATE ", StringComparison.Ordinal) &&
                command.CommandText.Contains("[cellbridge_lists].[lists]", StringComparison.Ordinal) &&
                command.CommandText.Contains("[archived_utc]", StringComparison.Ordinal))
            {
                Reached.TrySetResult();
                await Release.Task.WaitAsync(cancellationToken);
            }
            return result;
        }
    }
}
