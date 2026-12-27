using System.Data.Common;
using System.Text;
using System.Text.Json.Nodes;
using CellBridge.Lists;
using CellBridge.Lists.SqlServer;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

public sealed partial class SqlServerListEngineTests
{
    [Fact]
    public async Task InvalidActorSubjectsAndTenantsFailAsForbiddenBeforeDatabaseAccess()
    {
        var options = new DbContextOptionsBuilder<SqlServerListDbContext>()
            .UseSqlServer("Server=unused;Database=unused;Integrated Security=true").Options;
        var engine = new SqlServerListEngine(options);
        foreach (var invalid in new[] { "", " ", "line\nbreak", "\ud800", new string('x', 1025) })
        {
            await Failure(ListFailure.Forbidden, () => engine.GetListsAsync(new(invalid), Guid.NewGuid()));
            await Failure(ListFailure.Forbidden, () => engine.GetListsAsync(new("subject", invalid), Guid.NewGuid()));
        }
    }

    [Fact]
    public async Task OneReadinessCommandAndOneIndexedAccessCheckPrecedeRecordCreation()
    {
        var env = await SetupAsync();
        var list = await env.CreateListAsync();
        var observer = new ObserveListCommands();
        var engine = new SqlServerListEngine(env.OptionsWith(observer));
        await engine.CreateRecordAsync(Admin, env.Workspace, list.Id, Request(list));
        var readiness = Assert.Single(observer.Commands, text => text.Contains("HAS_PERMS_BY_NAME"));
        Assert.Contains("sys.security_policies", readiness);
        Assert.Contains("__CellBridgeListsMigrationsHistory", readiness);
        Assert.Contains("schema_version", readiness);
        Assert.Contains("sys.triggers", readiness);
        var access = Assert.Single(observer.Commands, text => text.Contains("[memberships]") || text.Contains("[list_grants]"));
        Assert.Contains("[memberships]", access);
        Assert.Contains("[list_grants]", access);
        Assert.Equal(2, access.Split("[subject_key]").Length - 1);
        Assert.Equal(2, access.Split("[subject]").Length - 1);
        Assert.Contains(observer.Commands, sql => sql.Contains("FROM [cellbridge_lists].[create_receipts]") &&
            sql.Contains("JOIN [cellbridge_lists].[records]"));
        observer.Commands.Clear();
        var field = list.Fields[0];
        await engine.QueryAsync(Admin, env.Workspace, list.Id,
            new([new(field.Id, FilterOperator.Equal, JsonValue.Create("initial"))], field.Id));
        var page = Assert.Single(observer.Commands, text => text.Contains("FROM [cellbridge_lists].[records]"));
        Assert.Contains("JSON_VALUE", page);
        Assert.DoesNotContain("scalar_key", page);
        Assert.DoesNotContain("uuid_key", page);
        Assert.DoesNotContain("key_compare", page);
    }

    [Fact]
    public async Task RuntimeChecksComputedIndexSessionOptionsOnEveryOperation()
    {
        var env = await SetupAsync();
        await using var connection = new SqlConnection(env.Runtime);
        await connection.OpenAsync();
        var engine = new SqlServerListEngine(new DbContextOptionsBuilder<SqlServerListDbContext>()
            .UseSqlServer(connection).Options);
        await engine.CheckHealthAsync();
        await using (var disable = new SqlCommand("SET NUMERIC_ROUNDABORT ON", connection))
            await disable.ExecuteNonQueryAsync();
        var error = await Assert.ThrowsAsync<ListException>(() => engine.GetListsAsync(Admin, env.Workspace));
        Assert.Equal(ListFailure.Unavailable, error.Failure);
        Assert.Contains("indexed computed columns", error.Message);
        await using (var restore = new SqlCommand("SET NUMERIC_ROUNDABORT OFF", connection))
            await restore.ExecuteNonQueryAsync();
        await engine.CheckHealthAsync();
    }

    [Fact]
    public async Task PermissionDiagnosticsIdentifyTheMissingObjectAndRecoverAfterGrant()
    {
        var env = await SetupIsolatedAsync();
        await env.Engine.CheckHealthAsync();
        var user = new SqlConnectionStringBuilder(env.Runtime).UserID;
        await using var admin = new SqlServerListDbContext(env.AdminOptions);
        await admin.Database.OpenConnectionAsync();
        var connection = (SqlConnection)admin.Database.GetDbConnection();
        await using (var revoke = new SqlCommand($"REVOKE DELETE ON cellbridge_lists.create_receipts FROM [{user}]", connection))
            await revoke.ExecuteNonQueryAsync();
        var error = await Assert.ThrowsAsync<ListException>(() => env.Engine.GetListsAsync(Admin, env.Workspace));
        Assert.Equal(ListFailure.Unavailable, error.Failure);
        Assert.Contains("DELETE on cellbridge_lists.create_receipts", error.Message);
        await using (var grant = new SqlCommand($"GRANT DELETE ON cellbridge_lists.create_receipts TO [{user}]", connection))
            await grant.ExecuteNonQueryAsync();
        await env.Engine.CheckHealthAsync();
    }

    [Fact]
    public async Task DistinctRecordWritersCanPrepareTogetherAndStaleWritersConflict()
    {
        var env = await SetupAsync();
        var list = await env.CreateListAsync();
        var first = Request(list);
        var second = Request(list);
        await env.Engine.CreateRecordAsync(Admin, env.Workspace, list.Id, first);
        await env.Engine.CreateRecordAsync(Admin, env.Workspace, list.Id, second);
        var before = await env.SnapshotAsync(list.Id);
        var pause = new PauseBeforeQuota();
        var engine = new SqlServerListEngine(env.OptionsWith(pause));
        var patch = new UpdateRecordRequest(1, 1, [new(list.Fields[0].Id, JsonValue.Create("updated"))]);
        var pending = engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, first.Id, patch);
        await pause.Entered.Task.WaitAsync(TimeSpan.FromSeconds(10));
        Task<ListRecord> stale;
        try
        {
            stale = env.Engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, first.Id, patch);
            var independent = await env.Engine.UpdateRecordAsync(Admin, env.Workspace, list.Id, second.Id, patch)
                .WaitAsync(TimeSpan.FromSeconds(5));
            Assert.Equal(2, independent.Revision);
            Assert.False(stale.IsCompleted);
        }
        finally { pause.Release.TrySetResult(); }
        Assert.Equal(2, (await pending).Revision);
        await Failure(ListFailure.Conflict, () => stale);
        var after = await env.SnapshotAsync(list.Id);
        Assert.Equal(before.Audits + 2, after.Audits);
        var actorBytes = Encoding.UTF8.GetByteCount(Admin.Subject);
        var auditBytes = 96 + actorBytes + "record.update".Length + 16;
        var historyBytes = 128 + 2 * actorBytes + Encoding.UTF8.GetByteCount(first.Values.ToJsonString());
        Assert.Equal(before.Bytes + 2 * (auditBytes + historyBytes), after.Bytes);
    }

    private sealed class ObserveListCommands : DbCommandInterceptor
    {
        internal List<string> Commands { get; } = [];
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            Commands.Add(command.CommandText);
            return ValueTask.FromResult(result);
        }
    }

    private sealed class PauseBeforeQuota : DbCommandInterceptor
    {
        internal TaskCompletionSource Entered { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal TaskCompletionSource Release { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public override async ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            if (command.CommandText.Contains("WITH (UPDLOCK)"))
            {
                Entered.TrySetResult();
                await Release.Task.WaitAsync(cancellationToken);
            }
            return result;
        }
    }
}
