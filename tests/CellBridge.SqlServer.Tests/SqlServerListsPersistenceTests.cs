using System.Security.Cryptography;
using System.Text.Json;
using CellBridge.Lists.SqlServer;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;
using System.Data;
using System.Data.Common;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerListsPersistenceTests(SqlServerFixture fixture)
{
    private DbContextOptions<SqlServerListDbContext> Options(string? connection = null) =>
        new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(connection ?? database,
            sql => sql.MigrationsHistoryTable(SqlServerListDbContext.MigrationsHistoryTable, SqlServerListDbContext.Schema)).Options;

    private string database = null!;
    private string runtime = null!;

    private readonly Guid first = Guid.NewGuid();
    private readonly Guid second = Guid.NewGuid();
    private readonly Guid list = Guid.NewGuid();
    private readonly Guid record = Guid.NewGuid();
    private readonly string[] subjects = ["actor", "actor ", "ACTOR", "\U0001F680", new string('x', 1024)];
    private readonly string json = JsonSerializer.Serialize(new Dictionary<string, object?>
    {
        ["text"] = "\U0001F680 e\u0301 trailing ", ["integer"] = long.MaxValue,
        ["decimal"] = 1234567890123456.123456789012m, ["bool"] = true, ["null"] = null,
        ["long"] = new string('y', 5001)
    });

    [Fact]
    public async Task ListMigrationsAreExplicitConcurrentAndIndependentOfDocumentStorage()
    {
        database = await fixture.CreateDatabaseAsync();
        var options = Options();
        var migrator = new SqlServerListMigrator(options);
        await using (var untouched = new SqlServerListDbContext(options))
            Assert.Empty(await untouched.Database.GetAppliedMigrationsAsync());
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(database,
            "SELECT COUNT(*) FROM sys.schemas WHERE name='cellbridge_lists'"));
        await Task.WhenAll(migrator.MigrateAsync(), new SqlServerListMigrator(options).MigrateAsync());
        await migrator.MigrateAsync();
        await using (var db = new SqlServerListDbContext(options))
        {
            await db.Database.ExecuteSqlRawAsync("""
                INSERT INTO cellbridge_lists.__CellBridgeListsMigrationsHistory VALUES ('20990101000000_Unknown','10.0.13')
                """);
            await Assert.ThrowsAsync<InvalidOperationException>(() => migrator.MigrateAsync());
            await db.Database.ExecuteSqlRawAsync("""
                DELETE FROM cellbridge_lists.__CellBridgeListsMigrationsHistory WHERE MigrationId='20990101000000_Unknown'
                """);
        }
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(database,
            "SELECT COUNT(*) FROM sys.schemas WHERE name='cellbridge_documents'"));
    }

    [Fact]
    public async Task ListsMigrationsIncludingDiscussionUpgradePreserveExistingRecords()
    {
        database = await fixture.CreateDatabaseAsync();
        var options = Options();
        await using (var original = new SqlServerListDbContext(options))
            await original.GetService<IMigrator>().MigrateAsync("20261024194624_InitialListsStorage");
        await SqlServerListSetup.RegisterWorkspaceAsync(options, first, "Retained", "subject ");
        await using (var original = await SqlServerListWorkspaceTransaction.OpenAsync(options, first))
        {
            await original.Context.Database.ExecuteSqlAsync($"""
                INSERT cellbridge_lists.lists(workspace_id,list_id,name,schema_version)
                    VALUES ({first},{list},N'Existing',1);
                INSERT cellbridge_lists.list_schemas(workspace_id,list_id,schema_version,definition)
                    VALUES ({first},{list},1,{json});
                INSERT cellbridge_lists.records(workspace_id,list_id,record_id,schema_version,revision,number,
                    values_json,created_utc,modified_utc,created_by,modified_by)
                    VALUES ({first},{list},{record},1,3,7,{json},SYSUTCDATETIME(),SYSUTCDATETIME(),N'actor',N'actor');
                """);
            await original.CommitAsync();
        }
        await using (var prior = new SqlServerListDbContext(options))
        {
            await prior.GetService<IMigrator>().MigrateAsync("20261227110000_RecordUniqueValues");
            Assert.DoesNotContain("20261227120000_RecordDiscussions", await prior.Database.GetAppliedMigrationsAsync());
        }
        await new SqlServerListMigrator(options).MigrateAsync();
        await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(options, first);
        Assert.Equal("Retained", (await scope.Context.Workspaces.SingleAsync()).Name);
        Assert.Equal("subject ", (await scope.Context.Memberships.SingleAsync()).Subject);
        var existingList = await scope.Context.Lists.SingleAsync();
        Assert.Null(existingList.ArchivedUtc);
        Assert.Equal(1, existingList.LifecycleVersion);
        var row = await scope.Context.Records.SingleAsync();
        Assert.Equal((record, 3L, 7L, json), (row.RecordId, row.Revision, row.Number, row.ValuesJson));
        Assert.Empty(await scope.Context.RecordRevisions.ToListAsync());
        Assert.Empty(await scope.Context.DeletedRecords.ToListAsync());
        Assert.Empty(await scope.Context.Set<RecordDiscussionRow>().ToListAsync());
        Assert.Empty(await scope.Context.Set<RecordDiscussionMessageRow>().ToListAsync());
        Assert.Contains("20261227120000_RecordDiscussions", await scope.Context.Database.GetAppliedMigrationsAsync());
        Assert.Equal(0, await scope.Context.Database.SqlQueryRaw<int>("""
            SELECT COUNT(*) AS Value FROM cellbridge_lists.record_unique_values
            """).SingleAsync());
        Assert.Equal(2, await scope.Context.Database.SqlQueryRaw<int>("""
            SELECT COUNT(*) AS Value FROM sys.security_policies
            WHERE schema_id=SCHEMA_ID('cellbridge_lists') AND is_enabled=1 AND is_schema_bound=1
                AND name IN ('record_revisions_isolation','deleted_records_isolation')
            """).SingleAsync());
        Assert.Equal(record, scope.Context.Entry(row).Property<Guid>(SqlServerListDbContext.RecordIdKey).CurrentValue);
        Assert.Equal("workspace_id,list_id,record_id_key", await scope.Context.Database.SqlQueryRaw<string>("""
            SELECT STRING_AGG(COL_NAME(c.object_id,c.column_id), ',') WITHIN GROUP (ORDER BY c.key_ordinal) AS Value
            FROM sys.indexes i JOIN sys.index_columns c ON i.object_id=c.object_id AND i.index_id=c.index_id
            WHERE i.object_id=OBJECT_ID('cellbridge_lists.records') AND i.name='records_by_uuid'
              AND i.is_disabled=0 AND c.key_ordinal>0
            """).SingleAsync());
        Assert.Equal(1, await scope.Context.Database.SqlQueryRaw<int>("""
            SELECT COUNT(*) AS Value FROM sys.computed_columns
            WHERE object_id=OBJECT_ID('cellbridge_lists.records') AND name='record_id_key'
              AND TYPE_NAME(system_type_id)='binary' AND max_length=16 AND is_persisted=0 AND is_nullable=0
              AND COLUMNPROPERTY(object_id,name,'IsDeterministic')=1
            """).SingleAsync());
        Assert.Equal(1, await scope.Context.Database.SqlQueryRaw<int>("""
            SELECT COUNT(*) AS Value FROM sys.indexes
            WHERE object_id=OBJECT_ID('cellbridge_lists.create_receipts')
              AND name='create_receipts_by_expiry'
            """).SingleAsync());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ResetFailureDiscardsExternalSessionWithoutLosingCommittedData(bool sqlFailure)
    {
        await PrepareRuntimeAsync();
        await AssertResetFailureDiscardsExternalSessionAsync(runtime, sqlFailure);
    }

    [Theory]
    [InlineData("memberships")]
    [InlineData("list_grants")]
    public async Task NullSubjectsAreRejectedByDatabaseConstraints(string table)
    {
        await PrepareRuntimeAsync();
        await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(Options(runtime), first);
        var sql = table == "memberships"
            ? $"INSERT cellbridge_lists.memberships(workspace_id,subject) VALUES ('{first}',NULL)"
            : $"INSERT cellbridge_lists.list_grants(workspace_id,list_id,subject,access) VALUES ('{first}','{list}',NULL,1)";
        var error = await Assert.ThrowsAsync<SqlException>(() => scope.Context.Database.ExecuteSqlRawAsync(sql));
        Assert.Equal(515, error.Number);
    }

    [Fact]
    public async Task ExactJsonAndSubjectIdentitiesRoundTripWithoutLeakingPooledWorkspaceAuthority()
    {
        await PrepareRuntimeAsync();
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(runtime,
            "SELECT COUNT(*) FROM cellbridge_lists.records"));
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(runtime,
            "SELECT COUNT(*) FROM cellbridge_lists.workspaces"));

        foreach (var workspace in new[] { first, second, first })
        {
            await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(Options(runtime), workspace);
            var db = scope.Context;
            var rows = await db.Records.AsNoTracking().ToListAsync();
            var row = Assert.Single(rows);
            Assert.Equal(workspace, row.WorkspaceId);
            Assert.Equal(json, row.ValuesJson);
            using var parsed = JsonDocument.Parse(row.ValuesJson);
            Assert.Equal(9223372036854775807, parsed.RootElement.GetProperty("integer").GetInt64());
            Assert.Equal(1234567890123456.123456789012m, parsed.RootElement.GetProperty("decimal").GetDecimal());
            Assert.Equal("\U0001F680 e\u0301 trailing ", parsed.RootElement.GetProperty("text").GetString());
            Assert.Equal(5001, parsed.RootElement.GetProperty("long").GetString()!.Length);
            foreach (var subject in subjects)
                Assert.Equal(subject, (await db.Memberships.AsNoTracking().SingleAsync(member => member.Subject == subject)).Subject);
            Assert.Equal(5, await db.Memberships.CountAsync());
            Assert.Equal(0, await db.Records.CountAsync(r => r.WorkspaceId != workspace));
            await scope.CommitAsync();
        }
        // The same one-connection pool must not retain the last workspace.
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(runtime,
            "SELECT COUNT(*) FROM cellbridge_lists.records"));
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(runtime,
            "SELECT HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','ALTER ANY SECURITY POLICY')"));
    }

    [Fact]
    public async Task RestrictedRuntimeCannotCreateTablesDisableRowSecurityOrMigrate()
    {
        await PrepareRuntimeAsync();
        await using (var restricted = new SqlServerListDbContext(Options(runtime)))
        {
            await Assert.ThrowsAsync<SqlException>(() => restricted.Database.ExecuteSqlRawAsync(
                "CREATE TABLE cellbridge_lists.forbidden(id int)"));
            await Assert.ThrowsAsync<SqlException>(() => restricted.Database.ExecuteSqlRawAsync(
                "ALTER SECURITY POLICY cellbridge_lists.records_isolation WITH (STATE=OFF)"));
            await Assert.ThrowsAsync<SqlException>(() => new SqlServerListMigrator(Options(runtime)).MigrateAsync());
        }
    }

    [Fact]
    public async Task RowSecurityRejectsCrossWorkspaceWrites()
    {
        await PrepareRuntimeAsync();
        await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(Options(runtime), first);
        scope.Context.Workspaces.Add(new WorkspaceRow { WorkspaceId = Guid.NewGuid(), Name = "cross-workspace" });
        await Assert.ThrowsAsync<DbUpdateException>(() => scope.Context.SaveChangesAsync());
    }

    [Fact]
    public async Task InvalidJsonRollsBackAndScopeDisposalClearsWorkspaceAuthority()
    {
        await PrepareRuntimeAsync();
        await using (var scope = await SqlServerListWorkspaceTransaction.OpenAsync(Options(runtime), first))
        {
            // A transaction rollback does not clear CONTEXT_INFO. Scope disposal must do so.
            var row = await scope.Context.Records.SingleAsync();
            row.ValuesJson = "not JSON";
            await Assert.ThrowsAsync<DbUpdateException>(() => scope.Context.SaveChangesAsync());
        }
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(runtime,
            "SELECT COUNT(*) FROM cellbridge_lists.records"));
    }

    [Fact]
    public async Task StaleRevisionsFailAcrossIndependentConnections()
    {
        await PrepareRuntimeAsync();
        // Validate optimistic revision predicates on two independent connections.
        var concurrent = new SqlConnectionStringBuilder(runtime) { MaxPoolSize = 2 }.ConnectionString;
        await using (var left = await SqlServerListWorkspaceTransaction.OpenAsync(Options(concurrent), first))
        await using (var right = await SqlServerListWorkspaceTransaction.OpenAsync(Options(concurrent), first))
        {
            var leftRow = await left.Context.Records.SingleAsync();
            var rightRow = await right.Context.Records.SingleAsync();
            leftRow.Revision++;
            await left.Context.SaveChangesAsync();
            await left.CommitAsync();
            rightRow.Revision++;
            await Assert.ThrowsAsync<DbUpdateConcurrencyException>(() => right.Context.SaveChangesAsync());
        }
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(runtime,
            "SELECT COUNT(*) FROM cellbridge_lists.records"));
    }

    [Fact]
    public async Task AuthorizationBindingCannotChangeAfterWorkspaceCreation()
    {
        await PrepareRuntimeAsync();
        await using (var scope = await SqlServerListWorkspaceTransaction.OpenAsync(Options(runtime), first))
        {
            var workspace = await scope.Context.Workspaces.SingleAsync();
            workspace.AuthorizationMode = "host";
            workspace.AuthorizationDomain = "domain";
            workspace.AuthorizationScope = "scope";
            await Assert.ThrowsAsync<DbUpdateException>(() => scope.Context.SaveChangesAsync());
        }
    }

    private async Task PrepareRuntimeAsync()
    {
        database = await fixture.CreateDatabaseAsync();
        var options = Options();
        await new SqlServerListMigrator(options).MigrateAsync();
        foreach (var workspace in new[] { first, second })
        {
            await using var scope = await SqlServerListWorkspaceTransaction.OpenAsync(options, workspace);
            var db = scope.Context;
            Assert.Equal(workspace, await db.Database.SqlQueryRaw<Guid>(
                "SELECT CONVERT(uniqueidentifier,SUBSTRING(CONTEXT_INFO(),1,16)) AS Value").SingleAsync());
            Assert.Equal(128, await db.Database.SqlQueryRaw<int>("SELECT DATALENGTH(CONTEXT_INFO()) AS Value").SingleAsync());
            db.Workspaces.Add(new WorkspaceRow { WorkspaceId = workspace, Name = workspace.ToString() });
            await db.SaveChangesAsync();
            // Save separately because each server-generated digest is an immutable EF key.
            foreach (var subject in subjects)
            {
                db.Memberships.Add(new MembershipRow { WorkspaceId = workspace, Subject = subject });
                await db.SaveChangesAsync();
            }
            db.Lists.Add(new ListRow { WorkspaceId = workspace, ListId = list, Name = "Rows", SchemaVersion = 1 });
            await db.SaveChangesAsync();
            db.ListSchemas.Add(new ListSchemaRow { WorkspaceId = workspace, ListId = list, SchemaVersion = 1, Definition = "{}" });
            await db.SaveChangesAsync();
            db.Records.Add(new RecordRow { WorkspaceId = workspace, ListId = list, RecordId = record,
                SchemaVersion = 1, Revision = 1, Number = 1, ValuesJson = json,
                CreatedUtc = DateTimeOffset.UtcNow, ModifiedUtc = DateTimeOffset.UtcNow, CreatedBy = "actor", ModifiedBy = "actor" });
            await db.SaveChangesAsync();
            await scope.CommitAsync();
        }

        runtime = await CreateRuntimeAsync();
    }

    private async Task<string> CreateRuntimeAsync()
    {
        var name = "cb_lists_" + Guid.NewGuid().ToString("N");
        var password = "Cb!" + Convert.ToHexString(RandomNumberGenerator.GetBytes(24));
        await using var connection = new SqlConnection(database);
        await connection.OpenAsync();
        await using (var command = new SqlCommand($"""
            CREATE LOGIN [{name}] WITH PASSWORD='{password}';
            CREATE USER [{name}] FOR LOGIN [{name}];
            GRANT SELECT ON cellbridge_lists.schema_version TO [{name}];
            GRANT SELECT ON cellbridge_lists.templates TO [{name}];
            """, connection)) await command.ExecuteNonQueryAsync();
        foreach (var table in new[] { "workspaces", "memberships", "lists", "list_schemas", "list_counters", "list_grants",
                     "records", "record_tombstones", "create_receipts", "record_references", "saved_views", "audit_events" })
        {
            await using var command = new SqlCommand($"GRANT SELECT,INSERT,UPDATE,DELETE ON cellbridge_lists.[{table}] TO [{name}]", connection);
            await command.ExecuteNonQueryAsync();
        }
        var result = new SqlConnectionStringBuilder(database)
        { UserID = name, Password = password, MaxPoolSize = 1 };
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(result.ConnectionString,
            "SELECT HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','CONTROL')"));
        Assert.Equal(0, await SqlServerContentTests.ScalarAsync<int>(result.ConnectionString, "SELECT IS_SRVROLEMEMBER('sysadmin')"));
        return result.ConnectionString;
    }

    private async Task AssertResetFailureDiscardsExternalSessionAsync(string runtime, bool sqlFailure)
    {
        await using var connection = new SqlConnection(runtime);
        await connection.OpenAsync();
        var interceptor = new FailReset(sqlFailure);
        var options = new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(connection).AddInterceptors(interceptor).Options;
        var workspace = Guid.NewGuid();
        var scope = await SqlServerListWorkspaceTransaction.OpenAsync(options, workspace);
        scope.Context.Workspaces.Add(new() { WorkspaceId = workspace, Name = "committed before cleanup failure" });
        await scope.Context.SaveChangesAsync();
        await scope.CommitAsync();
        interceptor.Enabled = true;
        await scope.DisposeAsync();
        Assert.True(interceptor.Triggered);
        Assert.Equal(ConnectionState.Closed, connection.State);
        await connection.OpenAsync();
        await using (var unscoped = new SqlCommand("SELECT COUNT(*) FROM cellbridge_lists.workspaces", connection))
            Assert.Equal(0, await unscoped.ExecuteScalarAsync());
        // Rebind deliberately and prove cleanup did not turn the completed commit into a failed save.
        await using var rebound = await SqlServerListWorkspaceTransaction.OpenAsync(
            new DbContextOptionsBuilder<SqlServerListDbContext>().UseSqlServer(connection).Options, workspace);
        Assert.Equal("committed before cleanup failure", (await rebound.Context.Workspaces.SingleAsync()).Name);
    }

    private sealed class FailReset(bool sqlFailure) : DbCommandInterceptor
    {
        public bool Enabled { get; set; }
        public bool Triggered { get; private set; }
        public override ValueTask<InterceptionResult<int>> NonQueryExecutingAsync(DbCommand command, CommandEventData eventData,
            InterceptionResult<int> result, CancellationToken cancellationToken = default)
        {
            if (Enabled && command.CommandText == "SET CONTEXT_INFO 0x;")
            {
                Triggered = true;
                if (!sqlFailure) throw new IOException("Injected non-SQL cleanup failure.");
                command.CommandText = "THROW 51002, 'Injected SQL cleanup failure.', 1;";
            }
            return base.NonQueryExecutingAsync(command, eventData, result, cancellationToken);
        }
    }
}
