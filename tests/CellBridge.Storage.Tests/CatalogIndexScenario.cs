using System.Data.Common;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Tests;

internal static class CatalogIndexScenario
{
    internal static async Task UpgradeAsync(DbContext db, bool sqlServer, Func<Task> migrate, IDocumentRepository repository)
    {
        await db.GetService<IMigrator>().MigrateAsync(sqlServer
            ? "20261029120000_DocumentContentStaging" : "20261029000100_DocumentContentStaging");
        await Assert.ThrowsAsync<StorageUnavailableException>(() => repository.CheckHealthAsync().AsTask());

        // Insert directly into the previous schema. Include paths beyond the index key limit
        // and a surrogate pair straddling the SQL Server prefix boundary.
        var prefix = "/" + new string('a', 382);
        var longPath = prefix + "😀" + new string('東', 4200);
        string[] paths = ["/A", "/a", "/a ", "/a  ", "/A ", "/東京", "/hidden", prefix, prefix + "😅",
            longPath + "Z", longPath + "A", longPath + "a", longPath + "z", longPath + "Z ", longPath + "😀"];
        for (var i = 0; i < paths.Length; ++i)
        {
            // The UUID and uniqueidentifier orders disagree on these keys.
            var id = Guid.Parse($"{i:x8}-0000-0000-0000-{paths.Length - i:x12}");
            var element = new ExtendedId(1, id);
            var head = new DocumentHead(id, paths[i], paths[i], DateTime.UnixEpoch, DateTime.UnixEpoch, 1, 1, 1, paths[i] == "/hidden",
                new(id, 1, 1, 1, new(new(id, 1, 0), element, new(element, element), element, element), 0, new string('0', 64)),
                DocumentSecurity.Empty, 1, new());
            var hash = Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(head.PathKey)));
            var json = JsonSerializer.Serialize(head);
            if (sqlServer)
                await db.Database.ExecuteSqlAsync($"""
                    INSERT INTO cellbridge_documents.repository_heads
                    VALUES ({head.PathKey}, {id}, {hash}, 1, 1, {head.IsDeleted}, 0, 0, {Encoding.UTF8.GetBytes(json)})
                    """);
            else
                await db.Database.ExecuteSqlAsync($"""
                    INSERT INTO cellbridge_repository_heads
                    VALUES ({head.PathKey}, {id}, {hash}, 1, 1, {head.IsDeleted}, 0, false, {json})
                    """);
        }

        await migrate();
        await migrate();
        await repository.CheckHealthAsync();
        Assert.Equal(6, (await db.Database.GetAppliedMigrationsAsync()).Count());
        var expected = await db.Database.SqlQueryRaw<Guid>(sqlServer
            ? "SELECT ResourceId FROM cellbridge_documents.repository_heads WHERE IsDeleted=0 ORDER BY PathKey, ResourceId"
            : """SELECT "ResourceId" FROM cellbridge_repository_heads WHERE NOT "IsDeleted" ORDER BY "PathKey", "ResourceId" """)
            .ToArrayAsync();
        Assert.Equal(paths.Length - 1, expected.Length);
        DocumentCatalogKey? cursor = null;
        for (var i = 0; i < expected.Length; ++i)
        {
            var head = Assert.Single(await repository.ListAfterAsync(cursor, 1));
            Assert.Equal(expected[i], head.ResourceId);
            Assert.Equal(expected.Skip(i).Take(3), (await repository.ListAsync(i, 3)).Select(x => x.ResourceId));
            cursor = new(head.PathKey, head.ResourceId);
        }
        Assert.Empty(await repository.ListAfterAsync(cursor, 1));
        Assert.Empty(await repository.ListAsync(int.MaxValue, 1));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            repository.ListAfterAsync(cursor, 1, new CancellationToken(true)).AsTask());

        await db.Database.ExecuteSqlRawAsync(sqlServer
            ? "DELETE FROM cellbridge_documents.__CellBridgeDocumentMigrationsHistory WHERE MigrationId='20261227000200_DocumentCatalogIndex'"
            : """DELETE FROM "__CellBridgeDocumentMigrationsHistory" WHERE "MigrationId"='20261227000100_DocumentCatalogIndex'""");
        await Assert.ThrowsAsync<StorageUnavailableException>(migrate);
    }

    // Replay the actual parameterized command under the engine's plan instrumentation.
    // The synthetic population only needs indexed fields, so no documents are decoded.
    internal static async Task PlanAsync(DbContext db, bool sqlServer, Func<IInterceptor, IDocumentRepository> create, Action<string> log)
    {
        await db.Database.OpenConnectionAsync();
        await using var first = db.Database.GetDbConnection().CreateCommand();
        await using var small = db.Database.GetDbConnection().CreateCommand();
        await using var batch = db.Database.GetDbConnection().CreateCommand();
        var cursor = new DocumentCatalogKey("/04000", Guid.Empty);
        Assert.Empty(await create(new Capture(first)).ListAfterAsync(null, 256));
        Assert.Empty(await create(new Capture(small)).ListAfterAsync(cursor, 16));
        Assert.Empty(await create(new Capture(batch)).ListAfterAsync(cursor, 256));

        if (sqlServer)
        {
            await db.Database.ExecuteSqlRawAsync("""
                SET ARITHABORT ON;
                INSERT INTO cellbridge_documents.repository_heads
                    (PathKey, ResourceId, PathHash, Lifecycle, StateVersion, IsDeleted, PendingDeliveries, DeliveryBlocked, Json)
                SELECT '/' + RIGHT('00000' + CONVERT(varchar(5), value), 5), NEWID(), '', 1, 1, 0, 0, 0, 0x
                FROM GENERATE_SERIES(1, 8192);
                UPDATE STATISTICS cellbridge_documents.repository_heads WITH FULLSCAN;
                """);
        }
        else
        {
            await db.Database.ExecuteSqlRawAsync("""
                INSERT INTO cellbridge_repository_heads
                SELECT '/' || lpad(i::text, 5, '0'), gen_random_uuid(), '', 1, 1, false, 0, false, ''
                FROM generate_series(1, 8192) i;
                ANALYZE cellbridge_repository_heads;
                """);
        }
        await VerifyPlanAsync(first, sqlServer, 256, log);
        await VerifyPlanAsync(small, sqlServer, 16, log);
        await VerifyPlanAsync(batch, sqlServer, 256, log);
    }

    private static async Task VerifyPlanAsync(DbCommand command, bool sqlServer, int limit, Action<string> log)
    {
        Assert.NotEmpty(command.CommandText);
        var anchored = command.Parameters.Contains("path");
        var page = anchored ? "resumed" : "first";
        if (sqlServer)
        {
            command.CommandText = "SET STATISTICS XML ON; " + command.CommandText + "; SET STATISTICS XML OFF;";
            await using var reader = await command.ExecuteReaderAsync();
            Assert.True(await reader.NextResultAsync());
            Assert.True(await reader.ReadAsync());
            var plan = XDocument.Parse(reader.GetString(0));
            XNamespace ns = plan.Root!.Name.Namespace;
            Assert.Contains(plan.Descendants(ns + "Object"), node => (string?)node.Attribute("Index") == "[IX_repository_heads_catalog]");
            var reads = plan.Descendants(ns + "RunTimeCountersPerThread").Attributes("ActualRowsRead").Sum(a => (long)a);
            log($"SQL Server {page} catalog page of {limit} from 8192 heads read {reads} rows across all access operators.");
            Assert.InRange(reads, limit, 2 * limit + 8);
        }
        else
        {
            command.CommandText = "EXPLAIN (ANALYZE, FORMAT JSON) " + command.CommandText;
            using var plan = JsonDocument.Parse((string)(await command.ExecuteScalarAsync())!);
            var node = plan.RootElement[0].GetProperty("Plan");
            while (node.TryGetProperty("Plans", out var children)) node = Assert.Single(children.EnumerateArray());
            Assert.Equal("IX_repository_heads_catalog", node.GetProperty("Index Name").GetString());
            if (anchored) Assert.True(node.TryGetProperty("Index Cond", out _));
            var reads = node.GetProperty("Actual Rows").GetDouble() +
                (node.TryGetProperty("Rows Removed by Filter", out var removed) ? removed.GetDouble() : 0);
            log($"PostgreSQL {page} catalog page of {limit} from 8192 heads read {reads} rows from the index.");
            Assert.InRange(reads, limit, limit + 2);
        }
    }

    private sealed class Capture(DbCommand copy) : DbCommandInterceptor
    {
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            Assert.NotNull(command.Transaction);
            copy.CommandText = command.CommandText;
            foreach (DbParameter parameter in command.Parameters)
                copy.Parameters.Add(((ICloneable)parameter).Clone());
            return new(result);
        }
    }
}
