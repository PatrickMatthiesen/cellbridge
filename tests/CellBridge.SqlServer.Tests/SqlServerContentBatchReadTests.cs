using System.Data.Common;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.SqlServer;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.SqlServer.Tests;

[Collection("SQL Server")]
public sealed class SqlServerContentBatchReadTests(SqlServerFixture fixture)
{
    [Fact]
    public async Task BoundedBatchesReadEmptyAndMultichunkObjectsWithOneCommandPerBatch()
    {
        var database = await fixture.CreateDatabaseAsync();
        var options = new DbContextOptionsBuilder<SqlServerDocumentDbContext>().UseSqlServer(database).Options;
        await new SqlServerStorageMigrator(options).MigrateAsync();
        var writer = new SqlServerContentStore(options);
        var handles = new List<ContentHandle>();
        var expected = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var index in Enumerable.Range(0, 65))
        {
            var bytes = index == 0 ? [] : index == 1 ? RandomNumberGenerator.GetBytes(65536 + 19) : BitConverter.GetBytes(index);
            var handle = await writer.WriteAsync(new MemoryStream(bytes));
            handles.Add(handle);
            expected.Add(handle.Key, bytes);
        }
        var commands = new ReadCommands();
        var reader = new SqlServerContentStore(new DbContextOptionsBuilder<SqlServerDocumentDbContext>(options)
            .AddInterceptors(commands).Options);
        var result = await reader.ReadManyAsync(handles.Concat(handles).ToArray());
        Assert.Equal(2, commands.Sql.Count);
        Assert.All(commands.Sql, sql =>
        {
            Assert.StartsWith("SELECT", sql);
            Assert.Contains("LEFT JOIN", sql);
            Assert.Contains("[objects] WITH (FORCESEEK)", sql);
            Assert.Contains("[chunks] AS c WITH (FORCESEEK)", sql);
            Assert.Contains("OPENJSON(@keys)", sql);
        });
        Assert.Equal(expected.Count, result.Count);
        Assert.Equal(handles.Select(handle => handle.Key), result.Keys);
        foreach (var handle in handles) Assert.Equal(expected[handle.Key], result[handle.Key]);
        commands.Sql.Clear();
        Assert.Empty(await reader.ReadManyAsync([]));
        Assert.Empty(commands.Sql);
        var efCommands = new List<string>();
        var sequential = new SqlServerContentStore(new DbContextOptionsBuilder<SqlServerDocumentDbContext>(options)
            .LogTo((id, _) => id == RelationalEventId.CommandExecuted,
                data => efCommands.Add(((CommandExecutedEventData)data).Command.CommandText)).Options);
        // The interceptor sees one command per batch. The sequential path
        // executes the generated command directly and avoids EF materialization.
        await RelationalQueryStagingScenario.VerifyAsync(writer, expected, handles,
            (reader, commands.Sql, 2), (sequential, efCommands, 0));

        await using var admin = new SqlServerDocumentDbContext(options);
        await admin.Database.ExecuteSqlAsync($"UPDATE cellbridge_documents.chunks SET Bytes=0x01020304 WHERE [Key]={handles[2].Key}");
        await Assert.ThrowsAsync<StorageCorruptionException>(() => reader.ReadManyAsync([handles[2]]).AsTask());
        await RelationalQueryStagingScenario.RejectCorruptionAsync(handles[2], sequential, reader);
        await admin.Database.ExecuteSqlRawAsync("ALTER TABLE cellbridge_documents.chunks DROP CONSTRAINT chunks_length");
        await admin.Database.ExecuteSqlAsync($"""
            UPDATE cellbridge_documents.chunks
            SET Bytes=CONVERT(varbinary(max), REPLICATE(CONVERT(varchar(max), 'x'), 65537))
            WHERE [Key]={handles[1].Key} AND Ordinal=0
            """);
        await Assert.ThrowsAsync<StorageCorruptionException>(() => reader.ReadManyAsync([handles[1]]).AsTask());
        await RelationalQueryStagingScenario.RejectCorruptionAsync(handles[1], sequential, reader);
        await admin.Database.ExecuteSqlAsync($"""
            INSERT INTO cellbridge_documents.chunks ([Key], Ordinal, Bytes) VALUES ({handles[0].Key}, 0, 0x01)
            """);
        await RelationalQueryStagingScenario.RejectCorruptionAsync(handles[0], sequential, reader);
        await admin.Database.ExecuteSqlAsync($"UPDATE cellbridge_documents.objects SET Length=1 WHERE [Key]={handles[0].Key}");
        await Assert.ThrowsAsync<StorageCorruptionException>(() => reader.ReadManyAsync([handles[0]]).AsTask());
        await RelationalQueryStagingScenario.RejectCorruptionAsync(handles[0], sequential, reader);
        var missing = new ContentHandle(new string('0', 64), 0, new string('0', 64));
        await Assert.ThrowsAsync<StorageCorruptionException>(() => reader.ReadManyAsync([missing]).AsTask());
        await RelationalQueryStagingScenario.RejectCorruptionAsync(missing, sequential, reader);
    }

    private sealed class ReadCommands : DbCommandInterceptor
    {
        public List<string> Sql { get; } = [];
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        { Sql.Add(command.CommandText); return ValueTask.FromResult(result); }
    }
}
