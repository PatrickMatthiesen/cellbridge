using System.Data.Common;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;
using CellBridge.Tests;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PostgreSqlContentBatchReadTests
{
    [PostgreSqlFact]
    public Task BatchReadsPreserveCallerOwnedConnectionStateAndConfiguredTimeout() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            var bytes = RandomNumberGenerator.GetBytes(65536 + 19);
            var handle = await new PostgreSqlContentStore(source).WriteAsync(new MemoryStream(bytes));
            await using var connection = source.CreateConnection();
            var commands = new ReadCommands();
            var content = new PostgreSqlContentStore(new DbContextOptionsBuilder<CellBridgeDbContext>()
                .UseNpgsql(connection, pg => pg.CommandTimeout(47)).AddInterceptors(commands).Options);
            Assert.Equal(System.Data.ConnectionState.Closed, connection.State);
            Assert.Equal(bytes, (await content.ReadManyAsync([handle]))[handle.Key]);
            Assert.Equal(System.Data.ConnectionState.Closed, connection.State);
            await connection.OpenAsync();
            Assert.Equal(bytes, (await content.ReadManyAsync([handle]))[handle.Key]);
            Assert.Equal(System.Data.ConnectionState.Open, connection.State);
            Assert.Equal(2, commands.Sql.Count);
            Assert.All(commands.Timeouts, timeout => Assert.Equal(47, timeout));
        });

    [PostgreSqlFact]
    public Task SixtyFiveObjectsUseOneCommandPerBoundedBatch() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            var writer = new PostgreSqlContentStore(source);
            var expected = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            var handles = new List<ContentHandle>();
            foreach (var index in Enumerable.Range(0, 65))
            {
                var bytes = index == 0 ? [] : index == 1 ? RandomNumberGenerator.GetBytes(65536 + 19) : BitConverter.GetBytes(index);
                var handle = await writer.WriteAsync(new MemoryStream(bytes));
                handles.Add(handle);
                expected.Add(handle.Key, bytes);
            }
            var options = new DbContextOptionsBuilder<CellBridgeDbContext>().UseNpgsql(source).Options;
            var commands = new ReadCommands();
            var store = new PostgreSqlContentStore(new DbContextOptionsBuilder<CellBridgeDbContext>(options)
                .AddInterceptors(commands).Options);
            // Call the provider directly to verify it also bounds requests that bypass the extension.
            var result = await store.ReadManyAsync(handles.Concat(handles).ToArray());
            Assert.Equal(2, commands.Sql.Count);
            Assert.Equal([1, 1], commands.ParameterCounts);
            Assert.All(commands.Sql, sql =>
            {
                Assert.StartsWith("SELECT", sql);
                Assert.Contains("FROM cellbridge_objects", sql);
                Assert.Contains("LEFT JOIN cellbridge_chunks", sql);
            });
            Assert.Equal(expected.Count, result.Count);
            Assert.Equal(handles.Select(handle => handle.Key), result.Keys);
            foreach (var handle in handles) Assert.Equal(expected[handle.Key], result[handle.Key]);
            commands.Sql.Clear();
            Assert.Empty(await store.ReadManyAsync([]));
            Assert.Empty(commands.Sql);
            var efCommands = new List<string>();
            var sequential = new PostgreSqlContentStore(new DbContextOptionsBuilder<CellBridgeDbContext>(options)
                .LogTo((id, _) => id == RelationalEventId.CommandExecuted,
                    data => efCommands.Add(((CommandExecutedEventData)data).Command.CommandText)).Options);
            // The interceptor sees one command per batch. The sequential path
            // executes the generated command directly and avoids EF materialization.
            await RelationalQueryStagingScenario.VerifyAsync(writer, expected, handles,
                (store, commands.Sql, 2), (sequential, efCommands, 0));
            Assert.Empty(await store.ReadVerifiedAsync(handles[0]));
        });

    [PostgreSqlFact]
    public Task EveryReadRechecksMetadataAndChunksIncludingEmptyMissingAndCorruptObjects() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            var store = new PostgreSqlContentStore(source);
            var fallback = new PostgreSqlContentStore(new DbContextOptionsBuilder<CellBridgeDbContext>()
                .UseNpgsql(source).AddInterceptors(new ReadCommands()).Options);
            // The fresh schema rejects empty and oversized chunks. Simulate damage
            // in this disposable database to exercise the reader's independent check.
            await using (var damage = source.CreateCommand(
                "ALTER TABLE cellbridge_chunks DROP CONSTRAINT cellbridge_chunks_length_check"))
                await damage.ExecuteNonQueryAsync();
            var mutations = new[]
            {
                "UPDATE cellbridge_objects SET length=length+1 WHERE object_key=$1",
                "UPDATE cellbridge_objects SET sha256=repeat('0',64) WHERE object_key=$1",
                "DELETE FROM cellbridge_chunks WHERE object_key=$1",
                "UPDATE cellbridge_chunks SET ordinal=1 WHERE object_key=$1",
                "UPDATE cellbridge_chunks SET bytes=decode('','hex') WHERE object_key=$1",
                "UPDATE cellbridge_chunks SET bytes=decode('010203','hex') WHERE object_key=$1",
                "UPDATE cellbridge_chunks SET bytes=decode(repeat('00',65537),'hex') WHERE object_key=$1",
                "UPDATE cellbridge_chunks SET bytes=decode('01','hex') WHERE object_key=$1",
            };
            for (var index = 0; index < mutations.Length; index++)
            {
                var handle = await store.WriteAsync(new MemoryStream([(byte)(index + 10), 2, 3]));
                Assert.Single(await store.ReadManyAsync([handle]));
                await using var mutate = source.CreateCommand(mutations[index]);
                mutate.Parameters.AddWithValue(handle.Key);
                await mutate.ExecuteNonQueryAsync();
                await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyAsync([handle]).AsTask());
                await RelationalQueryStagingScenario.RejectCorruptionAsync(handle, store, fallback);
            }
            var empty = await store.WriteAsync(new MemoryStream());
            Assert.Empty((await store.ReadManyAsync([empty]))[empty.Key]);
            await using (var corrupt = source.CreateCommand("INSERT INTO cellbridge_chunks(object_key,ordinal,bytes) VALUES($1,0,decode('01','hex'))"))
            {
                corrupt.Parameters.AddWithValue(empty.Key);
                await corrupt.ExecuteNonQueryAsync();
            }
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyAsync([empty]).AsTask());
            await RelationalQueryStagingScenario.RejectCorruptionAsync(empty, store, fallback);
            var missing = new ContentHandle(new string('0', 64), 0, new string('0', 64));
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyAsync([missing]).AsTask());
            await RelationalQueryStagingScenario.RejectCorruptionAsync(missing, store, fallback);

            var duplicate = await store.WriteAsync(new MemoryStream([1, 2, 3]));
            await using (var damage = source.CreateCommand("ALTER TABLE cellbridge_chunks DROP CONSTRAINT cellbridge_chunks_pkey"))
                await damage.ExecuteNonQueryAsync();
            await using (var insert = source.CreateCommand("""
                INSERT INTO cellbridge_chunks(object_key,ordinal,bytes)
                SELECT object_key,ordinal,bytes FROM cellbridge_chunks WHERE object_key=$1
                """))
            {
                insert.Parameters.AddWithValue(duplicate.Key);
                await insert.ExecuteNonQueryAsync();
            }
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyAsync([duplicate]).AsTask());
            await RelationalQueryStagingScenario.RejectCorruptionAsync(duplicate, store, fallback);
        });

    [PostgreSqlFact]
    public Task InvalidRequestsAreRejectedBeforeQueriesAndDatabaseFailuresAreTranslated() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            var commands = new ReadCommands();
            var store = new PostgreSqlContentStore(new DbContextOptionsBuilder<CellBridgeDbContext>()
                .UseNpgsql(source).AddInterceptors(commands).Options, maxObjectBytes: 1);
            var key = Convert.ToHexStringLower(SHA256.HashData([1]));
            var handle = new ContentHandle(key, 1, key);
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyAsync([handle with { Key = "bad" }]).AsTask());
            await Assert.ThrowsAsync<StorageCorruptionException>(() => store.ReadManyAsync([handle, handle with { Length = 2 }]).AsTask());
            await Assert.ThrowsAsync<StorageQuotaExceededException>(() => store.ReadManyAsync([handle with { Length = 2 }]).AsTask());
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => store.ReadManyAsync([handle], new(true)).AsTask());
            Assert.Empty(commands.Sql);
            await using (var remove = source.CreateCommand("DROP TABLE cellbridge_chunks,cellbridge_objects"))
                await remove.ExecuteNonQueryAsync();
            await Assert.ThrowsAsync<StorageUnavailableException>(() => store.ReadManyAsync([handle]).AsTask());
        });

    private sealed class ReadCommands : DbCommandInterceptor
    {
        public List<string> Sql { get; } = [];
        public List<int> Timeouts { get; } = [];
        public List<int> ParameterCounts { get; } = [];
        public override ValueTask<InterceptionResult<DbDataReader>> ReaderExecutingAsync(DbCommand command,
            CommandEventData eventData, InterceptionResult<DbDataReader> result, CancellationToken cancellationToken = default)
        {
            Sql.Add(command.CommandText);
            Timeouts.Add(command.CommandTimeout);
            ParameterCounts.Add(command.Parameters.Count);
            return ValueTask.FromResult(result);
        }
    }
}
