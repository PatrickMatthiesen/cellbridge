namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PostgreSqlOneNoteConcurrentSynchronizationTests
{
    [PostgreSqlFact]
    public Task ConcurrentPageEditsRejectTheStaleWriterAndAllowRebase() =>
        OneNoteConcurrentSynchronizationTests.CheckAsync(postgreSql: true);
}
