using CellBridge.Lists.PostgreSql;
using CellBridge.Lists.Tests;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.PostgreSql.Tests;

public sealed class TypedFieldSqlShapeTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PostgreSql_translates_typed_filters_and_ordering(bool continuation)
    {
        using var db = new PostgreSqlListDbContext(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
            .UseNpgsql("Host=unused;Database=unused;Username=unused").Options);
        var sql = new ListsTypedQueryScenario().QuerySql(db, continuation ? Guid.NewGuid() : null);
        Assert.Contains("jsonb_extract_path_text", sql);
        Assert.Contains("numeric", sql);
        Assert.Contains("bigint", sql);
        Assert.Contains("utf16_key", sql);
        Assert.Contains("IS NULL", sql);
        Assert.Contains("ORDER BY", sql);
        if (continuation) Assert.Contains("LATERAL", sql);
    }
}

[Collection("lists-postgresql")]
public sealed class PostgreSqlTypedFieldQueryTests(ListDatabaseFixture database)
{
    [PostgreSqlFact]
    public async Task FieldDefaultsApplyOnlyToOmittedCreateValues() =>
        await ListsFieldConstraintsScenario.VerifyDefaultsAsync(database.Engine, database.AdminActor,
            await database.NewWorkspaceAsync("field defaults"));

    [PostgreSqlFact]
    public async Task UniqueTextValuesFollowLiveRecordsAndBatchTransactions() =>
        await ListsFieldConstraintsScenario.VerifyUniqueValuesAsync(database.Engine, database.AdminActor,
            await database.NewWorkspaceAsync("unique field values"));

    [PostgreSqlFact]
    public async Task Typed_fields_persist_and_query_with_keyset_paging() =>
        await new ListsTypedQueryScenario().VerifyAsync(database.Engine, database.AdminActor,
            await database.NewWorkspaceAsync("typed field queries"));

    [PostgreSqlFact]
    public async Task Document_and_note_links_persist_query_and_resolve_for_current_reader() =>
        await ListsTypedQueryScenario.VerifyResourceLinksAsync(database.Engine, database.AdminActor,
            await database.NewWorkspaceAsync("document and note links"));
}
