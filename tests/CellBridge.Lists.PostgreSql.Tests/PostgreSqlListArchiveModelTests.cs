using CellBridge.Lists.PostgreSql;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.PostgreSql.Tests;

public sealed class PostgreSqlListArchiveModelTests
{
    [Fact]
    public void ArchiveUpgradePreservesExistingListsAndMatchesRuntimeModel()
    {
        using var db = new PostgreSqlListDbContext(new DbContextOptionsBuilder<PostgreSqlListDbContext>()
            .UseNpgsql("Host=localhost;Database=model_inspection").Options);
        Assert.False(db.Database.HasPendingModelChanges());
        var sql = db.GetService<IMigrator>().GenerateScript("20261227000000_RecordHistory", "20261227100000_ListArchive");
        Assert.Contains("archived_utc", sql, StringComparison.Ordinal);
        Assert.Contains("lifecycle_version", sql, StringComparison.Ordinal);
        Assert.Contains("DEFAULT", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("DROP TABLE", sql, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("DELETE FROM", sql, StringComparison.OrdinalIgnoreCase);
    }
}
