using System.Text;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.Shared;
using CellBridge.Storage.SqlServer;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Metadata;

namespace CellBridge.SqlServer.Tests;

public sealed class SqlServerDocumentModelTests
{
    [Fact]
    public void CollaborationPagesWithCaseDistinctKeysCanBeTrackedTogether()
    {
        using var db = new SqlServerDocumentDbContext(new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
            .UseSqlServer("Server=localhost;Database=model_inspection;Integrated Security=true").Options);
        var id = Guid.NewGuid();
        var pages = db.Set<RepositoryCollaborationPageRow>();
        pages.Add(new() { ResourceId = id, Key = "binary", Page = 0 });
        pages.Add(new() { ResourceId = id, Key = "Binary", Page = 0 });
        Assert.Equal(2, pages.Local.Count);
    }

    [Fact]
    public void RepositoryKeysAndDigestsUseOrdinalCollationAndAppropriateLength()
    {
        using var db = new SqlServerDocumentDbContext(new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
            .UseSqlServer("Server=localhost;Database=model_inspection;Integrated Security=true").Options);
        var model = db.GetService<IDesignTimeModel>().Model;
        var properties = model.GetEntityTypes().Where(entity => entity.GetTableName()?.StartsWith("repository_", StringComparison.Ordinal) == true)
            .SelectMany(entity => entity.GetProperties()).ToArray();
        foreach (var name in new[] { "PathHash", "ElementKey", "OwnerKey", "RecordKey", "BindingKey", "OperationHash",
            "ObjectKey", "Sha256", "MappingKey", "IndexKey", "PackageDigest", "PackageIdentityHash" })
        {
            var matches = properties.Where(property => property.Name == name).ToArray();
            Assert.NotEmpty(matches);
            Assert.All(matches, property =>
            {
                Assert.Equal("Latin1_General_100_BIN2", property.GetCollation());
                Assert.Equal(name is "PathHash" or "OperationHash" or "Sha256" or "PackageDigest" or "PackageIdentityHash" ? "char(64)" : "varchar(64)",
                    property.GetColumnType());
            });
        }
    }

    [Fact]
    public void JsonRowsUseStrictUtf8BinaryRepresentation()
    {
        using var db = new SqlServerDocumentDbContext(new DbContextOptionsBuilder<SqlServerDocumentDbContext>()
            .UseSqlServer("Server=localhost;Database=model_inspection;Integrated Security=true",
                sql => sql.MigrationsHistoryTable(SqlServerDocumentDbContext.MigrationsHistoryTable,
                    SqlServerDocumentDbContext.Schema)).Options);
        Assert.False(db.Database.HasPendingModelChanges());
        var model = db.GetService<IDesignTimeModel>().Model;
        foreach (var table in new[] { "repository_heads", "repository_revisions", "repository_package_indexes", "recovery_receipts" })
        {
            var entity = model.GetEntityTypes().Single(row => row.GetTableName() == table);
            var column = entity.GetProperties().Single(property => property.GetColumnName(StoreObjectIdentifier.Table(table, SqlServerDocumentDbContext.Schema)) == (table == "recovery_receipts" ? "Data" : "Json"));
            Assert.Equal("varbinary(max)", column.GetColumnType());
            var converter = column.GetValueConverter()!;
            const string json = "{\"path\":\"資料-é-😀.docx\"}";
            var bytes = Assert.IsType<byte[]>(converter.ConvertToProvider(json));
            Assert.Equal(Encoding.UTF8.GetBytes(json), bytes);
            Assert.Equal(json, converter.ConvertFromProvider(bytes));
            Assert.Throws<StorageCorruptionException>(() => converter.ConvertFromProvider(new byte[] { 255 }));
        }
    }
}
