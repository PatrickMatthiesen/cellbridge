using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Storage.PostgreSql.Migrations;

[DbContext(typeof(CellBridgeDbContext))]
[Migration(MigrationId)]
internal sealed class DocumentCatalogIndex : Migration
{
    internal const string MigrationId = "20261227000100_DocumentCatalogIndex";
    protected override void Up(MigrationBuilder migrationBuilder) => migrationBuilder.Sql("""
        CREATE INDEX "IX_repository_heads_catalog" ON cellbridge_repository_heads
            (left("PathKey", 384) COLLATE "C", "ResourceId") WHERE NOT "IsDeleted";
        UPDATE cellbridge_schema SET version=11 WHERE version=10;
        """);
    protected override void BuildTargetModel(ModelBuilder modelBuilder) => CellBridgeDbContext.ConfigureModel(modelBuilder);
    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("Downgrading the document catalog schema is not supported.");
}
