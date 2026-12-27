using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Storage.SqlServer.Migrations;

[DbContext(typeof(SqlServerDocumentDbContext))]
[Migration(MigrationId)]
internal sealed class DocumentCatalogIndex : Migration
{
    internal const string MigrationId = "20261227000200_DocumentCatalogIndex";
    protected override void Up(MigrationBuilder migrationBuilder) => migrationBuilder.Sql("""
        SET ANSI_NULLS, ANSI_PADDING, ANSI_WARNINGS, ARITHABORT, CONCAT_NULL_YIELDS_NULL, QUOTED_IDENTIFIER ON;
        SET NUMERIC_ROUNDABORT OFF;
        ALTER TABLE cellbridge_documents.repository_heads ADD [PathPrefix] AS
            ISNULL(CONVERT(nvarchar(384), [PathKey]), N'') COLLATE Latin1_General_100_BIN2;
        CREATE INDEX [IX_repository_heads_catalog] ON cellbridge_documents.repository_heads
            ([PathPrefix], [ResourceId]) WHERE [IsDeleted] = 0;
        UPDATE cellbridge_documents.schema_version SET Version=6 WHERE Id=1 AND Version=5;
        """);
    protected override void BuildTargetModel(ModelBuilder modelBuilder) => SqlServerDocumentDbContext.ConfigureModel(modelBuilder);
    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("Downgrading the document catalog schema is not supported.");
}
