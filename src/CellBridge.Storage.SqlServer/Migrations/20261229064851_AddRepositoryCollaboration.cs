using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CellBridge.Storage.SqlServer.Migrations;

/// <inheritdoc />
internal sealed partial class AddRepositoryCollaboration : Migration
{
    internal const string MigrationId = "20261229064851_AddRepositoryCollaboration";

    /// <inheritdoc />
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.CreateTable(
            name: "repository_collaboration",
            schema: "cellbridge_documents",
            columns: table => new
            {
                ResourceId = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                Epoch = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                Version = table.Column<long>(type: "bigint", nullable: false),
                Lifecycle = table.Column<long>(type: "bigint", nullable: false),
                ContentVersion = table.Column<long>(type: "bigint", nullable: false),
                ExpiresUtc = table.Column<DateTime>(type: "datetime2", nullable: true)
            },
            constraints: table =>
            {
                table.PrimaryKey("PK_repository_collaboration", x => x.ResourceId);
            });

        migrationBuilder.CreateTable(
            name: "repository_collaboration_pages",
            schema: "cellbridge_documents",
            columns: table => new
            {
                ResourceId = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                Key = table.Column<string>(type: "varchar(80)", unicode: false, maxLength: 80, nullable: false, collation: "Latin1_General_100_BIN2"),
                Page = table.Column<int>(type: "int", nullable: false),
                Version = table.Column<long>(type: "bigint", nullable: false),
                Data = table.Column<byte[]>(type: "varbinary(max)", maxLength: 65536, nullable: true)
            },
            constraints: table =>
            {
                table.PrimaryKey("PK_repository_collaboration_pages", x => new { x.ResourceId, x.Key, x.Page });
                table.CheckConstraint("CK_repository_collaboration_pages_data", "DATALENGTH([Data]) <= 65536");
                table.CheckConstraint("CK_repository_collaboration_pages_key", "DATALENGTH([Key]) > 0 AND ([Key] + ':') NOT LIKE '%[^A-Za-z0-9:-]%'");
                table.ForeignKey(
                    name: "FK_repository_collaboration_pages_room",
                    column: x => x.ResourceId,
                    principalSchema: "cellbridge_documents",
                    principalTable: "repository_collaboration",
                    principalColumn: "ResourceId",
                    onDelete: ReferentialAction.Cascade);
            });

        migrationBuilder.UpdateData(
            schema: "cellbridge_documents",
            table: "schema_version",
            keyColumn: "Id",
            keyValue: 1,
            column: "Version",
            value: 2);

        migrationBuilder.CreateIndex(
            name: "IX_repository_collaboration_expires",
            schema: "cellbridge_documents",
            table: "repository_collaboration",
            column: "ExpiresUtc");

        migrationBuilder.CreateIndex(
            name: "IX_repository_collaboration_pages_version",
            schema: "cellbridge_documents",
            table: "repository_collaboration_pages",
            columns: new[] { "ResourceId", "Version" });
    }

    /// <inheritdoc />
    protected override void Down(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.DropTable(
            name: "repository_collaboration_pages",
            schema: "cellbridge_documents");

        migrationBuilder.DropTable(
            name: "repository_collaboration",
            schema: "cellbridge_documents");

        migrationBuilder.UpdateData(
            schema: "cellbridge_documents",
            table: "schema_version",
            keyColumn: "Id",
            keyValue: 1,
            column: "Version",
            value: 1);
    }
}
