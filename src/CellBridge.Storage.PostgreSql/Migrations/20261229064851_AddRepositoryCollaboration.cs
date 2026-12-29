using System;
using Microsoft.EntityFrameworkCore.Migrations;

#nullable disable

namespace CellBridge.Storage.PostgreSql.Migrations;

/// <inheritdoc />
internal sealed partial class AddRepositoryCollaboration : Migration
{
    internal const string MigrationId = "20261229064851_AddRepositoryCollaboration";

    /// <inheritdoc />
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.CreateTable(
            name: "cellbridge_repository_collaboration",
            columns: table => new
            {
                ResourceId = table.Column<Guid>(type: "uuid", nullable: false),
                Epoch = table.Column<Guid>(type: "uuid", nullable: false),
                Version = table.Column<long>(type: "bigint", nullable: false),
                Lifecycle = table.Column<long>(type: "bigint", nullable: false),
                ContentVersion = table.Column<long>(type: "bigint", nullable: false),
                ExpiresUtc = table.Column<DateTime>(type: "timestamp with time zone", nullable: true)
            },
            constraints: table =>
            {
                table.PrimaryKey("PK_repository_collaboration", x => x.ResourceId);
            });

        migrationBuilder.CreateTable(
            name: "cellbridge_repository_collaboration_pages",
            columns: table => new
            {
                ResourceId = table.Column<Guid>(type: "uuid", nullable: false),
                Key = table.Column<string>(type: "character varying(80)", unicode: false, maxLength: 80, nullable: false, collation: "C"),
                Page = table.Column<int>(type: "integer", nullable: false),
                Version = table.Column<long>(type: "bigint", nullable: false),
                Data = table.Column<byte[]>(type: "bytea", maxLength: 65536, nullable: true)
            },
            constraints: table =>
            {
                table.PrimaryKey("PK_repository_collaboration_pages", x => new { x.ResourceId, x.Key, x.Page });
                table.CheckConstraint("CK_repository_collaboration_pages_data", "octet_length(\"Data\") <= 65536");
                table.CheckConstraint("CK_repository_collaboration_pages_key", "\"Key\" ~ '^[A-Za-z0-9:-]+$'");
                table.ForeignKey(
                    name: "FK_repository_collaboration_pages_room",
                    column: x => x.ResourceId,
                    principalTable: "cellbridge_repository_collaboration",
                    principalColumn: "ResourceId",
                    onDelete: ReferentialAction.Cascade);
            });

        migrationBuilder.CreateIndex(
            name: "IX_repository_collaboration_expires",
            table: "cellbridge_repository_collaboration",
            column: "ExpiresUtc");

        migrationBuilder.CreateIndex(
            name: "IX_repository_collaboration_pages_version",
            table: "cellbridge_repository_collaboration_pages",
            columns: new[] { "ResourceId", "Version" });

        migrationBuilder.Sql("UPDATE cellbridge_schema SET version = 2 WHERE singleton AND version = 1;");
    }

    /// <inheritdoc />
    protected override void Down(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.DropTable(
            name: "cellbridge_repository_collaboration_pages");

        migrationBuilder.DropTable(
            name: "cellbridge_repository_collaboration");

        migrationBuilder.Sql("UPDATE cellbridge_schema SET version = 1 WHERE singleton AND version = 2;");
    }
}
