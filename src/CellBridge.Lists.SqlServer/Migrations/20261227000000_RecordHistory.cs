using System;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.SqlServer.Migrations;

[DbContext(typeof(SqlServerListDbContext))]
[Migration("20261227000000_RecordHistory")]
public sealed class RecordHistory : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.CreateTable(
            name: "deleted_records",
            schema: "cellbridge_lists",
            columns: table => new
            {
                workspace_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                list_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                record_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                revision = table.Column<long>(type: "bigint", nullable: false),
                number = table.Column<long>(type: "bigint", nullable: false),
                deleted_utc = table.Column<DateTimeOffset>(type: "datetimeoffset", nullable: false),
                deleted_by = table.Column<string>(type: "nvarchar(max)", nullable: false, collation: "Latin1_General_100_BIN2"),
                stored_bytes = table.Column<long>(type: "bigint", nullable: false)
            },
            constraints: table =>
            {
                table.PrimaryKey("deleted_records_pkey", x => new { x.workspace_id, x.list_id, x.record_id });
                table.CheckConstraint("deleted_records_valid", "revision > 1 AND number > 0 AND stored_bytes > 0");
                table.ForeignKey(
                    name: "deleted_records_identity_fk",
                    columns: x => new { x.workspace_id, x.list_id, x.record_id },
                    principalSchema: "cellbridge_lists",
                    principalTable: "record_tombstones",
                    principalColumns: new[] { "workspace_id", "list_id", "record_id" });
            });

        migrationBuilder.CreateTable(
            name: "record_revisions",
            schema: "cellbridge_lists",
            columns: table => new
            {
                workspace_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                list_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                record_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                revision = table.Column<long>(type: "bigint", nullable: false),
                schema_version = table.Column<long>(type: "bigint", nullable: false),
                number = table.Column<long>(type: "bigint", nullable: false),
                values_json = table.Column<string>(type: "nvarchar(max)", nullable: false, collation: "Latin1_General_100_BIN2"),
                created_utc = table.Column<DateTimeOffset>(type: "datetimeoffset", nullable: false),
                modified_utc = table.Column<DateTimeOffset>(type: "datetimeoffset", nullable: false),
                created_by = table.Column<string>(type: "nvarchar(max)", nullable: false, collation: "Latin1_General_100_BIN2"),
                modified_by = table.Column<string>(type: "nvarchar(max)", nullable: false, collation: "Latin1_General_100_BIN2"),
                stored_bytes = table.Column<long>(type: "bigint", nullable: false)
            },
            constraints: table =>
            {
                table.PrimaryKey("record_revisions_pkey", x => new { x.workspace_id, x.list_id, x.record_id, x.revision });
                table.CheckConstraint("record_revisions_valid", "revision > 0 AND number > 0 AND stored_bytes > 0 AND ISJSON(values_json) = 1");
                table.ForeignKey(
                    name: "record_revisions_identity_fk",
                    columns: x => new { x.workspace_id, x.list_id, x.record_id },
                    principalSchema: "cellbridge_lists",
                    principalTable: "record_tombstones",
                    principalColumns: new[] { "workspace_id", "list_id", "record_id" });
                table.ForeignKey(
                    name: "record_revisions_schema_fk",
                    columns: x => new { x.workspace_id, x.list_id, x.schema_version },
                    principalSchema: "cellbridge_lists",
                    principalTable: "list_schemas",
                    principalColumns: new[] { "workspace_id", "list_id", "schema_version" });
            });

        migrationBuilder.CreateIndex(
            name: "deleted_records_by_number",
            schema: "cellbridge_lists",
            table: "deleted_records",
            columns: new[] { "workspace_id", "list_id", "number" },
            unique: true);

        foreach (var table in new[] { "record_revisions", "deleted_records" })
            migrationBuilder.Sql($"""
                CREATE SECURITY POLICY cellbridge_lists.[{table}_isolation]
                    ADD FILTER PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                        ON cellbridge_lists.[{table}],
                    ADD BLOCK PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                        ON cellbridge_lists.[{table}] AFTER INSERT,
                    ADD BLOCK PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                        ON cellbridge_lists.[{table}] AFTER UPDATE
                    WITH (STATE = ON, SCHEMABINDING = ON);
                """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
