using System;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.PostgreSql.Migrations;

[DbContext(typeof(PostgreSqlListDbContext))]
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
                workspace_id = table.Column<Guid>(type: "uuid", nullable: false),
                list_id = table.Column<Guid>(type: "uuid", nullable: false),
                record_id = table.Column<Guid>(type: "uuid", nullable: false),
                revision = table.Column<long>(type: "bigint", nullable: false),
                number = table.Column<long>(type: "bigint", nullable: false),
                deleted_utc = table.Column<DateTimeOffset>(type: "timestamp with time zone", nullable: false),
                deleted_by = table.Column<string>(type: "text", nullable: false),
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
                    principalColumns: new[] { "workspace_id", "list_id", "record_id" },
                    onDelete: ReferentialAction.Cascade);
            });

        migrationBuilder.CreateTable(
            name: "record_revisions",
            schema: "cellbridge_lists",
            columns: table => new
            {
                workspace_id = table.Column<Guid>(type: "uuid", nullable: false),
                list_id = table.Column<Guid>(type: "uuid", nullable: false),
                record_id = table.Column<Guid>(type: "uuid", nullable: false),
                revision = table.Column<long>(type: "bigint", nullable: false),
                schema_version = table.Column<long>(type: "bigint", nullable: false),
                number = table.Column<long>(type: "bigint", nullable: false),
                values_json = table.Column<string>(type: "jsonb", nullable: false),
                created_utc = table.Column<DateTimeOffset>(type: "timestamp with time zone", nullable: false),
                modified_utc = table.Column<DateTimeOffset>(type: "timestamp with time zone", nullable: false),
                created_by = table.Column<string>(type: "text", nullable: false),
                modified_by = table.Column<string>(type: "text", nullable: false),
                stored_bytes = table.Column<long>(type: "bigint", nullable: false)
            },
            constraints: table =>
            {
                table.PrimaryKey("record_revisions_pkey", x => new { x.workspace_id, x.list_id, x.record_id, x.revision });
                table.CheckConstraint("record_revisions_valid", "revision > 0 AND number > 0 AND stored_bytes > 0 AND jsonb_typeof(values_json) = 'object'");
                table.ForeignKey(
                    name: "record_revisions_identity_fk",
                    columns: x => new { x.workspace_id, x.list_id, x.record_id },
                    principalSchema: "cellbridge_lists",
                    principalTable: "record_tombstones",
                    principalColumns: new[] { "workspace_id", "list_id", "record_id" },
                    onDelete: ReferentialAction.Cascade);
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

        migrationBuilder.Sql("""
            DO $setup$
            DECLARE table_name text;
            BEGIN
              FOREACH table_name IN ARRAY ARRAY['record_revisions','deleted_records'] LOOP
                EXECUTE format('ALTER TABLE cellbridge_lists.%I ENABLE ROW LEVEL SECURITY', table_name);
                EXECUTE format('ALTER TABLE cellbridge_lists.%I FORCE ROW LEVEL SECURITY', table_name);
                EXECUTE format($policy$CREATE POLICY workspace_isolation ON cellbridge_lists.%I
                  USING (workspace_id = NULLIF(current_setting('cellbridge.workspace_id', true), '')::uuid)
                  WITH CHECK (workspace_id = NULLIF(current_setting('cellbridge.workspace_id', true), '')::uuid)$policy$, table_name);
              END LOOP;
            END $setup$;
            UPDATE cellbridge_lists.schema_version SET version=6 WHERE singleton AND version=5;
            """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
