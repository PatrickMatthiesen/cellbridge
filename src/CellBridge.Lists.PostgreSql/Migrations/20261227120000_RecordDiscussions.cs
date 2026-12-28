using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.PostgreSql.Migrations;

[DbContext(typeof(PostgreSqlListDbContext))]
[Migration("20261227120000_RecordDiscussions")]
public sealed class RecordDiscussions : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.CreateTable(
            name: "record_discussions",
            schema: "cellbridge_lists",
            columns: table => new
            {
                workspace_id = table.Column<Guid>(type: "uuid", nullable: false),
                list_id = table.Column<Guid>(type: "uuid", nullable: false),
                record_id = table.Column<Guid>(type: "uuid", nullable: false),
                thread_id = table.Column<Guid>(type: "uuid", nullable: false),
                anchor_revision = table.Column<long>(type: "bigint", nullable: false),
                version = table.Column<long>(type: "bigint", nullable: false),
                resolved = table.Column<bool>(type: "boolean", nullable: false),
                message_count = table.Column<int>(type: "integer", nullable: false)
            },
            constraints: table =>
            {
                table.PrimaryKey("record_discussions_pkey", x => new { x.workspace_id, x.list_id, x.record_id, x.thread_id });
                table.CheckConstraint("record_discussions_valid", "anchor_revision > 0 AND version >= message_count AND message_count BETWEEN 1 AND 16");
                table.ForeignKey(
                    name: "record_discussions_identity_fk",
                    columns: x => new { x.workspace_id, x.list_id, x.record_id },
                    principalSchema: "cellbridge_lists",
                    principalTable: "record_tombstones",
                    principalColumns: new[] { "workspace_id", "list_id", "record_id" },
                    onDelete: ReferentialAction.Cascade);
            });

        migrationBuilder.CreateTable(
            name: "record_discussion_messages",
            schema: "cellbridge_lists",
            columns: table => new
            {
                workspace_id = table.Column<Guid>(type: "uuid", nullable: false),
                list_id = table.Column<Guid>(type: "uuid", nullable: false),
                record_id = table.Column<Guid>(type: "uuid", nullable: false),
                thread_id = table.Column<Guid>(type: "uuid", nullable: false),
                message_id = table.Column<Guid>(type: "uuid", nullable: false),
                ordinal = table.Column<int>(type: "integer", nullable: false),
                text = table.Column<string>(type: "character varying(2048)", maxLength: 2048, nullable: false),
                author_display_name = table.Column<string>(type: "character varying(128)", maxLength: 128, nullable: true),
                created_utc = table.Column<DateTimeOffset>(type: "timestamp with time zone", nullable: false)
            },
            constraints: table =>
            {
                table.PrimaryKey("record_discussion_messages_pkey", x => new { x.workspace_id, x.list_id, x.record_id, x.thread_id, x.message_id });
                table.CheckConstraint("record_discussion_messages_valid", "ordinal BETWEEN 1 AND 16");
                table.ForeignKey(
                    name: "record_discussion_messages_thread_fk",
                    columns: x => new { x.workspace_id, x.list_id, x.record_id, x.thread_id },
                    principalSchema: "cellbridge_lists",
                    principalTable: "record_discussions",
                    principalColumns: new[] { "workspace_id", "list_id", "record_id", "thread_id" },
                    onDelete: ReferentialAction.Cascade);
            });

        migrationBuilder.CreateIndex(
            name: "record_discussion_messages_by_ordinal",
            schema: "cellbridge_lists",
            table: "record_discussion_messages",
            columns: new[] { "workspace_id", "list_id", "record_id", "thread_id", "ordinal" },
            unique: true);

        foreach (var table in new[] { "record_discussions", "record_discussion_messages" })
            migrationBuilder.Sql($$"""
                ALTER TABLE cellbridge_lists.{{table}} ENABLE ROW LEVEL SECURITY;
                ALTER TABLE cellbridge_lists.{{table}} FORCE ROW LEVEL SECURITY;
                CREATE POLICY workspace_isolation ON cellbridge_lists.{{table}}
                    USING (workspace_id = NULLIF(current_setting('cellbridge.workspace_id', true), '')::uuid)
                    WITH CHECK (workspace_id = NULLIF(current_setting('cellbridge.workspace_id', true), '')::uuid);
                """);
        migrationBuilder.Sql("UPDATE cellbridge_lists.schema_version SET version=9 WHERE singleton AND version=8;");
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
