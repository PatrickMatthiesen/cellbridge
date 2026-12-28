using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.SqlServer.Migrations;

[DbContext(typeof(SqlServerListDbContext))]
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
                workspace_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                list_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                record_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                thread_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                anchor_revision = table.Column<long>(type: "bigint", nullable: false),
                version = table.Column<long>(type: "bigint", nullable: false),
                resolved = table.Column<bool>(type: "bit", nullable: false),
                message_count = table.Column<int>(type: "int", nullable: false)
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
                    principalColumns: new[] { "workspace_id", "list_id", "record_id" });
            });

        migrationBuilder.CreateTable(
            name: "record_discussion_messages",
            schema: "cellbridge_lists",
            columns: table => new
            {
                workspace_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                list_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                record_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                thread_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                message_id = table.Column<Guid>(type: "uniqueidentifier", nullable: false),
                ordinal = table.Column<int>(type: "int", nullable: false),
                text = table.Column<string>(type: "nvarchar(2048)", maxLength: 2048, nullable: false, collation: "Latin1_General_100_BIN2"),
                author_display_name = table.Column<string>(type: "nvarchar(128)", maxLength: 128, nullable: true, collation: "Latin1_General_100_BIN2"),
                created_utc = table.Column<DateTimeOffset>(type: "datetimeoffset", nullable: false)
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
                    principalColumns: new[] { "workspace_id", "list_id", "record_id", "thread_id" });
            });

        migrationBuilder.CreateIndex(
            name: "record_discussion_messages_by_ordinal",
            schema: "cellbridge_lists",
            table: "record_discussion_messages",
            columns: new[] { "workspace_id", "list_id", "record_id", "thread_id", "ordinal" },
            unique: true);

        foreach (var table in new[] { "record_discussions", "record_discussion_messages" })
            migrationBuilder.Sql($$"""
                CREATE SECURITY POLICY cellbridge_lists.{{table}}_isolation
                    ADD FILTER PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                        ON cellbridge_lists.{{table}},
                    ADD BLOCK PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                        ON cellbridge_lists.{{table}} AFTER INSERT,
                    ADD BLOCK PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                        ON cellbridge_lists.{{table}} AFTER UPDATE
                    WITH (STATE = ON, SCHEMABINDING = ON);
                """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
