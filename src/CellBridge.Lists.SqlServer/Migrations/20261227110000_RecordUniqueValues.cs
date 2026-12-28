using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.SqlServer.Migrations;

[DbContext(typeof(SqlServerListDbContext))]
[Migration("20261227110000_RecordUniqueValues")]
public sealed class RecordUniqueValues : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.Sql("""
            CREATE TABLE cellbridge_lists.record_unique_values (
                workspace_id uniqueidentifier NOT NULL,
                list_id uniqueidentifier NOT NULL,
                record_id uniqueidentifier NOT NULL,
                field_id uniqueidentifier NOT NULL,
                value_key varbinary(768) NOT NULL,
                CONSTRAINT record_unique_values_pkey PRIMARY KEY (workspace_id, list_id, record_id, field_id),
                CONSTRAINT record_unique_values_identity_fk FOREIGN KEY (workspace_id, list_id, record_id)
                    REFERENCES cellbridge_lists.record_tombstones (workspace_id, list_id, record_id),
                CONSTRAINT record_unique_values_length CHECK (DATALENGTH(value_key) BETWEEN 1 AND 768)
            );
            """);
        migrationBuilder.Sql("""
            CREATE UNIQUE INDEX record_unique_values_by_field
                ON cellbridge_lists.record_unique_values (workspace_id, list_id, field_id, value_key);
            """);
        migrationBuilder.Sql("""
            CREATE SECURITY POLICY cellbridge_lists.record_unique_values_isolation
                ADD FILTER PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                    ON cellbridge_lists.record_unique_values,
                ADD BLOCK PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                    ON cellbridge_lists.record_unique_values AFTER INSERT,
                ADD BLOCK PREDICATE cellbridge_lists.workspace_visible(workspace_id)
                    ON cellbridge_lists.record_unique_values AFTER UPDATE
                WITH (STATE = ON, SCHEMABINDING = ON);
            """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
