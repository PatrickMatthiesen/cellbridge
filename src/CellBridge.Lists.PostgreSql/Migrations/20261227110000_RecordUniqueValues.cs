using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.PostgreSql.Migrations;

[DbContext(typeof(PostgreSqlListDbContext))]
[Migration("20261227110000_RecordUniqueValues")]
public sealed class RecordUniqueValues : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder) => migrationBuilder.Sql("""
        CREATE TABLE cellbridge_lists.record_unique_values (
            workspace_id uuid NOT NULL,
            list_id uuid NOT NULL,
            record_id uuid NOT NULL,
            field_id uuid NOT NULL,
            value_key bytea NOT NULL,
            CONSTRAINT record_unique_values_pkey PRIMARY KEY (workspace_id, list_id, record_id, field_id),
            CONSTRAINT record_unique_values_identity_fk FOREIGN KEY (workspace_id, list_id, record_id)
                REFERENCES cellbridge_lists.record_tombstones (workspace_id, list_id, record_id) ON DELETE CASCADE,
            CONSTRAINT record_unique_values_length CHECK (octet_length(value_key) BETWEEN 1 AND 768)
        );
        CREATE UNIQUE INDEX record_unique_values_by_field
            ON cellbridge_lists.record_unique_values (workspace_id, list_id, field_id, value_key);

        ALTER TABLE cellbridge_lists.record_unique_values ENABLE ROW LEVEL SECURITY;
        ALTER TABLE cellbridge_lists.record_unique_values FORCE ROW LEVEL SECURITY;
        CREATE POLICY workspace_isolation ON cellbridge_lists.record_unique_values
            USING (workspace_id = NULLIF(current_setting('cellbridge.workspace_id', true), '')::uuid)
            WITH CHECK (workspace_id = NULLIF(current_setting('cellbridge.workspace_id', true), '')::uuid);
        UPDATE cellbridge_lists.schema_version SET version=8 WHERE singleton AND version=7;
        """);

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
