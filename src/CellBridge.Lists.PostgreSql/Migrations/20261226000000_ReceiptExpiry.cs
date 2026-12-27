using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.PostgreSql.Migrations;

[DbContext(typeof(PostgreSqlListDbContext))]
[Migration("20261226000000_ReceiptExpiry")]
public sealed class ReceiptExpiry : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.CreateIndex("create_receipts_by_expiry", "create_receipts",
            new[] { "workspace_id", "expires_utc" }, schema: "cellbridge_lists");
        // Split the UTF-8 input once. Repeated substring(value, n, 1) rescanned
        // every preceding multibyte character for every UTF-16 code unit.
        migrationBuilder.Sql("""
            CREATE OR REPLACE FUNCTION cellbridge_lists.utf16_key(value text)
            RETURNS bytea LANGUAGE sql IMMUTABLE PARALLEL SAFE STRICT AS $function$
              SELECT decode(coalesce(string_agg(
                CASE WHEN cp<=65535 THEN lpad(to_hex(cp),4,'0')
                     ELSE to_hex(((cp-65536)>>10)+55296) || to_hex(((cp-65536)&1023)+56320)
                END, '' ORDER BY n), ''), 'hex')
              FROM (SELECT ascii(ch) AS cp, n
                    FROM string_to_table(value, NULL) WITH ORDINALITY AS chars(ch,n)) codepoints
            $function$;

            UPDATE cellbridge_lists.schema_version SET version=5 WHERE singleton AND version=4;
            """);
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("The Lists schema migration does not support destructive downgrade.");
}
