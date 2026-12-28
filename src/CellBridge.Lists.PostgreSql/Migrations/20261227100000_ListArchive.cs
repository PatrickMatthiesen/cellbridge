using System;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace CellBridge.Lists.PostgreSql.Migrations;

[DbContext(typeof(PostgreSqlListDbContext))]
[Migration("20261227100000_ListArchive")]
public sealed class ListArchive : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.AddColumn<DateTimeOffset>("archived_utc", "lists", "timestamp with time zone",
            schema: "cellbridge_lists", nullable: true);
        migrationBuilder.AddColumn<long>("lifecycle_version", "lists", "bigint",
            schema: "cellbridge_lists", nullable: false, defaultValue: 1L);
        migrationBuilder.AddCheckConstraint("lists_lifecycle_version_check", "lists",
            "lifecycle_version > 0", schema: "cellbridge_lists");
        migrationBuilder.Sql("UPDATE cellbridge_lists.schema_version SET version=7 WHERE singleton AND version=6;");
    }

    protected override void Down(MigrationBuilder migrationBuilder) =>
        throw new NotSupportedException("Downgrading would discard Lists archive state.");
}
