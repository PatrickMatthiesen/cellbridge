using System.Data.Common;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Metadata;

namespace CellBridge.Tests;

public static class NormalizedRelationalSchemaAssertions
{
    public static async Task VerifyAsync(DbContext context, bool sqlServer)
    {
        var tables = context.GetService<IDesignTimeModel>().Model.GetRelationalModel().Tables
            .Where(table => table.Name.Contains("repository_", StringComparison.Ordinal)).ToArray();
        if (tables.Length != 21) throw new InvalidOperationException("The normalized model must have twenty-one tables.");
        await context.Database.OpenConnectionAsync();
        var connection = context.Database.GetDbConnection();
        foreach (var table in tables)
        {
            await using var columns = connection.CreateCommand();
            columns.CommandText = sqlServer ? """
                SELECT c.name, t.name + CASE WHEN t.name IN ('nvarchar','varchar','char','varbinary')
                    THEN '(' + CASE WHEN c.max_length=-1 THEN 'max' ELSE CONVERT(varchar(10),CASE WHEN t.name='nvarchar' THEN c.max_length/2 ELSE c.max_length END) END + ')'
                    WHEN t.name IN ('numeric','decimal') THEN '(' + CONVERT(varchar(10),c.precision) + ',' + CONVERT(varchar(10),c.scale) + ')' ELSE '' END,
                    c.is_nullable, c.collation_name FROM sys.columns c JOIN sys.types t ON c.user_type_id=t.user_type_id
                    WHERE c.object_id=OBJECT_ID(@table)
                """ : """
                SELECT a.attname, format_type(a.atttypid,a.atttypmod), NOT a.attnotnull, col.collname
                FROM pg_attribute a LEFT JOIN pg_collation col ON col.oid=a.attcollation
                WHERE a.attrelid=to_regclass(@table) AND a.attnum>0 AND NOT a.attisdropped
                """;
            var parameter = columns.CreateParameter(); parameter.ParameterName = "table";
            parameter.Value = (table.Schema ?? (sqlServer ? "dbo" : "public")) + "." + table.Name;
            columns.Parameters.Add(parameter);
            var actual = new Dictionary<string, (string Type, bool Nullable, string? Collation)>(StringComparer.Ordinal);
            await using (var reader = await columns.ExecuteReaderAsync())
                while (await reader.ReadAsync())
                    actual.Add(reader.GetString(0), (reader.GetString(1), reader.GetBoolean(2), reader.IsDBNull(3) ? null : reader.GetString(3)));
            if (actual.Count != table.Columns.Count()) throw new InvalidOperationException(table.Name + " column count differs from its frozen model.");
            foreach (var column in table.Columns)
            {
                if (!actual.TryGetValue(column.Name, out var value) || !string.Equals(value.Type, column.StoreType, StringComparison.OrdinalIgnoreCase) || value.Nullable != column.IsNullable)
                    throw new InvalidOperationException(table.Name + "." + column.Name + " type or nullability differs: actual " + value + ", expected " + column.StoreType + ".");
                if (column.Collation is { } collation) Assert.Equal(collation, value.Collation);
            }
            await using var indexes = connection.CreateCommand();
            indexes.CommandText = sqlServer ? """
                SELECT i.name, c.name, i.is_unique, ic.key_ordinal FROM sys.indexes i
                JOIN sys.index_columns ic ON i.object_id=ic.object_id AND i.index_id=ic.index_id
                JOIN sys.columns c ON c.object_id=ic.object_id AND c.column_id=ic.column_id
                WHERE i.object_id=OBJECT_ID(@table) AND ic.key_ordinal>0 ORDER BY i.name,ic.key_ordinal
                """ : """
                SELECT idx.relname, coalesce(a.attname, pg_get_indexdef(i.indexrelid, key.ordinality::int, true)), i.indisunique, key.ordinality::int
                FROM pg_index i JOIN pg_class idx ON idx.oid=i.indexrelid
                CROSS JOIN LATERAL unnest(i.indkey) WITH ORDINALITY AS key(attnum,ordinality)
                LEFT JOIN pg_attribute a ON a.attrelid=i.indrelid AND a.attnum=key.attnum
                WHERE i.indrelid=to_regclass(@table) ORDER BY idx.relname,key.ordinality
                """;
            parameter = indexes.CreateParameter(); parameter.ParameterName = "table";
            parameter.Value = (table.Schema ?? (sqlServer ? "dbo" : "public")) + "." + table.Name;
            indexes.Parameters.Add(parameter);
            var actualIndexes = new Dictionary<string, (List<string> Columns, bool Unique)>(StringComparer.Ordinal);
            await using (var reader = await indexes.ExecuteReaderAsync())
                while (await reader.ReadAsync())
                {
                    var name = reader.GetString(0);
                    if (!actualIndexes.TryGetValue(name, out var value)) actualIndexes[name] = value = ([], reader.GetBoolean(2));
                    value.Columns.Add(reader.GetString(1));
                }
            var expectedIndexes = table.Indexes.Select(index => (index.Name, Names: index.Columns.Select(column => column.Name).ToArray(), index.IsUnique))
                .Append((Name: table.PrimaryKey!.Name, Names: table.PrimaryKey.Columns.Select(column => column.Name).ToArray(), IsUnique: true)).ToArray();
            // PostgreSQL expression indexes are outside the EF model.
            if (table.Name == "cellbridge_repository_heads")
            {
                Assert.True(actualIndexes.Remove("IX_repository_heads_catalog", out var catalog));
                Assert.False(catalog.Unique);
                Assert.Collection(catalog.Columns,
                    expression => Assert.Contains("left(\"PathKey\", 384)", expression.Replace("\"left\"", "left")),
                    id => Assert.Equal("ResourceId", id));
            }
            if (actualIndexes.Count != expectedIndexes.Length) throw new InvalidOperationException(table.Name + " index count differs.");
            foreach (var index in expectedIndexes)
                if (!actualIndexes.TryGetValue(index.Name, out var value) || value.Unique != index.IsUnique || !value.Columns.SequenceEqual(index.Names))
                    throw new InvalidOperationException(table.Name + "." + index.Name + " key columns or uniqueness differ.");
        }

        await using var pending = connection.CreateCommand();
        pending.CommandText = sqlServer ? """
            SELECT filter_definition FROM sys.indexes
            WHERE object_id = OBJECT_ID(N'cellbridge_documents.repository_references') AND name = N'IX_repository_references_pending'
            """ : """
            SELECT pg_get_expr(indpred, indrelid) FROM pg_index
            WHERE indrelid = 'cellbridge_repository_references'::regclass
                AND indexrelid = '"IX_repository_references_pending"'::regclass
            """;
        var predicate = Assert.IsType<string>(await pending.ExecuteScalarAsync());
        Assert.Equal(sqlServer ? "[IsPending]=1" : "\"IsPending\"=true",
            predicate.Replace("(", "").Replace(")", "").Replace(" ", ""));
    }
}
