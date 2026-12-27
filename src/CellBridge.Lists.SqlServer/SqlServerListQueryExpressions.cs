using System.Linq.Expressions;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.SqlServer;

internal sealed partial class EfListEngine
{
    private static Expression JsonValue(ListField field, Expression row)
    {
        var path = $"$.\"{field.Id:D}\"";
        return Substitute<Func<RecordRow, string?>>(value => SqlServerListDbContext.JsonValue(value.ValuesJson, path), row);
    }

    private static Expression IntegerValue(ListField field, Expression row) =>
        Substitute<Func<string?, long?>>(value => (long?)Convert.ToInt64(value), JsonValue(field, row));

    private static Expression ScalarKey(ListField field, Expression row)
    {
        // Leave room for the terminator in JSON_VALUE's nvarchar(4000) result.
        // Longer text uses OPENJSON inside scalar_key without a length limit.
        if (field.Type == ListFieldType.Choice || field.Type == ListFieldType.Text && field.MaxLength < 4000)
        {
            var terminator = "\0";
            return Substitute<Func<string?, string?>>(value => value == null ? null : value + terminator, JsonValue(field, row));
        }
        if (field.Type is ListFieldType.Boolean or ListFieldType.Reference or ListFieldType.Date)
            return JsonValue(field, row);
        var key = field.Id.ToString("D");
        var type = (int)field.Type;
        return Substitute<Func<RecordRow, string?>>(value => SqlServerListDbContext.ScalarKey(value.ValuesJson, key, type), row);
    }

    private static Expression FieldIsNull(ListField field, Expression row) =>
        Expression.Equal(field.Type == ListFieldType.Integer ? JsonValue(field, row) : ScalarKey(field, row),
            Expression.Constant(null, typeof(string)));

    private static Expression SortKey(ListField field, Expression row) =>
        field.Type == ListFieldType.Integer ? IntegerValue(field, row) :
        Substitute<Func<string?, string?>>(value => EF.Functions.Collate(value!, "Latin1_General_100_BIN2"), ScalarKey(field, row));

    private static Expression RecordIdKey(Expression row) => Substitute<Func<RecordRow, Guid>>(value =>
        EF.Property<Guid>(value, SqlServerListDbContext.RecordIdKey), row);

    private static Expression RecordIdComparison(Expression row, Expression anchor) =>
        Substitute<Func<Guid, Guid, int>>((a, b) => a.CompareTo(b), RecordIdKey(row), RecordIdKey(anchor));

    private static Expression SortComparison(ListField field, Expression row, Expression anchor) =>
        field.Type == ListFieldType.Integer ? NumericComparison(IntegerValue(field, row), IntegerValue(field, anchor)) :
        Substitute<Func<string?, string?, int?>>((a, b) => SqlServerListDbContext.KeyCompare(a, b), ScalarKey(field, row), ScalarKey(field, anchor));

    private static Expression? FilterEquality(ListField field, RecordFilter filter, Expression row)
    {
        if (field.Type is ListFieldType.Integer or ListFieldType.Decimal) return null;
        var literal = field.Type == ListFieldType.Boolean ? filter.Value!.ToJsonString()
            : JsonSerializer.Deserialize<string>(filter.Value!.ToJsonString());
        if (field.Type is ListFieldType.Text or ListFieldType.Choice) literal += "\0";
        var scalar = field.Type == ListFieldType.Timestamp ? JsonValue(field, row) : ScalarKey(field, row);
        return Substitute<Func<string?, bool>>(value => EF.Functions.Collate(value!, "Latin1_General_100_BIN2") == literal, scalar);
    }

    private static Expression FilterComparison(ListField field, RecordFilter filter, Expression row)
    {
        if (field.Type == ListFieldType.Integer)
        {
            var number = JsonSerializer.Deserialize<long>(filter.Value!.ToJsonString());
            return NumericComparison(IntegerValue(field, row), Substitute<Func<long?>>(() => number));
        }
        if (field.Type is ListFieldType.Text or ListFieldType.Date)
        {
            var literal = JsonSerializer.Deserialize<string>(filter.Value!.ToJsonString());
            if (field.Type == ListFieldType.Text) literal += "\0";
            return Substitute<Func<string?, int?>>(scalar => SqlServerListDbContext.KeyCompare(scalar, literal), ScalarKey(field, row));
        }
        var key = field.Id.ToString("D");
        var type = (int)field.Type;
        var value = new JsonObject { [key] = filter.Value!.DeepClone() }.ToJsonString();
        return Substitute<Func<string?, int?>>(scalar => SqlServerListDbContext.KeyCompare(scalar,
            SqlServerListDbContext.ScalarKey(value, key, type)), ScalarKey(field, row));
    }
}
