using System.Linq.Expressions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Lists.PostgreSql;

internal sealed partial class EfListEngine
{
    private static Expression JsonScalar(ListField field, Expression row)
    {
        var key = field.Id.ToString("D");
        return Substitute<Func<RecordRow, string?>>(row => PostgreSqlListDbContext.JsonText(row.ValuesJson, key), row);
    }

    private static Expression FieldIsNull(ListField field, Expression row) => Expression.Equal(JsonScalar(field, row), Expression.Constant(null, typeof(string)));
    private static Expression RecordIdKey(Expression row) => Expression.Property(row, nameof(RecordRow.RecordId));
    private static Expression RecordIdComparison(Expression row, Expression anchor) =>
        Expression.Call(RecordIdKey(row), nameof(Guid.CompareTo), Type.EmptyTypes, RecordIdKey(anchor));

    private static Expression SortKey(ListField field, Expression row)
    {
        var scalar = JsonScalar(field, row);
        return field.Type switch
        {
            _ when ListValidation.IsInteger(field.Type) => Substitute<Func<string?, long?>>(value => (long?)Convert.ToInt64(value), scalar),
            _ when ListValidation.IsDecimal(field.Type) => Substitute<Func<string?, decimal?>>(value => (decimal?)Convert.ToDecimal(value), scalar),
            ListFieldType.Boolean => Substitute<Func<string?, bool?>>(value => (bool?)Convert.ToBoolean(value), scalar),
            _ when ListValidation.IsOrdinalText(field.Type) => Substitute<Func<string?, byte[]?>>(value => PostgreSqlListDbContext.Utf16Key(value), scalar),
            ListFieldType.Timestamp => Substitute<Func<string?, string?>>(value => EF.Functions.Collate(PostgreSqlListDbContext.TimestampKey(value)!, "C"), scalar),
            _ => Substitute<Func<string?, string?>>(value => EF.Functions.Collate(value!, "C"), scalar)
        };
    }

    private static Expression SortComparison(ListField field, Expression left, Expression right) =>
        CompareScalars(field, JsonScalar(field, left), JsonScalar(field, right));

    private static Expression FilterTextSearch(ListField field, Expression row, string text, bool startsWith)
    {
        var position = Substitute<Func<string?, int>>(value => EF.Functions.Collate(value!, "C").IndexOf(text), JsonScalar(field, row));
        return startsWith ? Expression.Equal(position, Expression.Constant(0))
            : Expression.GreaterThanOrEqual(position, Expression.Constant(0));
    }

    private static Expression CompareScalars(ListField field, Expression left, Expression right) => field.Type switch
    {
        _ when ListValidation.IsInteger(field.Type) => NumericComparison(Substitute<Func<string?, long?>>(value => (long?)Convert.ToInt64(value), left),
            Substitute<Func<string?, long?>>(value => (long?)Convert.ToInt64(value), right)),
        _ when ListValidation.IsDecimal(field.Type) => NumericComparison(Substitute<Func<string?, decimal?>>(value => (decimal?)Convert.ToDecimal(value), left),
            Substitute<Func<string?, decimal?>>(value => (decimal?)Convert.ToDecimal(value), right)),
        _ when ListValidation.IsOrdinalText(field.Type) => Substitute<Func<string?, string?, int>>((a,b) => PostgreSqlListDbContext.Utf16Compare(a,b), left, right),
        ListFieldType.Timestamp => Substitute<Func<string?, string?, int>>((a,b) => PostgreSqlListDbContext.TimestampCompare(a,b), left, right),
        _ => Substitute<Func<string?, string?, int>>((a,b) => PostgreSqlListDbContext.CCompare(a,b), left, right)
    };

    private static Expression? FilterEquality(ListField field, RecordFilter filter, Expression row)
    {
        var scalar = JsonScalar(field, row);
        var value = ListValidation.Scalar(field, filter.Value);
        return value switch
        {
            long number => Substitute<Func<string?, bool>>(text => (long?)Convert.ToInt64(text) == number, scalar),
            decimal number => Substitute<Func<string?, bool>>(text => (decimal?)Convert.ToDecimal(text) == number, scalar),
            bool boolean => Substitute<Func<string?, bool>>(text => (bool?)Convert.ToBoolean(text) == boolean, scalar),
            string text => OrdinalEquality(scalar, text),
            _ => null
        };
    }

    private static Expression OrdinalEquality(Expression scalar, string text)
    {
        // C compares UTF-8 bytes exactly. The UTF-16 key is needed for order only.
        // Dates, references and timestamps also have a single accepted spelling.
        return Substitute<Func<string?, bool>>(value => EF.Functions.Collate(value!, "C") == text,
            scalar);
    }

    private static Expression FilterComparison(ListField field, RecordFilter filter, Expression row)
    {
        var scalar = JsonScalar(field, row);
        var value = ListValidation.Scalar(field, filter.Value);
        if (ListValidation.IsInteger(field.Type))
        {
            var number = (long)value!;
            return NumericComparison(Substitute<Func<string?,long?>>(text => (long?)Convert.ToInt64(text), scalar),
                Substitute<Func<long?>>(() => number));
        }
        if (ListValidation.IsDecimal(field.Type))
        {
            var number = (decimal)value!;
            return NumericComparison(Substitute<Func<string?,decimal?>>(text => (decimal?)Convert.ToDecimal(text), scalar),
                Substitute<Func<decimal?>>(() => number));
        }
        var text = (string?)value;
        return CompareScalars(field, scalar, Substitute<Func<string?>>(() => text));
    }
}
