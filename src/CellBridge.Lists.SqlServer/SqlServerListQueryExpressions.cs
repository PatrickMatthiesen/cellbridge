using System.Linq.Expressions;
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

    private static Expression TimestampValue(ListField field, Expression row) =>
        Substitute<Func<string?, DateTimeOffset?>>(value => SqlServerListDbContext.TimestampValue(value), JsonValue(field, row));

    private static bool UsesUnboundedScalarKey(ListField field) =>
        ListValidation.IsDecimal(field.Type) || field.Type == ListFieldType.Text && field.MaxLength >= 4000;

    private static Expression ScalarKey(ListField field, Expression row)
    {
        if (UsesUnboundedScalarKey(field))
        {
            // OPENJSON retains long text. Decimals need the exact key because
            // their full integer and fractional ranges exceed SQL's maximum precision.
            var key = field.Id.ToString("D");
            var type = ScalarKeyType(field.Type);
            return Substitute<Func<RecordRow, string?>>(value => SqlServerListDbContext.ScalarKey(value.ValuesJson, key, type), row);
        }
        var scalar = JsonValue(field, row);
        if (!ListValidation.IsOrdinalText(field.Type)) return scalar;
        // A terminator below every allowed UTF-16 code unit defeats SQL space padding.
        // Bounded text leaves room for it within JSON_VALUE's nvarchar(4000) result.
        var terminator = "\0";
        return Substitute<Func<string?, string?>>(value => value == null ? null : value + terminator, scalar);
    }

    private static int ScalarKeyType(ListFieldType type) =>
        ListValidation.IsDecimal(type) ? (int)ListFieldType.Decimal : (int)type;

    private static Expression FieldIsNull(ListField field, Expression row)
    {
        Expression value;
        if (ListValidation.IsStructured(field.Type))
        {
            var path = $"$.\"{field.Id:D}\"";
            value = Substitute<Func<RecordRow, string?>>(record => SqlServerListDbContext.JsonQuery(record.ValuesJson, path), row);
        }
        else value = UsesUnboundedScalarKey(field) ? ScalarKey(field, row) : JsonValue(field, row);
        return Expression.Equal(value, Expression.Constant(null, typeof(string)));
    }

    private static Expression SortKey(ListField field, Expression row) => field.Type switch
    {
        _ when ListValidation.IsInteger(field.Type) => IntegerValue(field, row),
        ListFieldType.Timestamp => TimestampValue(field, row),
        _ => BinaryCollation(ScalarKey(field, row))
    };

    private static Expression BinaryCollation(Expression scalar) =>
        Substitute<Func<string?, string?>>(value => EF.Functions.Collate(value!, "Latin1_General_100_BIN2"), scalar);

    private static Expression RecordIdKey(Expression row) => Substitute<Func<RecordRow, Guid>>(value =>
        EF.Property<Guid>(value, SqlServerListDbContext.RecordIdKey), row);

    private static Expression RecordIdComparison(Expression row, Expression anchor) =>
        Substitute<Func<Guid, Guid, int>>((a, b) => a.CompareTo(b), RecordIdKey(row), RecordIdKey(anchor));

    private static Expression SortComparison(ListField field, Expression row, Expression anchor)
    {
        var left = SortKey(field, row);
        var right = SortKey(field, anchor);
        return ListValidation.IsInteger(field.Type) || field.Type == ListFieldType.Timestamp
            ? NumericComparison(left, right) : CompareStrings(left, right);
    }

    // EF translates Compare against zero to the corresponding SQL operator.
    private static Expression CompareStrings(Expression left, Expression right) =>
        Substitute<Func<string?, string?, int>>((a, b) => string.Compare(a, b), left, right);

    private static Expression FilterTextSearch(ListField field, Expression row, string text, bool startsWith)
    {
        // JSON_VALUE can return at most 4000 characters. For long fields remove
        // scalar_key's ordinal sort terminator before passing the value to CHARINDEX.
        var binary = Substitute<Func<string?, string>>(value => EF.Functions.Collate(value!, "Latin1_General_100_BIN2"),
            field.MaxLength <= 4000 ? JsonValue(field, row) : ScalarKey(field, row));
        var value = field.MaxLength <= 4000 ? binary : Substitute<Func<string, string>>(
            key => key.Substring(0, EF.Functions.DataLength(key)!.Value / 2 - 1), binary);
        // EF's IndexOf translation tests for an empty needle with SQL equality.
        // SQL Server's padding rules also equate an all-space needle with empty.
        return startsWith
            ? Substitute<Func<string?, bool>>(scalar => SqlServerListDbContext.CharIndex(text, scalar) == 1, value)
            : Substitute<Func<string?, bool>>(scalar => SqlServerListDbContext.CharIndex(text, scalar) > 0, value);
    }

    private static Expression? FilterEquality(ListField field, RecordFilter filter, Expression row)
    {
        if (ListValidation.IsInteger(field.Type))
        {
            var number = (long)ListValidation.Scalar(field, filter.Value)!;
            return Substitute<Func<long?, bool>>(value => value == number, IntegerValue(field, row));
        }
        return Expression.Equal(BinaryCollation(ScalarKey(field, row)), FilterKey(field, filter));
    }

    private static Expression FilterComparison(ListField field, RecordFilter filter, Expression row)
    {
        if (ListValidation.IsInteger(field.Type))
        {
            var number = (long)ListValidation.Scalar(field, filter.Value)!;
            return NumericComparison(IntegerValue(field, row), Substitute<Func<long?>>(() => number));
        }
        if (field.Type == ListFieldType.Timestamp)
        {
            var timestamp = DateTimeOffset.Parse((string)ListValidation.Scalar(field, filter.Value)!,
                System.Globalization.CultureInfo.InvariantCulture);
            return NumericComparison(TimestampValue(field, row), Substitute<Func<DateTimeOffset?>>(() => timestamp));
        }
        return CompareStrings(BinaryCollation(ScalarKey(field, row)), FilterKey(field, filter));
    }

    private static Expression FilterKey(ListField field, RecordFilter filter)
    {
        if (!ListValidation.IsDecimal(field.Type))
        {
            var literal = field.Type == ListFieldType.Boolean ? filter.Value!.ToJsonString()
                : (string)ListValidation.Scalar(field, filter.Value)!;
            if (ListValidation.IsOrdinalText(field.Type)) literal += "\0";
            return Substitute<Func<string>>(() => literal);
        }

        var key = field.Id.ToString("D");
        var type = ScalarKeyType(field.Type);
        var value = new JsonObject { [key] = filter.Value!.DeepClone() }.ToJsonString();
        return Substitute<Func<string?>>(() => SqlServerListDbContext.ScalarKey(value, key, type));
    }
}
