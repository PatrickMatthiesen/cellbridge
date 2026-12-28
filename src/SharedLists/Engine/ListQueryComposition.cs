using System.Linq.Expressions;
using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine
{
    private static Expression NumericComparison(Expression left, Expression right) => Expression.Condition(
        Expression.OrElse(Expression.Equal(left, Expression.Constant(null, left.Type)), Expression.Equal(right, Expression.Constant(null, right.Type))),
        Expression.Constant(null, typeof(int?)), Expression.Condition(Expression.Equal(left,right), Expression.Constant((int?)0, typeof(int?)),
            Expression.Condition(Expression.LessThan(left,right), Expression.Constant((int?)-1, typeof(int?)), Expression.Constant((int?)1, typeof(int?)))));

    private static IQueryable<RecordRow> ApplyFilters(IQueryable<RecordRow> records,
        IReadOnlyDictionary<Guid, ListField> fields, ListQuery query)
    {
        if (query.Filters is not { Count: > 0 } filters) return records;
        var row = Expression.Parameter(typeof(RecordRow), "row");
        if (query.FilterMode == ListFilterMode.All)
        {
            foreach (var filter in filters)
                records = records.Where(Expression.Lambda<Func<RecordRow, bool>>(FilterPredicate(fields[filter.FieldId], filter, row), row));
            return records;
        }

        var predicate = FilterPredicate(fields[filters[0].FieldId], filters[0], row);
        for (var index = 1; index < filters.Count; index++)
        {
            var filter = filters[index];
            predicate = Expression.OrElse(predicate, FilterPredicate(fields[filter.FieldId], filter, row));
        }
        return records.Where(Expression.Lambda<Func<RecordRow, bool>>(predicate, row));
    }

    private static Expression FilterPredicate(ListField field, RecordFilter filter, Expression row)
    {
        Expression predicate;
        if (filter.Value is null)
        {
            predicate = FieldIsNull(field, row);
            if (filter.Operator == FilterOperator.NotEqual) predicate = Expression.Not(predicate);
        }
        else if (filter.Operator is FilterOperator.Contains or FilterOperator.StartsWith)
        {
            var text = (string)ListValidation.Scalar(field, filter.Value)!;
            predicate = text.Length == 0 ? Expression.Not(FieldIsNull(field, row))
                : FilterTextSearch(field, row, text, filter.Operator == FilterOperator.StartsWith);
        }
        else if (filter.Operator is FilterOperator.Equal or FilterOperator.NotEqual &&
                 FilterEquality(field, filter, row) is { } equality)
        {
            predicate = filter.Operator == FilterOperator.Equal ? equality : Expression.Not(equality);
        }
        else
        {
            var comparison = FilterComparison(field, filter, row);
            var zero = Expression.Constant(0, comparison.Type);
            predicate = filter.Operator switch
            {
                FilterOperator.Equal => Expression.Equal(comparison, zero),
                FilterOperator.NotEqual => Expression.NotEqual(comparison, zero),
                FilterOperator.GreaterThan => Expression.GreaterThan(comparison, zero),
                FilterOperator.GreaterOrEqual => Expression.GreaterThanOrEqual(comparison, zero),
                FilterOperator.LessThan => Expression.LessThan(comparison, zero),
                FilterOperator.LessOrEqual => Expression.LessThanOrEqual(comparison, zero),
                _ => throw Validation("Unknown query operator.")
            };
        }
        return predicate;
    }

    private static IOrderedQueryable<RecordRow> ApplyOrder(IQueryable<RecordRow> records,
        (ListField Field, bool Descending)[] sorts, bool idDescending)
    {
        var row = Expression.Parameter(typeof(RecordRow), "row");
        var id = Expression.Lambda(RecordIdKey(row), row);
        var then = false;
        foreach (var (field, descending) in sorts)
        {
            var value = SortKey(field, row);
            var isNull = Expression.Lambda(Expression.Equal(value, Expression.Constant(null, value.Type)), row);
            records = OrderExpression(records, isNull, !descending, then);
            records = OrderExpression(records, Expression.Lambda(value, row), descending, true);
            then = true;
        }
        return OrderExpression(records, id, idDescending, then);
    }

    private static IOrderedQueryable<RecordRow> OrderExpression(IQueryable<RecordRow> records,
        LambdaExpression key, bool descending, bool then)
    {
        var method = then ? descending ? nameof(Queryable.ThenByDescending) : nameof(Queryable.ThenBy)
            : descending ? nameof(Queryable.OrderByDescending) : nameof(Queryable.OrderBy);
        return (IOrderedQueryable<RecordRow>)records.Provider.CreateQuery<RecordRow>(Expression.Call(
            typeof(Queryable), method, [typeof(RecordRow), key.ReturnType], records.Expression, Expression.Quote(key)));
    }

    private static IQueryable<RecordRow?> PageAfterSort(IQueryable<RecordRow> records,
        IQueryable<RecordRow> anchors, (ListField Field, bool Descending)[] sorts, bool idDescending, int limit)
    {
        var row = Expression.Parameter(typeof(RecordRow), "candidate");
        var anchor = Expression.Parameter(typeof(RecordRow), "anchor");
        var idComparison = RecordIdComparison(row, anchor);
        var predicate = CompareToZero(idComparison, idDescending);
        // A later key is consulted only when every earlier key ties with the anchor.
        for (var index = sorts.Length - 1; index >= 0; index--)
        {
            var (field, descending) = sorts[index];
            var rowNull = FieldIsNull(field, row);
            var anchorNull = FieldIsNull(field, anchor);
            var bothPresent = Expression.AndAlso(Expression.Not(rowNull), Expression.Not(anchorNull));
            var comparison = SortComparison(field, row, anchor);
            var equal = Expression.OrElse(Expression.AndAlso(rowNull, anchorNull),
                Expression.AndAlso(bothPresent,
                    Expression.Equal(comparison, Expression.Constant(0, comparison.Type))));
            var nullAfter = descending
                ? Expression.AndAlso(rowNull, Expression.Not(anchorNull))
                : Expression.AndAlso(Expression.Not(rowNull), anchorNull);
            var valueAfter = Expression.AndAlso(bothPresent, CompareToZero(comparison, descending));
            predicate = Expression.OrElse(Expression.OrElse(nullAfter, valueAfter), Expression.AndAlso(equal, predicate));
        }
        var candidates = records.Where(Expression.Lambda<Func<RecordRow, bool>>(predicate, row));
        var page = ApplyOrder(candidates, sorts, idDescending).Take(limit).DefaultIfEmpty();
        // The anchor parameter remains in the correlated subquery until SelectMany
        // binds it. A missing anchor produces no rows; an exhausted page has one null.
        var collection = Expression.Lambda<Func<RecordRow, IEnumerable<RecordRow>>>(page.Expression, anchor);
        return anchors.SelectMany(collection, (_, candidate) => candidate);
    }

    private static Expression CompareToZero(Expression comparison, bool descending) => descending
        ? Expression.LessThan(comparison, Expression.Constant(0, comparison.Type))
        : Expression.GreaterThan(comparison, Expression.Constant(0, comparison.Type));

    private static Expression Substitute<T>(Expression<T> expression, params Expression[] arguments)
    {
        Expression body = expression.Body;
        for (var i = 0; i < arguments.Length; i++) body = new ReplaceParameter(expression.Parameters[i], arguments[i]).Visit(body);
        return body;
    }

    private sealed class ReplaceParameter(ParameterExpression parameter, Expression replacement) : ExpressionVisitor
    {
        protected override Expression VisitParameter(ParameterExpression node) => node == parameter ? replacement : base.VisitParameter(node);
    }
}
