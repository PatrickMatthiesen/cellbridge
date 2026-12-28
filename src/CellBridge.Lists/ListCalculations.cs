using System.Text.Json.Nodes;

namespace CellBridge.Lists;

public static class ListCalculations
{
    public const int MaxColumns = 16;
    public const int MaxDepth = 8;
    public const int MaxNodes = 128;
    public const int MaxPageSize = 500;
    public const int MaxNodeVisitsPerPage = 32_000;

    /// <summary>Evaluates caller-owned formulas over one page from the ordinary authorized query.</summary>
    public static async Task<ListCalculatedPage> QueryCalculatedAsync(this IListEngine engine, ListActor actor,
        ListCalculationDefinition projection, ListQuery query, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(engine);
        ArgumentNullException.ThrowIfNull(actor);
        ArgumentNullException.ThrowIfNull(projection);
        ArgumentNullException.ThrowIfNull(query);
        if (projection.WorkspaceId == Guid.Empty || projection.ListId == Guid.Empty || projection.SchemaVersion <= 0 ||
            projection.Columns is not { Count: var columnCount } || columnCount <= 0)
            throw Validation("A calculation requires a workspace, list, positive schema version, and columns.");
        if (columnCount > MaxColumns || query.Limit is < 1 or > MaxPageSize)
            throw Limit("The calculation exceeds the column or page size limit.");

        ct.ThrowIfCancellationRequested();
        var specifications = new ListCalculationColumn[columnCount];
        for (var index = 0; index < columnCount; index++)
            specifications[index] = projection.Columns[index];

        var schema = await engine.GetListAsync(actor, projection.WorkspaceId, projection.ListId, ct);
        if (schema.WorkspaceId != projection.WorkspaceId || schema.Id != projection.ListId)
            throw Unavailable("The calculation schema is outside the requested list.");
        if (schema.SchemaVersion != projection.SchemaVersion)
            throw Conflict();

        var fields = schema.Fields.ToDictionary(field => field.Id);
        var keys = new HashSet<string>(StringComparer.Ordinal);
        var columns = new ListCalculatedColumn[columnCount];
        var expressions = new PreparedExpression[columns.Length];
        var nodeCount = 0;
        for (var index = 0; index < columns.Length; index++)
        {
            var column = specifications[index];
            if (column is null || !ValidKey(column.Key) || !keys.Add(column.Key))
                throw Validation("Calculation keys must be unique and use lowercase letters, digits, or underscores, starting with a letter.");
            var expression = Prepare(column.Expression, fields, 1, ref nodeCount);
            columns[index] = new ListCalculatedColumn(column.Key, expression.CurrencyCode);
            expressions[index] = expression;
        }
        if (nodeCount * query.Limit > MaxNodeVisitsPerPage)
            throw Limit("The calculation exceeds the page evaluation budget.");

        var page = await engine.QueryAsync(actor, projection.WorkspaceId, projection.ListId, query, ct);
        ct.ThrowIfCancellationRequested();
        if (page.SchemaVersion != schema.SchemaVersion ||
            (page.LifecycleVersion != 0 && page.LifecycleVersion != schema.LifecycleVersion))
            throw Conflict();
        if (page.Records.Count > query.Limit)
            throw Unavailable("The record query exceeded the requested page size.");

        var rows = new ListCalculatedRow[page.Records.Count];
        for (var index = 0; index < rows.Length; index++)
        {
            ct.ThrowIfCancellationRequested();
            var record = page.Records[index];
            if (record.WorkspaceId != schema.WorkspaceId || record.ListId != schema.Id)
                throw Unavailable("A query record is outside the calculation scope.");

            var cells = new ListCalculatedCell[expressions.Length];
            for (var column = 0; column < cells.Length; column++)
                cells[column] = expressions[column].Evaluate(record.Values);
            rows[index] = new ListCalculatedRow(record.Id, cells);
        }
        return new ListCalculatedPage(page, columns, rows);
    }

    private static bool ValidKey(string? key) =>
        key is { Length: > 0 and <= 64 } && key[0] is >= 'a' and <= 'z' &&
        key.All(c => c is (>= 'a' and <= 'z') or (>= '0' and <= '9') or '_');

    private static PreparedExpression Prepare(ListCalculationExpression? expression,
        IReadOnlyDictionary<Guid, ListField> fields, int depth, ref int nodeCount)
    {
        if (depth > MaxDepth || ++nodeCount > MaxNodes)
            throw Limit("The calculation exceeds the expression depth or node count limit.");

        switch (expression)
        {
            case ListCalculationExpression.Field reference:
                if (!fields.TryGetValue(reference.FieldId, out var field))
                    throw Validation("A calculation field ID is unknown.");
                if (field.Type is not (ListFieldType.Integer or ListFieldType.Decimal or ListFieldType.Money or ListFieldType.Percentage))
                    throw Validation("Calculations require integer, decimal, money, or percentage fields.");
                if (field.Type == ListFieldType.Money &&
                    (field.CurrencyCode is not { Length: 3 } code || code.Any(c => c is < 'A' or > 'Z')))
                    throw Unavailable("A calculation money field has invalid currency metadata.");
                var key = field.Id.ToString("D");
                return new PreparedExpression(field.Type == ListFieldType.Money ? field.CurrencyCode : null,
                    values => ReadField(field, values[key]));

            case ListCalculationExpression.Constant constant:
                return new PreparedExpression(null, _ => Value(constant.Value));

            case ListCalculationExpression.Binary binary:
                var left = Prepare(binary.Left, fields, depth + 1, ref nodeCount);
                var right = Prepare(binary.Right, fields, depth + 1, ref nodeCount);
                var currency = ResultCurrency(binary.Operation, left.CurrencyCode, right.CurrencyCode);
                return new PreparedExpression(currency, values => EvaluateBinary(binary.Operation, left, right, values));

            default:
                throw Validation("A calculation requires a field, constant, or binary expression.");
        }
    }

    private static string? ResultCurrency(ListCalculationOperator operation, string? left, string? right) =>
        operation switch
        {
            ListCalculationOperator.Add or ListCalculationOperator.Subtract when left == right => left,
            ListCalculationOperator.Multiply when left is null || right is null => left ?? right,
            ListCalculationOperator.Divide when right is null => left,
            ListCalculationOperator.Divide when left == right => null,
            _ => throw Validation("The calculation operator cannot be applied to these numeric types or currencies.")
        };

    private static ListCalculatedCell ReadField(ListField field, JsonNode? value)
    {
        if (value is null) return new(ListCalculationStatus.Missing);
        if (value is not JsonValue) return new(ListCalculationStatus.InvalidInput);

        try
        {
            ListValidation.ValidateValue(field, value);
            var number = ListValidation.Scalar(field, value);
            if (number is long integer) return Value(integer);
            return Value(field.Type == ListFieldType.Percentage ? (decimal)number! / 100m : (decimal)number!);
        }
        catch (ListException exception) when (exception.Failure == ListFailure.Validation)
        {
            return new(ListCalculationStatus.InvalidInput);
        }
    }

    private static ListCalculatedCell EvaluateBinary(ListCalculationOperator operation, PreparedExpression left,
        PreparedExpression right, JsonObject values)
    {
        var first = left.Evaluate(values);
        if (first.Value is not { } x) return first;
        var second = right.Evaluate(values);
        if (second.Value is not { } y) return second;

        try
        {
            return Value(operation switch
            {
                ListCalculationOperator.Add => x + y,
                ListCalculationOperator.Subtract => x - y,
                ListCalculationOperator.Multiply => x * y,
                ListCalculationOperator.Divide => x / y,
                _ => throw new InvalidOperationException("The calculation operator was not validated.")
            });
        }
        catch (DivideByZeroException)
        {
            return new(ListCalculationStatus.DivisionByZero);
        }
        catch (OverflowException)
        {
            return new(ListCalculationStatus.Overflow);
        }
    }

    private static ListCalculatedCell Value(decimal value) => new(ListCalculationStatus.Value, value);
    private static ListException Validation(string message) => new(ListFailure.Validation, message);
    private static ListException Limit(string message) => new(ListFailure.Limit, message);
    private static ListException Unavailable(string message) => new(ListFailure.Unavailable, message);
    private static ListException Conflict() => new(ListFailure.Conflict, "The list schema or archive state changed.");

    private sealed record PreparedExpression(string? CurrencyCode, Func<JsonObject, ListCalculatedCell> Evaluate);
}
