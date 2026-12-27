namespace CellBridge.Lists;

public enum ListCalculationOperator { Add, Subtract, Multiply, Divide }

public abstract class ListCalculationExpression
{
    private ListCalculationExpression() { }

    public sealed class Field(Guid fieldId) : ListCalculationExpression
    {
        public Guid FieldId { get; } = fieldId;
    }

    public sealed class Constant(decimal value) : ListCalculationExpression
    {
        public decimal Value { get; } = value;
    }

    public sealed class Binary(ListCalculationOperator operation, ListCalculationExpression left,
        ListCalculationExpression right) : ListCalculationExpression
    {
        public ListCalculationOperator Operation { get; } = operation;
        public ListCalculationExpression Left { get; } = left;
        public ListCalculationExpression Right { get; } = right;
    }
}

public sealed record ListCalculationColumn(string Key, ListCalculationExpression Expression);

/// <summary>Caller-owned formulas bound to the workspace, list, and published schema version.</summary>
public sealed record ListCalculationDefinition(Guid WorkspaceId, Guid ListId, long SchemaVersion,
    IReadOnlyList<ListCalculationColumn> Columns);

public enum ListCalculationStatus { Missing, Value, InvalidInput, DivisionByZero, Overflow }

public readonly record struct ListCalculatedCell(ListCalculationStatus Status, decimal? Value = null);

/// <summary>A null currency code identifies a scalar number, including a fractional percentage.</summary>
public sealed record ListCalculatedColumn(string Key, string? CurrencyCode);

/// <summary>Cells follow the order of the page's calculated columns.</summary>
public sealed record ListCalculatedRow(Guid RecordId, IReadOnlyList<ListCalculatedCell> Cells);

/// <summary>Contains the original query page and one calculated row per record in the same order.</summary>
public sealed record ListCalculatedPage(RecordPage Page, IReadOnlyList<ListCalculatedColumn> Columns,
    IReadOnlyList<ListCalculatedRow> Rows);
