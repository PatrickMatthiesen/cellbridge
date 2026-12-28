# Calculated columns in Lists queries

The experimental `CellBridge.Lists` SDK can calculate values for a page of
records. A host opts in by supplying a `ListCalculationDefinition` with its
workspace ID, list ID, expected schema version, and formulas. The SDK reads the
current schema and calls the ordinary record query with the same actor. Both
reads use the engine's existing authorization.

The caller owns the formulas. The SDK returns calculated cells alongside the
original page. Calculated keys are separate from stored field IDs. Projection
lets the host display values calculated from the current record without writing
another value to update whenever an input changes.

## Define a calculation

This example applies a percentage discount to a money field. A price of
`120.00 DKK` and a discount of `25` produce `90.00 DKK`.

```csharp
using CellBridge.Lists;
using Expr = CellBridge.Lists.ListCalculationExpression;

var schema = await engine.GetListAsync(actor, workspaceId, listId, ct);
var projection = new ListCalculationDefinition(workspaceId, listId, schema.SchemaVersion,
[
    new("net_price", new Expr.Binary(ListCalculationOperator.Multiply,
        new Expr.Field(priceFieldId),
        new Expr.Binary(ListCalculationOperator.Subtract,
            new Expr.Constant(1m),
            new Expr.Field(discountFieldId))))
]);

var query = new ListQuery(Limit: 50);
var result = await engine.QueryCalculatedAsync(actor, projection, query, ct);

foreach (var row in result.Rows)
{
    var netPrice = row.Cells[0];
    if (netPrice.Status == ListCalculationStatus.Value)
        Console.WriteLine($"{row.RecordId} {netPrice.Value} {result.Columns[0].CurrencyCode}");
}
```

Column keys are unique within the definition. Use 1 to 64 characters, starting
with a lowercase ASCII letter and continuing with lowercase ASCII letters,
digits, or underscores. Keep a key stable when the same column is presented on
another page. Each result row matches the original record at the same position.
Cells follow the definition's column order.

## Numeric types and errors

Expressions consist of field IDs, decimal constants, and binary operations.
Integer fields convert exactly to decimal. Decimal fields use their stored
values. Percentage fields use fractional rates, so a stored `25` becomes
`0.25`. Constants are scalar decimal numbers. Money fields carry their declared
currency, shown in the corresponding result column. A null currency code
indicates a scalar result.

| Operator | Allowed operands | Result |
| --- | --- | --- |
| Add, subtract | Two scalars, or two money values with the same currency | Scalar or that currency |
| Multiply | Two scalars, or one scalar and one money value | Scalar or that currency |
| Divide | Scalar by scalar, money by scalar, or two money values with the same currency | Money divided by a scalar retains its currency. The other cases return a scalar. |

Operations use .NET decimal arithmetic, including its precision and rounding.
Results can have a different precision or scale from stored fields. The SDK
leaves rounding to currency minor units and percentage display to the caller.

| Cell status | Meaning |
| --- | --- |
| `Value` | `Value` contains the calculated decimal, including zero. |
| `Missing` | A referenced field is absent or null. |
| `InvalidInput` | A stored value fails its field's type or bounds validation. |
| `DivisionByZero` | A divisor evaluated to zero. |
| `Overflow` | An arithmetic result is outside the decimal range. |

Cells with an error or missing input have a null `Value`. Binary operations
evaluate left to right and propagate the first non-value status. Other cells on
the page can still return values. An unknown field, unsupported field type,
operator, or currency combination rejects the definition with
`ListFailure.Validation`.

## Paging and limits

Use the returned `result.Page.NextRecordId` as `ListQuery.AfterRecordId` to
request the next page. Keep the same query filters, sort, and projection. The
engine applies filtering, ordering, and paging before the SDK calculates any
cells. Filters and sorts use the existing stored fields. The projection computes
only from each returned record, so it has no cross-record lookups, aggregation,
or references to other calculated columns.

Each call reads the schema again. A schema version mismatch, or an archive state
change reported between the schema and page reads, returns
`ListFailure.Conflict`. Read the current schema, revalidate the formulas, and
start at the first page after such a change. Ordinary query authorization and
cursor errors propagate to the caller. Paging has the same consistency as an
ordinary record query, with no snapshot across pages. Older records on a current
page can lack newly added fields and yield `Missing`.

A projection supports up to 16 columns, 8 levels per expression (including the
root), and 128 total expression nodes. Reused subexpressions count at each
occurrence. A page may request up to 500 records within the engine's own page
limit. The SDK caps the product of total nodes and the requested page size at
32,000 before querying records. If that product is too large, request a smaller
page. Exceeding these bounds returns `ListFailure.Limit`.
