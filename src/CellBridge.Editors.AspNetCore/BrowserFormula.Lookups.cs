using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    // The stored form of [@X] adds 13 characters, more than the six characters of a future function prefix.
    private const int MaxThisRowStorageOverhead = 13;
    private const int MaxStoredFormulaLength = MaxFormulaLength + MaxExpressions * MaxThisRowStorageOverhead;
    private const int MaxImportedStoredFormulaLength =
        MaxImportedFormulaLength + MaxImportedExpressions * MaxThisRowStorageOverhead;

    internal static string DisplayFormula(string text) => ExcelFormula.FormatFutureFunctionCalls(text, persist: false);

    private static double? LookupMode(IReadOnlyList<Expression> arguments, int index, int defaultMode)
    {
        if (index >= arguments.Count)
            return defaultMode;
        return arguments[index] switch
        {
            Omitted => defaultMode,
            Constant { Value: { Type: ExcelCellType.Number, Number: var mode } } => mode,
            Unary { Operand: Constant { Value: { Type: ExcelCellType.Number, Number: var mode } }, Negate: var negate } =>
                negate ? -mode : mode,
            _ => null
        };
    }

    private static bool SelectsIndexRange(Expression argument) => argument switch
    {
        Constant constant => TryNumericValue(constant.Value, out var index) && Math.Truncate(index) == 0,
        Unary unary => SelectsIndexRange(unary.Operand),
        _ => false
    };

    internal sealed partial class Calculator
    {
        private bool HasScalarLookupShape(FormulaCell caller, Call call)
        {
            var arguments = call.Arguments;
            if (call.Function == Function.Index)
            {
                var cells = FindRange(caller, arguments[0])!.Value.Cells;
                return arguments.Length == 2 ? IsVector(cells) :
                    (arguments[1] is not Omitted || RowCount(cells) == 1) &&
                    (arguments[2] is not Omitted || ColumnCount(cells) == 1);
            }

            var keys = FindRange(caller, arguments[1])!.Value.Cells;
            if (!IsVector(keys))
                return false;
            if (call.Function == Function.Match)
                return true;

            var results = FindRange(caller, arguments[2])!.Value.Cells;
            return RowCount(keys) == RowCount(results) && ColumnCount(keys) == ColumnCount(results);
        }

        private CalculationValue? EvaluateLookup(Call call, int depth)
        {
            var arguments = call.Arguments;
            var isMatch = call.Function == Function.Match;
            var result = arguments[0] is Omitted ? new CalculationValue(ExcelCellValue.Blank) : Evaluate(arguments[0], depth);
            if (result is not { } key || key.Type == ExcelCellType.Error)
                return result;
            if (isMatch && key.Type == ExcelCellType.Blank)
                key = Zero;
            if (isMatch && key.Type == ExcelCellType.String && key.RawValue!.Length > MaxLookupTextLength)
                return ValueError;

            var matchMode = isMatch ? LookupMode(arguments, 2, 1) : LookupMode(arguments, 4, 0);
            var approximate = matchMode is -1 or 1;
            if (approximate && key.Type != ExcelCellType.Number || matchMode == 2 && key.Type != ExcelCellType.String)
                return null;

            var keys = FindRange(_currentCell, arguments[1])!.Value;
            var count = Math.Max(RowCount(keys.Cells), ColumnCount(keys.Cells));
            if (isMatch && approximate)
                return EvaluateApproximateMatch(keys, count, key.Number, ascending: matchMode == 1, depth);

            var usesPattern = (isMatch || matchMode == 2) && key.Type == ExcelCellType.String &&
                key.RawValue!.AsSpan().IndexOfAny('*', '?', '~') >= 0;
            var step = !isMatch && LookupMode(arguments, 5, 1) == -1 ? -1 : 1;
            var bestIndex = -1;
            var bestNumber = 0d;
            for (var index = step == 1 ? 0 : count - 1; index >= 0 && index < count; index += step)
            {
                if (ResolveVectorOffset(keys, index, depth) is not { } candidate)
                    return null;
                if (IsExactMatch(key, candidate, usesPattern, depth))
                {
                    bestIndex = index;
                    break;
                }
                if (!approximate || candidate.Type != ExcelCellType.Number)
                    continue;

                // Equal candidates keep the first position in search order.
                var closer = matchMode == -1
                    ? candidate.Number < key.Number && (bestIndex < 0 || candidate.Number > bestNumber)
                    : candidate.Number > key.Number && (bestIndex < 0 || candidate.Number < bestNumber);
                if (closer)
                {
                    bestIndex = index;
                    bestNumber = candidate.Number;
                }
            }

            if (isMatch)
                return bestIndex < 0 ? NotAvailableError : CalculationValue.Numeric(bestIndex + 1);
            if (bestIndex >= 0)
            {
                var target = FindRange(_currentCell, arguments[2])!.Value;
                result = ResolveVectorOffset(target, bestIndex, depth);
                return result?.Type == ExcelCellType.Blank ? new CalculationValue(LookupBlank) : result;
            }
            return arguments.Length >= 4 && arguments[3] is not Omitted ? Evaluate(arguments[3], depth) : NotAvailableError;
        }

        private CalculationValue? EvaluateApproximateMatch(WorkbookRange keys, int count, double key, bool ascending, int depth)
        {
            var previous = ascending ? double.NegativeInfinity : double.PositiveInfinity;
            var position = 0;
            for (var index = 0; index < count; index++)
            {
                if (ResolveVectorOffset(keys, index, depth) is not { Type: ExcelCellType.Number } candidate)
                    return null;
                var number = candidate.Number;
                // Validate the entire vector, including values after the last eligible position.
                if (ascending ? number < previous : number > previous)
                    return null;
                if (ascending ? number <= key : number >= key)
                    position = index + 1;
                previous = number;
            }
            return position == 0 ? NotAvailableError : CalculationValue.Numeric(position);
        }

        private bool IsExactMatch(CalculationValue key, CalculationValue candidate, bool usesPattern, int depth)
        {
            if (key.Type != candidate.Type)
                return false;
            return key.Type switch
            {
                ExcelCellType.Blank => true,
                ExcelCellType.String when usesPattern => MatchesPattern(key.RawValue!, candidate.RawValue!, depth),
                ExcelCellType.String => MatchesText(key.RawValue!, candidate.RawValue!, depth),
                ExcelCellType.Boolean => IsTrue(key.RawValue) == IsTrue(candidate.RawValue),
                ExcelCellType.Number => key.Number == candidate.Number,
                _ => false
            };
        }

        private CalculationValue? EvaluateIndex(Expression[] arguments, int depth)
        {
            var reference = FindRange(_currentCell, arguments[0])!.Value;
            var result = EvaluateIndexCoordinate(arguments[1], depth);
            if (result is not { } first || first.Type == ExcelCellType.Error)
                return result;
            if (!TryNumericValue(first, out var row))
                return ValueError;

            var column = 1d;
            if (arguments.Length == 3)
            {
                result = EvaluateIndexCoordinate(arguments[2], depth);
                if (result is not { } second || second.Type == ExcelCellType.Error)
                    return result;
                if (!TryNumericValue(second, out column))
                    return ValueError;
            }
            else if (RowCount(reference.Cells) == 1)
            {
                column = row;
                row = 1;
            }

            row = Math.Truncate(row);
            column = Math.Truncate(column);
            if (row < 0 || column < 0 || row > RowCount(reference.Cells) || column > ColumnCount(reference.Cells))
                return ReferenceError;
            if (row == 0 || column == 0)
                return null;
            return ResolveOffset(reference, (int)row - 1, (int)column - 1, depth);
        }

        private CalculationValue? EvaluateIndexCoordinate(Expression expression, int depth) =>
            expression is Omitted ? CalculationValue.Numeric(1) : Evaluate(expression, depth);

        private CalculationValue? EvaluateLogical(Call call, int depth)
        {
            var function = call.Function;
            if (function == Function.Not)
            {
                var result = Evaluate(call.Arguments[0], depth);
                if (result is not { } value || value.Type == ExcelCellType.Error)
                    return result;
                return value.Type == ExcelCellType.String || !TryNumericValue(value, out var number)
                    ? ValueError : CalculationValue.Boolean(number == 0);
            }

            var and = function == Function.And;
            var logical = and;
            var hasValue = false;
            foreach (var argument in call.Arguments)
            {
                if (FindRange(_currentCell, argument) is { } reference)
                {
                    foreach (var value in AggregateRangeValues(reference, depth))
                        if (!Accumulate(value, fromRange: true, out var failure))
                            return failure;
                }
                else if (!Accumulate(Evaluate(argument, depth), argument is Call { Function: Function.Index }, out var failure))
                {
                    return failure;
                }
            }
            return hasValue ? CalculationValue.Boolean(logical) : ValueError;

            bool Accumulate(CalculationValue? result, bool fromRange, out CalculationValue? failure)
            {
                failure = result;
                if (result is not { } value || value.Type == ExcelCellType.Error)
                    return false;
                if (fromRange && value.Type is ExcelCellType.Blank or ExcelCellType.String)
                    return true;
                if (value.Type == ExcelCellType.String || !TryNumericValue(value, out var number))
                {
                    failure = ValueError;
                    return false;
                }
                hasValue = true;
                logical = and ? logical && number != 0 : logical || number != 0;
                return true;
            }
        }

        private CalculationValue? ResolveVectorOffset(WorkbookRange reference, int index, int depth) =>
            RowCount(reference.Cells) == 1 ? ResolveOffset(reference, 0, index, depth) : ResolveOffset(reference, index, 0, depth);

        private CalculationValue? ResolveOffset(WorkbookRange reference, int row, int column, int depth) =>
            Resolve(new FormulaCell(reference.Sheet,
                new CellAddress(reference.Cells.Start.Row + row, reference.Cells.Start.Column + column)), depth);

        private static bool IsVector(CellRange cells) => RowCount(cells) == 1 || ColumnCount(cells) == 1;
        private static int RowCount(CellRange cells) => cells.End.Row - cells.Start.Row + 1;
        private static int ColumnCount(CellRange cells) => cells.End.Column - cells.Start.Column + 1;
    }
}
