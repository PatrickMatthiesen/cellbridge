using System.Text;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal sealed partial class Calculator
    {
        private const int MaxCellTextLength = 32_767;
        private static readonly DateTime Epoch1900 = new(1899, 12, 31);
        private static readonly DateTime Epoch1904 = new(1904, 1, 1);
        private static readonly DateTime LeapDayCutoff = new(1900, 3, 1);

        private CalculationValue? EvaluateIfError(Expression[] arguments, int depth)
        {
            var result = Evaluate(arguments[0], depth);
            return result?.Type == ExcelCellType.Error ? Evaluate(arguments[1], depth) : result;
        }

        private CalculationValue Concatenate(CalculationValue left, CalculationValue right, int depth)
        {
            var first = left.Display() ?? "";
            var second = right.Display() ?? "";
            var length = first.Length + second.Length;
            if (length > MaxCellTextLength)
                return ValueError;
            Step(depth, length);
            return CalculationValue.String(string.Concat(first, second));
        }

        private CalculationValue? EvaluateText(Call call, int depth)
        {
            var result = new StringBuilder();
            foreach (var argument in call.Arguments)
            {
                var evaluated = Evaluate(argument, depth);
                if (evaluated is not { } value || value.Type == ExcelCellType.Error)
                    return evaluated;
                var text = value.Display() ?? "";
                Step(depth, text.Length);
                if (call.Function == Function.Trim)
                {
                    var pendingSpace = false;
                    foreach (var character in text)
                    {
                        if (character == ' ')
                            pendingSpace = result.Length != 0;
                        else
                        {
                            if (pendingSpace)
                                result.Append(' ');
                            result.Append(character);
                            pendingSpace = false;
                        }
                    }
                }
                else
                {
                    if (text.Length > MaxCellTextLength - result.Length)
                        return ValueError;
                    result.Append(text);
                }
            }
            return result.Length <= MaxCellTextLength ? CalculationValue.String(result.ToString()) : ValueError;
        }

        private CalculationValue? EvaluateTextJoin(Expression[] arguments, int depth)
        {
            var evaluated = Evaluate(arguments[0], depth);
            if (evaluated is not { } separator || separator.Type == ExcelCellType.Error)
                return evaluated;

            evaluated = Evaluate(arguments[1], depth);
            if (evaluated is not { } logical || logical.Type == ExcelCellType.Error)
                return evaluated;
            if (logical.Type == ExcelCellType.String || !TryNumericValue(logical, out var number))
                return ValueError;

            var delimiter = separator.Display() ?? "";
            var ignoreEmpty = number != 0;
            var result = new StringBuilder();
            var hasItem = false;
            foreach (var argument in arguments.AsSpan(2))
            {
                if (FindRange(_currentCell, argument) is { } range)
                {
                    foreach (var value in AggregateRangeValues(range, depth, includeMissing: !ignoreEmpty))
                        if (!Append(value, out var failure))
                            return failure;
                }
                else if (!Append(Evaluate(argument, depth), out var failure))
                {
                    return failure;
                }
            }
            return CalculationValue.String(result.ToString());

            bool Append(CalculationValue? evaluated, out CalculationValue? failure)
            {
                failure = evaluated;
                if (evaluated is not { } value || value.Type == ExcelCellType.Error)
                    return false;
                var text = value.Display() ?? "";
                if (ignoreEmpty && text.Length == 0)
                    return true;

                var separatorLength = hasItem ? delimiter.Length : 0;
                if (text.Length > MaxCellTextLength - result.Length - separatorLength)
                {
                    failure = ValueError;
                    return false;
                }
                Step(depth, text.Length + separatorLength);
                if (hasItem)
                    result.Append(delimiter);
                result.Append(text);
                hasItem = true;
                return true;
            }
        }

        private CalculationValue? EvaluateDate(Call call, int depth)
        {
            var date1904 = _workbook.Date1904;
            var epoch = date1904 ? Epoch1904 : Epoch1900;
            var evaluated = Evaluate(call.Arguments[0], depth);
            if (evaluated is not { } first || first.Type == ExcelCellType.Error)
                return evaluated;
            if (!TryNumericValue(first, out var number))
                return ValueError;
            number = Math.Truncate(number);

            if (call.Function is Function.Year or Function.Month or Function.Day)
            {
                if (number < 0 || number > Serial(DateTime.MaxValue.Date))
                    return NumberError;
                if (!date1904 && number is 0 or 60)
                    return CalculationValue.Numeric(call.Function switch
                    {
                        Function.Year => 1900,
                        Function.Month => number == 0 ? 1 : 2,
                        _ => number == 0 ? 0 : 29
                    });
                var date = epoch.AddDays(!date1904 && number > 60 ? number - 1 : number);
                return CalculationValue.Numeric(call.Function switch
                {
                    Function.Year => date.Year,
                    Function.Month => date.Month,
                    _ => date.Day
                });
            }

            evaluated = Evaluate(call.Arguments[1], depth);
            if (evaluated is not { } second || second.Type == ExcelCellType.Error)
                return evaluated;
            evaluated = Evaluate(call.Arguments[2], depth);
            if (evaluated is not { } third || third.Type == ExcelCellType.Error)
                return evaluated;
            if (!TryNumericValue(second, out var month) || !TryNumericValue(third, out var day))
                return ValueError;

            if (number is < 0 or >= 10_000)
                return NumberError;
            var year = number < 1900 ? number + 1900 : number;
            var monthIndex = year * 12 + Math.Truncate(month) - 1;
            if (monthIndex is < 12 or >= 120_000)
                return NumberError;
            var start = new DateTime((int)monthIndex / 12, (int)monthIndex % 12 + 1, 1);
            // Real dates skip serial 60, but rolling dates in February 1900 can produce it.
            var result = Serial(start) + Math.Truncate(day) - 1;
            return result < 0 || result > Serial(DateTime.MaxValue.Date)
                ? NumberError : CalculationValue.Numeric(result);

            double Serial(DateTime date) => (date - epoch).Days + (!date1904 && date >= LeapDayCutoff ? 1 : 0);
        }

        private readonly record struct Criterion(Operator Operator, CalculationValue Operand, bool UsesPattern);

        private CalculationValue? EvaluateConditionalAggregate(Call call, int depth)
        {
            var arguments = call.Arguments;
            var average = call.Function is Function.AverageIf or Function.AverageIfs;
            var sumValues = call.Function is Function.SumIf or Function.SumIfs;
            var hasResultRange = average || sumValues;
            var sumBooleans = call.Function == Function.SumIfs;
            var single = call.Function is Function.AverageIf or Function.SumIf;
            var pairsStart = call.Function is Function.AverageIfs or Function.SumIfs ? 1 : 0;
            var pairs = single ? 1 : (arguments.Length - pairsStart) / 2;
            if (FindRange(_sheet, arguments[pairsStart]) is not { } firstRange)
                return null;
            var shape = firstRange.Cells;
            var rows = shape.End.Row - shape.Start.Row + 1;
            var columns = shape.End.Column - shape.Start.Column + 1;

            WorkbookRange resultRange = default;
            if (hasResultRange)
            {
                var resultArgument = single ? arguments[^1] : arguments[0];
                var range = single && arguments.Length == 2 ? firstRange : FindRange(_sheet, resultArgument);
                if (range is not { } target)
                    return null;
                if (single)
                {
                    if (AlignResults(target, shape) is not { } aligned)
                        return null;
                    resultRange = aligned;
                }
                else
                {
                    if (!SameShape(target.Cells))
                        return ValueError;
                    resultRange = target;
                }
            }

            var filters = new (WorkbookRange Range, Criterion Criterion, bool TrackCell)[pairs];
            for (var pair = 0; pair < pairs; pair++)
            {
                var index = pairsStart + pair * 2;
                if (FindRange(_sheet, arguments[index]) is not { } range)
                    return null;
                if (!SameShape(range.Cells))
                    return ValueError;
                var evaluated = Evaluate(arguments[index + 1], depth);
                if (evaluated is not { } criterion || criterion.Type == ExcelCellType.Error)
                    return evaluated;
                if (criterion.Type == ExcelCellType.String && criterion.RawValue!.Length > MaxLookupTextLength)
                    return null;
                filters[pair] = (range, ReadCriterion(criterion), true);
            }

            if (call.Function == Function.CountIf &&
                !_workbook.GetWorksheet(firstRange.Sheet).IntersectsCalculatedRange(shape))
            {
                // All missing cells match the same criteria. Count them together, then adjust for stored cells.
                var criterion = filters[0].Criterion;
                var matchesBlank = MatchesCriterion(criterion, new CalculationValue(ExcelCellValue.Blank), depth);
                var matched = matchesBlank ? rows * columns : 0;
                foreach (var value in AggregateRangeValues(firstRange, depth))
                {
                    if (value is not { } candidate)
                        return null;
                    if (matchesBlank)
                        matched--;
                    if (MatchesCriterion(criterion, candidate, depth))
                        matched++;
                }
                return Number(matched);
            }

            var ranges = new WorkbookRange[pairs + (hasResultRange ? 1 : 0)];
            var blankSteps = 0;
            var matchesAllBlanks = true;
            for (var pair = 0; pair < pairs; pair++)
            {
                var (range, criterion, _) = filters[pair];
                ranges[pair] = range;
                if (matchesAllBlanks)
                {
                    blankSteps++;
                    matchesAllBlanks = MatchesMissingAggregateCriterion(criterion);
                }
            }
            if (hasResultRange)
                ranges[^1] = resultRange;
            if (matchesAllBlanks)
                // A matched blank result contributes no numeric value, but COUNTIFS counts a matched blank offset.
                blankSteps = hasResultRange ? blankSteps + 1 : 0;

            var offsets = AggregateOffsets(ranges, rows, columns, blankSteps, depth, out var trackCell);
            var trackResultCell = true;
            if (!trackCell)
            {
                var trackedRanges = ranges.AsSpan(0, blankSteps);
                for (var pair = 0; pair < pairs; pair++)
                    filters[pair].TrackCell = !trackedRanges.Contains(filters[pair].Range);
                trackResultCell = !trackedRanges.Contains(resultRange);
            }

            var count = 0;
            var sum = 0d;
            foreach (var (row, column) in offsets)
            {
                var matches = true;
                foreach (var (range, criterion, trackFilterCell) in filters)
                {
                    if (ResolveAggregateOffset(range, row, column, depth, trackFilterCell) is not { } candidate)
                        return null;
                    if (!MatchesCriterion(criterion, candidate, depth))
                    {
                        matches = false;
                        break;
                    }
                }
                if (!matches)
                    continue;
                if (hasResultRange)
                {
                    var evaluated = ResolveAggregateOffset(resultRange, row, column, depth, trackResultCell);
                    if (evaluated is not { } value || value.Type == ExcelCellType.Error)
                        return evaluated;
                    if ((value.Type != ExcelCellType.Number && !(sumBooleans && value.Type == ExcelCellType.Boolean)) ||
                        !TryNumericValue(value, out var number))
                        continue;
                    sum += number;
                }
                count++;
            }
            if (average)
                return count == 0 ? DivisionError : Number(sum / count);
            return Number(sumValues ? sum : count);

            bool SameShape(CellRange range) => range.End.Row - range.Start.Row + 1 == rows &&
                range.End.Column - range.Start.Column + 1 == columns;
        }

        // A missing cell compares as empty text only for a non-wildcard text criterion.
        private static bool MatchesMissingAggregateCriterion(Criterion criterion) =>
            criterion.Operand.Type == ExcelCellType.String && !criterion.UsesPattern &&
            IsTrue(Compare(criterion.Operator, CalculationValue.String(""), criterion.Operand).RawValue);

        private static Criterion ReadCriterion(CalculationValue value)
        {
            if (value.Type != ExcelCellType.String)
                return new Criterion(Operator.Equal, value.Type == ExcelCellType.Blank ? Zero : value, false);

            var text = value.RawValue!;
            var (operation, prefix) = text switch
            {
                _ when text.StartsWith(">=", StringComparison.Ordinal) => (Operator.GreaterOrEqual, 2),
                _ when text.StartsWith("<=", StringComparison.Ordinal) => (Operator.LessOrEqual, 2),
                _ when text.StartsWith("<>", StringComparison.Ordinal) => (Operator.NotEqual, 2),
                _ when text.StartsWith('>') => (Operator.Greater, 1),
                _ when text.StartsWith('<') => (Operator.Less, 1),
                _ when text.StartsWith('=') => (Operator.Equal, 1),
                _ => (Operator.Equal, 0)
            };
            if (TryNumber(text.AsSpan(prefix), out var number))
                return new Criterion(operation, Number(number), false);
            var operand = text[prefix..];
            if (string.Equals(operand, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(operand, "FALSE", StringComparison.OrdinalIgnoreCase))
                return new Criterion(operation, CalculationValue.Boolean(operand.Length == 4), false);
            if (operand is "#N/A" or "#VALUE!" or "#REF!" or "#DIV/0!" or "#NAME?" or "#NUM!" or "#NULL!")
                return new Criterion(operation, new CalculationValue(new ExcelCellValue(ExcelCellType.Error, operand)), false);
            return new Criterion(operation, CalculationValue.String(operand),
                operation is Operator.Equal or Operator.NotEqual && operand.AsSpan().IndexOfAny('*', '?', '~') >= 0);
        }

        private bool MatchesCriterion(Criterion criterion, CalculationValue candidate, int depth)
        {
            var operand = criterion.Operand;
            if (candidate.Type == ExcelCellType.Blank && operand.Type == ExcelCellType.String && !criterion.UsesPattern)
                candidate = CalculationValue.String("");
            if (candidate.Type == ExcelCellType.String && operand.Type == ExcelCellType.Number &&
                criterion.Operator is Operator.Equal or Operator.NotEqual && TryNumericValue(candidate, out var number))
                candidate = Number(number);
            if (candidate.Type != operand.Type)
                return criterion.Operator == Operator.NotEqual && candidate.Type is not (ExcelCellType.Blank or ExcelCellType.Error);
            if (candidate.Type == ExcelCellType.Error)
                return criterion.Operator == Operator.Equal && candidate.RawValue == operand.RawValue;
            if (criterion.UsesPattern)
            {
                var matches = MatchesPattern(operand.RawValue!, candidate.RawValue!, depth);
                return criterion.Operator == Operator.NotEqual ? !matches : matches;
            }
            if (candidate.Type == ExcelCellType.String)
                Step(depth, Math.Min(candidate.RawValue!.Length, operand.RawValue!.Length));
            return IsTrue(Compare(criterion.Operator, candidate, operand).RawValue);
        }
    }
}
