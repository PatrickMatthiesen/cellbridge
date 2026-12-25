using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal sealed partial class Calculator
    {
        private const int MaxCycleCells = 8;
        private readonly int _iterationLimit;
        private readonly List<(FormulaCell Cell, Expression Expression)>? _formulaStack;
        private bool _checkingCycle;
        private bool _cycleInputReentered;

        private readonly record struct IterationTerm(double Scalar, double Slope = 0, Func<double, double>? Apply = null)
        {
            internal double At(double input) => Apply is null ? Scalar : Apply(input);
        }

        private CalculationValue? ResolveCycle(FormulaCell cell, int depth)
        {
            if (_checkingCycle)
            {
                _cycleInputReentered = true;
                return null;
            }
            if (_formulaStack is not { } stack)
                return null;
            var start = stack.FindIndex(frame => frame.Cell == cell);
            var count = stack.Count - start;
            if (start < 0 || count > MaxCycleCells)
                return null;

            var terms = new IterationTerm[count];
            var anchor = 0;
            var cost = 0;
            _checkingCycle = true;
            _cycleInputReentered = false;
            try
            {
                for (var index = 0; index < count; index++)
                {
                    var (member, expression) = stack[start + index];
                    var next = stack[start + (index + 1) % count].Cell;
                    if (member.Sheet != cell.Sheet ||
                        ReadIterationTerm(member, next, expression, depth + 1, ref cost) is not { Apply: not null } term ||
                        _cycleInputReentered)
                        return null;
                    terms[index] = term;
                    var first = stack[start + anchor].Cell.Address;
                    if (member.Address.Row < first.Row ||
                        member.Address.Row == first.Row && member.Address.Column < first.Column)
                        anchor = index;
                }
            }
            finally
            {
                _checkingCycle = false;
            }

            // Use the same first input cell regardless of which cell exposed the cycle.
            var slope = 1d;
            for (var offset = count - 1; offset >= 0; offset--)
                slope = UpperProduct(slope, terms[(anchor + offset) % count].Slope);
            if (!(slope < 1))
                return null;

            var values = new double[count];
            for (var iteration = 0; iteration < _iterationLimit; iteration++)
            {
                Step(depth, cost);
                var stable = true;
                var input = values[anchor];
                for (var offset = count - 1; offset >= 0; offset--)
                {
                    var index = (anchor + offset) % count;
                    input = terms[index].At(input);
                    if (!double.IsFinite(input))
                        return null;
                    stable &= values[index] == input;
                    values[index] = input;
                }
                if (stable)
                    return Number(values[0]);
            }
            return null;
        }

        private IterationTerm? ReadIterationTerm(FormulaCell member, FormulaCell next, Expression expression, int depth,
            ref int cost)
        {
            Step(depth);
            cost++;
            switch (expression)
            {
                case Constant { Value.Type: ExcelCellType.Number } number:
                    return new IterationTerm(number.Value.Number);
                case Reference reference when FindRange(member, reference) is { } target && target.Sheet == member.Sheet:
                    var referenced = new FormulaCell(target.Sheet, target.Cells.Start);
                    if (referenced == next)
                        return new IterationTerm(0, 1, static input => input);
                    // Reevaluate scalar inputs without the formula cache so prior cycle results cannot qualify.
                    return Resolve(referenced, depth + 1) is { Type: ExcelCellType.Number } scalar
                        ? new IterationTerm(scalar.Number) : null;
                case Unary unary:
                    if (ReadIterationTerm(member, next, unary.Operand, depth + 1, ref cost) is not { } operand)
                        return null;
                    if (!unary.Negate)
                        return operand;
                    return operand.Apply is null ? new IterationTerm(-operand.Scalar)
                        : new IterationTerm(0, operand.Slope, input => -operand.At(input));
                case Binary { Operator: Operator.Add or Operator.Subtract or Operator.Multiply or Operator.Divide } binary:
                    if (ReadIterationTerm(member, next, binary.Left, depth + 1, ref cost) is not { } left ||
                        ReadIterationTerm(member, next, binary.Right, depth + 1, ref cost) is not { } right)
                        return null;
                    return CombineIterationTerms(binary.Operator, left, right);
                default:
                    return null;
            }
        }

        private static IterationTerm? CombineIterationTerms(Operator operation, IterationTerm left, IterationTerm right)
        {
            var leftDepends = left.Apply is not null;
            var rightDepends = right.Apply is not null;
            if (leftDepends && rightDepends || operation == Operator.Divide && (rightDepends || right.Scalar == 0))
                return null;
            if (!leftDepends && !rightDepends)
            {
                var scalar = ApplyIterationOperator(operation, left.Scalar, right.Scalar);
                return double.IsFinite(scalar) ? new IterationTerm(scalar) : null;
            }
            var variable = leftDepends ? left : right;
            var constant = leftDepends ? right : left;
            var slope = operation switch
            {
                Operator.Multiply => UpperProduct(variable.Slope, Math.Abs(constant.Scalar)),
                Operator.Divide when variable.Slope != 0 => Math.BitIncrement(variable.Slope / Math.Abs(constant.Scalar)),
                _ => variable.Slope
            };
            return double.IsFinite(slope)
                ? new IterationTerm(0, slope, input => ApplyIterationOperator(operation, left.At(input), right.At(input)))
                : null;
        }

        private static double UpperProduct(double left, double right) =>
            left == 0 || right == 0 ? 0 : Math.BitIncrement(left * right);

        private static double ApplyIterationOperator(Operator operation, double left, double right)
        {
            // Preserve a non-finite intermediate even if a later operation could hide it.
            if (!double.IsFinite(left) || !double.IsFinite(right))
                return double.NaN;
            var result = Number(operation switch
            {
                Operator.Add => left + right,
                Operator.Subtract => left - right,
                Operator.Multiply => left * right,
                Operator.Divide => left / right,
                _ => throw new InvalidOperationException("Unknown iterative arithmetic operator.")
            });
            return result.Type == ExcelCellType.Number ? result.Number : double.NaN;
        }
    }
}
