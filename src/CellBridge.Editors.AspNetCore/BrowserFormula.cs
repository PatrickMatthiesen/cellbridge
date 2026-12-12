using System.Globalization;
using System.Text;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static class BrowserFormula
{
    private const int MaxFormulaLength = 1_024;
    private const int MaxExpressions = 128;
    private const int MaxParseDepth = 32;
    private const int MaxLookupTextLength = 255;
    private const int MaxSignificantDigits = 15;
    private const int MaxNumericTextLength = 64;
    private const double MaxNumber = 9.99999999999999E+307;
    private const double MinNormal = 2.2250738585072014E-308;
    private const NumberStyles NumericText = NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint |
        NumberStyles.AllowExponent | NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite;

    private static readonly ExcelCellValue DivisionError = new(ExcelCellType.Error, "#DIV/0!");
    private static readonly ExcelCellValue NotAvailableError = new(ExcelCellType.Error, "#N/A");
    private static readonly ExcelCellValue NumberError = new(ExcelCellType.Error, "#NUM!");
    private static readonly ExcelCellValue ReferenceError = new(ExcelCellType.Error, "#REF!");
    private static readonly ExcelCellValue ValueError = new(ExcelCellType.Error, "#VALUE!");
    private static readonly ExcelCellValue Zero = ExcelCellValue.Number(0);
    // Inside a formula a lookup of a blank compares as blank and counts as numeric zero.
    private static readonly ExcelCellValue LookupEmpty = new(ExcelCellType.Blank, null);

    private enum Operator { Add, Subtract, Multiply, Divide, Power, Equal, NotEqual, Less, LessOrEqual, Greater, GreaterOrEqual }
    private enum Function { Sum, Min, Max, Average, Count, If, Round, Vlookup }
    private abstract record Expression;
    private sealed record Constant(ExcelCellValue Value) : Expression;
    private sealed record Reference(CellAddress Address) : Expression;
    private sealed record Range(CellRange Cells) : Expression;
    private sealed record Unary(bool Negate, Expression Operand) : Expression;
    private sealed record Binary(Operator Operator, Expression Left, Expression Right) : Expression;
    private sealed record Call(Function Function, Expression[] Arguments) : Expression;

    internal static bool IsSupported(string? text) => Parse(text) is not null;

    internal static string? Display(ExcelCellValue? value) => value?.Type switch
    {
        ExcelCellType.Boolean => IsTrue(value) ? "TRUE" : "FALSE",
        ExcelCellType.Number => double.Parse(value.RawValue!, CultureInfo.InvariantCulture)
            .ToString("G15", CultureInfo.InvariantCulture),
        _ => value?.RawValue
    };

    private static Expression? Parse(string? text)
    {
        if (text is not { Length: > 0 and <= MaxFormulaLength })
            return null;
        try
        {
            return new Parser(text).Parse();
        }
        catch (InvalidFormulaException)
        {
            return null;
        }
    }

    private sealed class InvalidFormulaException : Exception;

    private sealed class Parser(string text)
    {
        private int _position;
        private int _expressions;

        internal Expression Parse()
        {
            if (text[0] == '=')
                _position++;
            var result = ReadExpression(1, 0);
            return Peek() == '\0' && _position == text.Length ? result : throw new InvalidFormulaException();
        }

        private Expression ReadExpression(int minPrecedence, int depth)
        {
            if (depth > MaxParseDepth || ++_expressions > MaxExpressions)
                throw new InvalidFormulaException();
            Expression left;
            if (Peek() is '+' or '-')
            {
                var negate = text[_position++] == '-';
                left = new Unary(negate, ReadExpression(5, depth + 1));
            }
            else
            {
                left = ReadAtom(depth);
            }

            var (operation, precedence, length) = PeekOperator();
            while (precedence >= minPrecedence)
            {
                _position += length;
                var right = ReadExpression(precedence + 1, depth + 1);
                left = new Binary(operation, left, right);
                (operation, precedence, length) = PeekOperator();
            }
            return left;
        }

        private Expression ReadAtom(int depth)
        {
            if (Take('('))
            {
                var inner = ReadExpression(1, depth + 1);
                Require(')');
                return inner;
            }

            var first = Peek();
            if (char.IsAsciiDigit(first) || first == '.')
                return ReadNumber();
            if (first == '"')
                return ReadString();
            if (char.IsAsciiLetter(first))
            {
                var start = _position;
                while (_position < text.Length && char.IsAsciiLetter(text[_position]))
                    _position++;
                var name = text[start.._position].ToUpperInvariant();
                if (Take('('))
                    return ReadCall(name, depth);
                if (name is "TRUE" or "FALSE")
                    return new Constant(ExcelCellValue.Boolean(name == "TRUE"));
                _position = start;
            }
            return new Reference(ReadAddress());
        }

        private Constant ReadNumber()
        {
            var start = _position;
            ReadDigits();
            if (_position < text.Length && text[_position] == '.')
            {
                _position++;
                ReadDigits();
            }
            if (_position < text.Length && text[_position] is 'E' or 'e')
            {
                _position++;
                if (_position < text.Length && text[_position] is '+' or '-')
                    _position++;
                ReadDigits();
            }
            return TryFormulaNumber(text.AsSpan(start, _position - start), out var number)
                ? new Constant(ExcelCellValue.Number(number)) : throw new InvalidFormulaException();
        }

        private Constant ReadString()
        {
            _position++;
            var result = new StringBuilder();
            while (_position < text.Length)
            {
                var next = text[_position++];
                if (next == '"')
                {
                    if (_position == text.Length || text[_position] != '"')
                        return new Constant(ExcelCellValue.String(result.ToString()));
                    _position++;
                }
                if (char.IsControl(next))
                    break;
                result.Append(next);
            }
            throw new InvalidFormulaException();
        }

        private Call ReadCall(string name, int depth)
        {
            var function = name switch
            {
                "SUM" => Function.Sum,
                "MIN" => Function.Min,
                "MAX" => Function.Max,
                "AVERAGE" => Function.Average,
                "COUNT" => Function.Count,
                "IF" => Function.If,
                "ROUND" => Function.Round,
                "VLOOKUP" => Function.Vlookup,
                _ => throw new InvalidFormulaException()
            };
            var arguments = new List<Expression>();
            do
            {
                var index = arguments.Count;
                var allowsOmission = function switch
                {
                    Function.Round => index < 2,
                    Function.Vlookup => index is 0 or 2,
                    _ => false
                };
                var argument = allowsOmission && Peek() is ',' or ')' ? new Constant(Zero) : ReadExpression(1, depth + 1);
                var allowsRange = function switch
                {
                    Function.If or Function.Round => false,
                    Function.Vlookup => index == 1,
                    _ => true
                };
                if (allowsRange && argument is Reference reference && Take(':'))
                {
                    var first = reference.Address;
                    var last = ReadAddress();
                    argument = new Range(new CellRange(
                        new CellAddress(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column)),
                        new CellAddress(Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column))));
                }
                arguments.Add(argument);
            } while (Take(','));
            Require(')');
            var validArguments = function switch
            {
                Function.If => arguments.Count is 2 or 3,
                Function.Round => arguments.Count == 2,
                Function.Vlookup => arguments.Count == 4 && arguments[1] is Range or Reference &&
                    arguments[3] is Constant { Value: { Type: ExcelCellType.Number or ExcelCellType.Boolean, RawValue: "0" } },
                _ => true
            };
            if (!validArguments)
                throw new InvalidFormulaException();
            return new Call(function, arguments.ToArray());
        }

        private CellAddress ReadAddress()
        {
            Peek();
            ReadDollar();
            var columnStart = _position;
            var column = 0;
            while (_position < text.Length && char.IsAsciiLetter(text[_position]) && _position - columnStart < 2)
                column = column * 26 + char.ToUpperInvariant(text[_position++]) - 'A' + 1;
            ReadDollar();
            var rowStart = _position;
            ReadDigits();
            if (column == 0 || _position - rowStart is < 1 or > 3 || text[rowStart] == '0')
                throw new InvalidFormulaException();
            var row = int.Parse(text.AsSpan(rowStart, _position - rowStart), CultureInfo.InvariantCulture);
            var address = new CellAddress(row, column);
            return BrowserWorkbook.Grid.Contains(address) ? address : throw new InvalidFormulaException();
        }

        private (Operator Operator, int Precedence, int Length) PeekOperator()
        {
            var first = Peek();
            var second = _position + 1 < text.Length ? text[_position + 1] : '\0';
            return first switch
            {
                '+' => (Operator.Add, 2, 1),
                '-' => (Operator.Subtract, 2, 1),
                '*' => (Operator.Multiply, 3, 1),
                '/' => (Operator.Divide, 3, 1),
                '^' => (Operator.Power, 4, 1),
                '=' => (Operator.Equal, 1, 1),
                '<' when second == '=' => (Operator.LessOrEqual, 1, 2),
                '<' when second == '>' => (Operator.NotEqual, 1, 2),
                '<' => (Operator.Less, 1, 1),
                '>' when second == '=' => (Operator.GreaterOrEqual, 1, 2),
                '>' => (Operator.Greater, 1, 1),
                _ => default
            };
        }

        private char Peek()
        {
            while (_position < text.Length && text[_position] == ' ')
                _position++;
            return _position == text.Length ? '\0' : text[_position];
        }

        private bool Take(char expected)
        {
            if (Peek() != expected)
                return false;
            _position++;
            return true;
        }

        private void Require(char expected)
        {
            if (!Take(expected))
                throw new InvalidFormulaException();
        }

        private void ReadDollar()
        {
            if (_position < text.Length && text[_position] == '$')
                _position++;
        }

        private void ReadDigits()
        {
            while (_position < text.Length && char.IsAsciiDigit(text[_position]))
                _position++;
        }
    }

    internal sealed class CalculationBudget
    {
        private int _remaining = 2_000_000;

        internal bool Take(int units)
        {
            _remaining -= units;
            return _remaining >= 0;
        }
    }

    private sealed class CalculationLimitException : Exception;

    internal sealed class Calculator(ExcelWorksheet worksheet, CalculationBudget budget)
    {
        private const int MaxStepsPerCell = 100_000;
        private const int MaxEvaluationDepth = 128;
        private readonly Dictionary<CellAddress, (bool Supported, ExcelCellValue? Result)> _formulas = [];
        private readonly Dictionary<CellAddress, ExcelCellValue?> _scalars = [];
        private readonly HashSet<CellAddress> _active = [];
        private int _remaining;

        internal (bool Supported, ExcelCellValue? Result) Calculate(CellAddress address, string? text)
        {
            if (_formulas.TryGetValue(address, out var cached))
                return cached;
            var formula = ReadFormula(address, text);
            if (formula is null)
                return _formulas[address] = (false, null);
            _remaining = MaxStepsPerCell;
            try
            {
                Step(0, text!.Length);
                return (true, EvaluateFormula(address, formula, 0));
            }
            catch (CalculationLimitException)
            {
                // Retry a dependency at its own grid address, with a fresh per-cell allowance.
                return (true, null);
            }
        }

        private Expression? ReadFormula(CellAddress address, string? text) =>
            worksheet.IsOrdinaryFormula(address) && !worksheet.IsCalculatedCell(address) ? Parse(text) : null;

        private ExcelCellValue? EvaluateFormula(CellAddress address, Expression expression, int depth)
        {
            if (!_active.Add(address))
                return null;
            try
            {
                var result = Evaluate(expression, depth + 1);
                return (_formulas[address] = (true, result?.Type == ExcelCellType.Blank ? Zero : result)).Result;
            }
            finally
            {
                _active.Remove(address);
            }
        }

        private ExcelCellValue? Resolve(CellAddress address, int depth)
        {
                    Step(depth);
            if (_formulas.TryGetValue(address, out var formula))
                return formula.Result;
            if (_scalars.TryGetValue(address, out var scalar))
                return scalar;
            if (_active.Contains(address))
                return null;
            if (worksheet.IsCalculatedCell(address))
                return _scalars[address] = null;
            var value = worksheet.Value(address);
            if (value.Type != ExcelCellType.Formula)
                return _scalars[address] = value.Type switch
                {
                    ExcelCellType.Date => null,
                    ExcelCellType.Number => TryNumericValue(value, out var number) ? Number(number) : null,
                    _ => value
                };
            Step(depth, Math.Min(value.RawValue?.Length ?? 0, MaxFormulaLength));
            if (ReadFormula(address, value.RawValue) is { } expression)
                return EvaluateFormula(address, expression, depth);
            _formulas[address] = (false, null);
            return null;
        }

        private ExcelCellValue? Evaluate(Expression expression, int depth)
        {
            Step(depth);
            return expression switch
            {
                Constant literal => literal.Value,
                Reference reference => Resolve(reference.Address, depth + 1),
                Unary unary => EvaluateUnary(unary, depth + 1),
                Binary binary => EvaluateBinary(binary, depth + 1),
                Call { Function: Function.If } conditional => EvaluateIf(conditional.Arguments, depth + 1),
                Call { Function: Function.Round } round => EvaluateRound(round.Arguments, depth + 1),
                Call { Function: Function.Vlookup } lookup => EvaluateVlookup(lookup.Arguments, depth + 1),
                Call aggregate => EvaluateAggregate(aggregate, depth + 1),
                _ => throw new InvalidOperationException("A range requires an argument that accepts references.")
            };
        }

        private ExcelCellValue? EvaluateUnary(Unary unary, int depth)
        {
            var value = Evaluate(unary.Operand, depth);
            if (value is null || value.Type == ExcelCellType.Error)
                return value;
            if (!TryNumericValue(value, out var number))
                return ValueError;
            return Number(unary.Negate ? -number : number);
        }

        private ExcelCellValue? EvaluateBinary(Binary binary, int depth)
        {
            var left = Evaluate(binary.Left, depth);
            if (left is null)
                return null;
            var right = Evaluate(binary.Right, depth);
            if (right is null)
                return null;
            if (left.Type == ExcelCellType.Error)
                return left;
            if (right.Type == ExcelCellType.Error)
                return right;

            if (binary.Operator >= Operator.Equal)
            {
                if (left.Type == ExcelCellType.String && right.Type == ExcelCellType.String)
                    Step(depth, Math.Min(left.RawValue!.Length, right.RawValue!.Length));
                return Compare(binary.Operator, left, right);
            }
            if (!TryNumericValue(left, out var a) || !TryNumericValue(right, out var b))
                return ValueError;
            return binary.Operator switch
            {
                Operator.Add => Number(a + b),
                Operator.Subtract => Number(a - b),
                Operator.Multiply => Number(a * b),
                Operator.Divide => b == 0 ? DivisionError : Number(a / b),
                Operator.Power when a == 0 && b == 0 => NumberError,
                Operator.Power when a == 0 && b < 0 => DivisionError,
                Operator.Power => Number(Math.Pow(a, b)),
                _ => throw new InvalidOperationException("Unknown arithmetic operator.")
            };
        }

        private ExcelCellValue? EvaluateIf(Expression[] arguments, int depth)
        {
            var condition = Evaluate(arguments[0], depth);
            if (condition is null || condition.Type == ExcelCellType.Error)
                return condition;
            if (condition.Type == ExcelCellType.String || !TryNumericValue(condition, out var number))
                return ValueError;
            if (number != 0)
                return Evaluate(arguments[1], depth);
            return arguments.Length == 3 ? Evaluate(arguments[2], depth) : ExcelCellValue.Boolean(false);
        }

        private ExcelCellValue? EvaluateRound(Expression[] arguments, int depth)
        {
            var value = Evaluate(arguments[0], depth);
            if (value is null || value.Type == ExcelCellType.Error)
                return value;
            if (!TryNumericValue(value, out var number))
                return ValueError;

            var digits = Evaluate(arguments[1], depth);
            if (digits is null || digits.Type == ExcelCellType.Error)
                return digits;
            return TryNumericValue(digits, out var places) ? Round(number, Math.Truncate(places)) : ValueError;
        }

        private ExcelCellValue? EvaluateVlookup(Expression[] arguments, int depth)
        {
            var key = Evaluate(arguments[0], depth);
            if (key is null || key.Type == ExcelCellType.Error)
                return key;
            if (key.Type == ExcelCellType.Blank)
                key = Zero;
            if (key.Type == ExcelCellType.String && key.RawValue!.Length > MaxLookupTextLength)
                return ValueError;

            var index = Evaluate(arguments[2], depth);
            if (index is null || index.Type == ExcelCellType.Error)
                return index;
            if (!TryNumericValue(index, out var column))
                return ValueError;
            column = Math.Truncate(column);

            var cells = arguments[1] switch
            {
                Range range => range.Cells,
                Reference reference => new CellRange(reference.Address, reference.Address),
                _ => throw new InvalidOperationException("VLOOKUP requires a table reference.")
            };
            var usesPattern = key.Type == ExcelCellType.String && key.RawValue!.AsSpan().IndexOfAny('*', '?', '~') >= 0;
            for (var row = cells.Start.Row; row <= cells.End.Row; row++)
            {
                var candidate = Resolve(new CellAddress(row, cells.Start.Column), depth);
                if (candidate is null)
                    return null;
                if (candidate.Type != key.Type)
                    continue;

                var matches = key.Type switch
                {
                    ExcelCellType.String when usesPattern => MatchesPattern(key.RawValue!, candidate.RawValue!, depth),
                    ExcelCellType.String => MatchesText(key.RawValue!, candidate.RawValue!, depth),
                    ExcelCellType.Boolean => IsTrue(key) == IsTrue(candidate),
                    _ => key.RawValue == candidate.RawValue
                };
                if (!matches)
                    continue;

                if (column < 1)
                    return ValueError;
                if (column > cells.End.Column - cells.Start.Column + 1)
                    return ReferenceError;
                var result = Resolve(new CellAddress(row, cells.Start.Column + (int)column - 1), depth);
                return result?.Type == ExcelCellType.Blank ? LookupEmpty : result;
            }
            return NotAvailableError;
        }

        private bool MatchesText(string key, string text, int depth)
        {
            if (key.Length != text.Length)
                return false;
            Step(depth, key.Length);
            return StringComparer.OrdinalIgnoreCase.Equals(key, text);
        }

        private bool MatchesPattern(string pattern, string text, int depth)
        {
            var token = 0;
            var character = 0;
            var afterStar = -1;
            var starEnd = 0;
            while (character < text.Length)
            {
                Step(depth);
                if (token < pattern.Length)
                {
                    var next = pattern[token];
                    if (next == '*')
                    {
                        afterStar = ++token;
                        starEnd = character;
                        continue;
                    }

                    var escaped = next == '~';
                    var literal = escaped ? token + 1 : token;
                    if (literal < pattern.Length && (next == '?' ||
                        char.ToUpperInvariant(pattern[literal]) == char.ToUpperInvariant(text[character])))
                    {
                        token = literal + 1;
                        character++;
                        continue;
                    }
                }
                if (afterStar < 0)
                    return false;
                token = afterStar;
                character = ++starEnd;
            }

            while (token < pattern.Length && pattern[token] == '*')
            {
                Step(depth);
                token++;
            }
            return token == pattern.Length || token == pattern.Length - 1 && pattern[token] == '~';
        }

        private ExcelCellValue? EvaluateAggregate(Call call, int depth)
        {
            var count = 0;
            var total = 0d;
            var extreme = 0d;
            foreach (var argument in call.Arguments)
            {
                if (argument is Range range)
                {
                    var cells = range.Cells;
                    for (var row = cells.Start.Row; row <= cells.End.Row; row++)
                        for (var column = cells.Start.Column; column <= cells.End.Column; column++)
                            if (!Accumulate(Resolve(new CellAddress(row, column), depth), isReference: true, out var failure))
                                return failure;
                }
                else if (!Accumulate(Evaluate(argument, depth), argument is Reference, out var failure))
                {
                    return failure;
                }
            }
            return call.Function switch
            {
                Function.Count => ExcelCellValue.Number(count),
                Function.Sum => Number(total),
                Function.Average => count == 0 ? DivisionError : Number(total / count),
                _ => Number(extreme)
            };

            bool Accumulate(ExcelCellValue? value, bool isReference, out ExcelCellValue? failure)
            {
                failure = null;
                if (value is null)
                    return false;
                if (value.Type == ExcelCellType.Blank && !ReferenceEquals(value, LookupEmpty) ||
                    isReference && value.Type is ExcelCellType.String or ExcelCellType.Boolean)
                    return true;
                if (value.Type == ExcelCellType.Error || !TryNumericValue(value, out var number))
                {
                    if (call.Function == Function.Count)
                        return true;
                    failure = value.Type == ExcelCellType.Error ? value : ValueError;
                    return false;
                }
                if (call.Function is Function.Sum or Function.Average)
                    total += number;
                if (call.Function is Function.Min or Function.Max)
                    extreme = count == 0 ? number : call.Function == Function.Min
                        ? Math.Min(extreme, number) : Math.Max(extreme, number);
                count++;
                return true;
            }
        }

        private void Step(int depth, int units = 1)
        {
            _remaining -= units;
            if (depth > MaxEvaluationDepth || _remaining < 0 || !budget.Take(units))
                throw new CalculationLimitException();
        }
    }

    private static ExcelCellValue Round(double number, double places)
    {
        if (number == 0)
            return Zero;

        // Round the decimal digits Excel exposes so binary noise does not move a midpoint.
        var representation = Math.Abs(number).ToString("E14", CultureInfo.InvariantCulture).AsSpan();
        var exponentMarker = representation.IndexOf('E');
        var exponent = int.Parse(representation[(exponentMarker + 1)..], CultureInfo.InvariantCulture) -
            (MaxSignificantDigits - 1);

        var discard = -places - exponent;
        if (discard < 0)
            return Number(number);
        if (discard > MaxSignificantDigits)
            return Zero;

        var significand = 0UL;
        foreach (var digit in representation[..exponentMarker])
            if (digit != '.')
                significand = significand * 10 + (uint)(digit - '0');
        var divisor = 1UL;
        for (var i = 0; i < (int)discard; i++)
            divisor *= 10;

        var rounded = significand / divisor;
        if (significand % divisor * 2 >= divisor)
            rounded++;
        var roundedNumber = double.Parse(FormattableString.Invariant($"{rounded}E{-(int)places}"), CultureInfo.InvariantCulture);
        return Number(Math.CopySign(roundedNumber, number));
    }

    private static ExcelCellValue Compare(Operator operation, ExcelCellValue left, ExcelCellValue right)
    {
        if (left.Type == ExcelCellType.Blank)
            left = EmptyOf(right.Type);
        if (right.Type == ExcelCellType.Blank)
            right = EmptyOf(left.Type);

        var comparison = Rank(left.Type).CompareTo(Rank(right.Type));
        if (comparison == 0)
        {
            if (left.Type == ExcelCellType.String)
            {
                comparison = StringComparer.OrdinalIgnoreCase.Compare(left.RawValue, right.RawValue);
            }
            else
            {
                if (!TryNumericValue(left, out var a) || !TryNumericValue(right, out var b))
                    return ValueError;
                comparison = a.CompareTo(b);
            }
        }
        return ExcelCellValue.Boolean(operation switch
        {
            Operator.Equal => comparison == 0,
            Operator.NotEqual => comparison != 0,
            Operator.Less => comparison < 0,
            Operator.LessOrEqual => comparison <= 0,
            Operator.Greater => comparison > 0,
            Operator.GreaterOrEqual => comparison >= 0,
            _ => throw new InvalidOperationException("Unknown comparison operator.")
        });
    }

    private static int Rank(ExcelCellType type) => type switch
    {
        ExcelCellType.Boolean => 2,
        ExcelCellType.String => 1,
        _ => 0
    };

    private static ExcelCellValue EmptyOf(ExcelCellType type) => type switch
    {
        ExcelCellType.String => ExcelCellValue.String(""),
        ExcelCellType.Boolean => ExcelCellValue.Boolean(false),
        _ => Zero
    };

    private static bool IsTrue(ExcelCellValue value) => value.RawValue is "1" or "true";

    private static bool TryNumericValue(ExcelCellValue value, out double number)
    {
        number = 0;
        switch (value.Type)
        {
            case ExcelCellType.Blank:
                return true;
            case ExcelCellType.Boolean:
                number = IsTrue(value) ? 1 : 0;
                return true;
            case ExcelCellType.Number:
                return TryFiniteNumber(value.RawValue.AsSpan(), out number);
            case ExcelCellType.String:
                return TryNumber(value.RawValue.AsSpan(), out number);
            default:
                return false;
        }
    }

    private static bool TryNumber(ReadOnlySpan<char> text, out double number) =>
        TryFiniteNumber(text, out number) && Math.Abs(number) <= MaxNumber;

    private static bool TryFormulaNumber(ReadOnlySpan<char> text, out double number)
    {
        if (text.Length <= MaxSignificantDigits || text.Length > MaxNumericTextLength)
            return TryNumber(text, out number);

        // Excel truncates excess digits in entered literals before calculating with them.
        Span<char> literal = stackalloc char[text.Length];
        text.CopyTo(literal);
        var digits = 0;
        for (var index = 0; index < literal.Length && literal[index] is not ('E' or 'e'); index++)
        {
            var digit = literal[index];
            if (!char.IsAsciiDigit(digit) || digits == 0 && digit == '0')
                continue;
            if (++digits > MaxSignificantDigits)
                literal[index] = '0';
        }
        return TryNumber(literal, out number);
    }

    private static bool TryFiniteNumber(ReadOnlySpan<char> text, out double number)
    {
        number = 0;
        return text.Length <= MaxNumericTextLength && double.TryParse(text, NumericText, CultureInfo.InvariantCulture, out number) &&
            double.IsFinite(number);
    }

    private static ExcelCellValue Number(double number)
    {
        if (!double.IsFinite(number))
            return NumberError;
        return Math.Abs(number) < MinNormal ? Zero : ExcelCellValue.Number(number);
    }
}
