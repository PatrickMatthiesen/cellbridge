using System.Globalization;
using System.Text;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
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

    private static readonly CalculationValue DivisionError = new(new ExcelCellValue(ExcelCellType.Error, "#DIV/0!"));
    private static readonly CalculationValue NotAvailableError = new(new ExcelCellValue(ExcelCellType.Error, "#N/A"));
    private static readonly CalculationValue NumberError = new(new ExcelCellValue(ExcelCellType.Error, "#NUM!"));
    private static readonly CalculationValue ReferenceError = new(new ExcelCellValue(ExcelCellType.Error, "#REF!"));
    private static readonly CalculationValue ValueError = new(new ExcelCellValue(ExcelCellType.Error, "#VALUE!"));
    private static readonly CalculationValue Zero = CalculationValue.Numeric(0);
    // Inside a formula a lookup of a blank compares as blank and counts as numeric zero.
    private static readonly ExcelCellValue LookupBlank = new(ExcelCellType.Blank, null);

    private readonly struct CalculationValue(ExcelCellValue? cellValue, double number = 0)
    {
        internal ExcelCellType Type => cellValue?.Type ?? ExcelCellType.Number;
        internal string? RawValue => cellValue?.RawValue;
        internal double Number => number;
        internal bool IsLookupBlank => ReferenceEquals(cellValue, LookupBlank);

        internal static CalculationValue Numeric(double number) => new(null, number);
        internal static CalculationValue Boolean(bool value) => new(ExcelCellValue.Boolean(value));
        internal static CalculationValue String(string value) => new(ExcelCellValue.String(value));

        internal ExcelCellValue ToCellValue() => cellValue ?? ExcelCellValue.Number(number);
        internal string? Display() => cellValue is null ? DisplayNumber(number) : BrowserFormula.Display(cellValue);
    }

    private enum Operator { Add, Subtract, Multiply, Divide, Power, Concat, Equal, NotEqual, Less, LessOrEqual, Greater, GreaterOrEqual }
    private enum Function
    {
        Sum, Min, Max, Average, Count, If, Round, Vlookup, IfError, CountIf, CountIfs, AverageIf, AverageIfs,
        SumIf, SumIfs, Date, Year, Month, Day, Concatenate, Trim, Xlookup, Index, Match, And, Or, Not
    }
    private abstract record Expression;
    private sealed record Constant(CalculationValue Value) : Expression;
    private sealed record Omitted : Expression;
    private sealed record Reference(CellAddress Address, string? Sheet = null) : Expression;
    private sealed record Range(CellRange Cells, string? Sheet) : Expression;
    private sealed record Name(string Text) : Expression;
    private sealed record StructuredReference(string? Table, TableSection Section, string? FirstColumn,
        string? LastColumn = null) : Expression;
    private sealed record Unary(bool Negate, Expression Operand) : Expression;
    private sealed record Binary(Operator Operator, Expression Left, Expression Right) : Expression;
    private sealed record Call(Function Function, Expression[] Arguments) : Expression;

    internal static string? Display(ExcelCellValue? value) => value?.Type switch
    {
        ExcelCellType.Boolean => IsTrue(value.RawValue) ? "TRUE" : "FALSE",
        ExcelCellType.Number => DisplayNumber(double.Parse(value.RawValue!, CultureInfo.InvariantCulture)),
        _ => value?.RawValue
    };

    private static string DisplayNumber(double number) => number.ToString("G15", CultureInfo.InvariantCulture);

    private sealed class InvalidFormulaException : Exception;

    internal static string? StoreTableSelectors(string text)
    {
        if (!text.Contains("[@", StringComparison.Ordinal))
            return text;
        var stored = new Parser(text, storeTableSelectors: true).ParseForStorage();
        return stored.Length <= MaxStoredFormulaLength ? stored : null;
    }

    private sealed class Parser(string text, bool storeTableSelectors = false)
    {
        private int _position;
        private int _expressions;
        private StringBuilder? _stored;
        private int _copied;
        internal int ThisRowStorageOverhead { get; private set; }

        internal string ParseForStorage()
        {
            Parse();
            return _stored?.Append(text.AsSpan(_copied)).ToString() ?? text;
        }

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
                left = new Unary(negate, ReadExpression(6, depth + 1));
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
            if (first == '\'')
                return ReadQuotedSheetReference();
            if (first == '[')
                return ReadStructuredReference(table: null);
            if (char.IsLetter(first) || first == '_')
                return ReadIdentifier(depth);
            return ReadReference(ReadAddress());
        }

        private Expression ReadIdentifier(int depth)
        {
            var start = _position++;
            while (_position < text.Length && (char.IsLetterOrDigit(text[_position]) || text[_position] is '_' or '.'))
                _position++;
            var end = _position;
            var identifier = text[start..end];
            switch (Peek())
            {
                case '(':
                    _position++;
                    return ReadCall(identifier.ToUpperInvariant(), depth);
                case '!':
                    _position++;
                    return ReadReference(ReadAddress(), identifier);
                case '[' when end == _position:
                    return ReadStructuredReference(identifier);
                case '$':
                    _position = start;
                    return ReadReference(ReadAddress());
            }

            if (string.Equals(identifier, "TRUE", StringComparison.OrdinalIgnoreCase))
                return new Constant(CalculationValue.Boolean(true));
            if (string.Equals(identifier, "FALSE", StringComparison.OrdinalIgnoreCase))
                return new Constant(CalculationValue.Boolean(false));

            if (TryAddress(identifier) is { } address)
                return BrowserWorkbook.Grid.Contains(address) ? ReadReference(address) : throw new InvalidFormulaException();
            return new Name(identifier);
        }

        private StructuredReference ReadStructuredReference(string? table)
        {
            if (table?.Length > MaxTableLabelLength)
                throw new InvalidFormulaException();
            var start = ++_position;
            if (_position < text.Length && text[_position] == '@')
            {
                _position++;
                var bracketed = Peek() == '[';
                _position = bracketed ? _position + 1 : start + 1;
                var reference = bracketed
                    ? ReadTableColumnSpan(table, TableSection.ThisRow, ReadTableColumn())
                    : new StructuredReference(table, TableSection.ThisRow, ReadTableColumn());
                if (storeTableSelectors)
                    StoreThisRow(start, bracketed);
                return reference;
            }
            if (!Take('['))
            {
                _position = start;
                return ReadTableSection() is { } section
                    ? new StructuredReference(table, section, null)
                    : new StructuredReference(table, TableSection.Data, ReadTableColumn());
            }

            var selected = ReadTableSection();
            if (selected is null)
                return ReadTableColumnSpan(table, TableSection.Data, ReadTableColumn());
            if (!Take(','))
            {
                Require(']');
                return new StructuredReference(table, selected.Value, null);
            }

            Require('[');
            if (ReadTableSection() is { } second)
            {
                selected = (selected.Value, second) switch
                {
                    (TableSection.Headers, TableSection.Data) => TableSection.HeadersAndData,
                    (TableSection.Data, TableSection.Totals) => TableSection.DataAndTotals,
                    _ => throw new InvalidFormulaException()
                };
                if (!Take(','))
                {
                    Require(']');
                    return new StructuredReference(table, selected.Value, null);
                }
                Require('[');
            }
            var selection = ReadTableColumnSpan(table, selected.Value, ReadTableColumn());
            if (selected == TableSection.ThisRow)
                ThisRowStorageOverhead += selection.LastColumn is null ? MaxThisRowStorageOverhead : MaxThisRowStorageOverhead - 2;
            return selection;
        }

        private void StoreThisRow(int at, bool bracketed)
        {
            _stored ??= new StringBuilder(text.Length);
            _stored.Append(text, _copied, at - _copied).Append("[#This Row],");
            if (!bracketed)
                _stored.Append('[');
            _stored.Append(text.AsSpan(at + 1, _position - at - 1));
            if (!bracketed)
                _stored.Append(']');
            _copied = _position;
        }

        private StructuredReference ReadTableColumnSpan(string? table, TableSection section, string first)
        {
            string? last = null;
            if (Take(':'))
            {
                Require('[');
                last = ReadTableColumn();
            }
            Require(']');
            return new StructuredReference(table, section, first, last);
        }

        private TableSection? ReadTableSection()
        {
            if (_position == text.Length || text[_position] != '#')
                return null;
            var end = text.IndexOf(']', _position + 1);
            if (end < 0)
                throw new InvalidFormulaException();
            var section = text[_position..end].ToUpperInvariant() switch
            {
                "#ALL" => TableSection.All,
                "#DATA" => TableSection.Data,
                "#HEADERS" => TableSection.Headers,
                "#TOTALS" => TableSection.Totals,
                "#THIS ROW" => TableSection.ThisRow,
                _ => throw new InvalidFormulaException()
            };
            _position = end + 1;
            return section;
        }

        private string ReadTableColumn()
        {
            var label = new StringBuilder();
            while (_position < text.Length)
            {
                var next = text[_position++];
                if (next == ']' && label.Length > 0)
                    return label.ToString();
                if (next == '\'' && _position < text.Length && text[_position] is '[' or ']' or '#' or '@' or '\'')
                    next = text[_position++];
                else if (next is '[' or ']' or '#' or '@' or '\'' || char.IsControl(next))
                    break;
                if (label.Length == MaxTableLabelLength)
                    break;
                label.Append(next);
            }
            throw new InvalidFormulaException();
        }

        private Expression ReadQuotedSheetReference()
        {
            _position++;
            var sheet = new StringBuilder();
            while (_position < text.Length)
            {
                var next = text[_position++];
                if (next == '\'')
                {
                    if (_position == text.Length || text[_position] != '\'')
                    {
                        Require('!');
                        return ReadReference(ReadAddress(), sheet.ToString());
                    }
                    _position++;
                }
                if (sheet.Length == 31 || next is '[' or ']' or ':' or '*' or '?' or '/' or '\\' || char.IsControl(next))
                    break;
                sheet.Append(next);
            }
            throw new InvalidFormulaException();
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
                ? new Constant(CalculationValue.Numeric(number)) : throw new InvalidFormulaException();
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
                        return new Constant(CalculationValue.String(result.ToString()));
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
                "XLOOKUP" or "_XLFN.XLOOKUP" => Function.Xlookup,
                "INDEX" => Function.Index,
                "MATCH" => Function.Match,
                "AND" => Function.And,
                "OR" => Function.Or,
                "NOT" => Function.Not,
                "IFERROR" => Function.IfError,
                "COUNTIF" => Function.CountIf,
                "COUNTIFS" => Function.CountIfs,
                "AVERAGEIF" => Function.AverageIf,
                "AVERAGEIFS" => Function.AverageIfs,
                "DATE" => Function.Date,
                "YEAR" => Function.Year,
                "MONTH" => Function.Month,
                "DAY" => Function.Day,
                "SUMIF" => Function.SumIf,
                "SUMIFS" => Function.SumIfs,
                "CONCATENATE" => Function.Concatenate,
                "TRIM" => Function.Trim,
                _ => throw new InvalidFormulaException()
            };
            var arguments = new List<Expression>();
            do
            {
                if (Peek() is not (',' or ')'))
                {
                    arguments.Add(ReadExpression(1, depth + 1));
                    continue;
                }

                arguments.Add(function switch
                {
                    Function.Round when arguments.Count < 2 => new Constant(Zero),
                    Function.Vlookup when arguments.Count is 0 or 2 => new Constant(Zero),
                    Function.Xlookup when arguments.Count == 0 || arguments.Count >= 3 => new Omitted(),
                    Function.Index when arguments.Count is 1 or 2 => new Omitted(),
                    _ => throw new InvalidFormulaException()
                });
            } while (Take(','));
            Require(')');
            var validArguments = function switch
            {
                Function.If => arguments.Count is 2 or 3,
                Function.Round or Function.IfError or Function.CountIf => arguments.Count == 2,
                Function.AverageIf or Function.SumIf => arguments.Count is 2 or 3,
                Function.CountIfs => arguments.Count >= 2 && arguments.Count % 2 == 0,
                Function.AverageIfs or Function.SumIfs => arguments.Count >= 3 && arguments.Count % 2 == 1,
                Function.Date => arguments.Count == 3,
                Function.Year or Function.Month or Function.Day or Function.Trim or Function.Not => arguments.Count == 1,
                Function.Vlookup => arguments.Count == 4 &&
                    arguments[3] is Constant { Value: { Type: ExcelCellType.Number, Number: 0 }
                        or { Type: ExcelCellType.Boolean, RawValue: "0" } },
                Function.Xlookup => arguments.Count is >= 3 and <= 6 &&
                    (LookupMode(arguments, 4, 0) is -1 or 0 or 1 or 2) &&
                    (LookupMode(arguments, 5, 1) is -1 or 1),
                Function.Match => arguments.Count is 2 or 3 && LookupMode(arguments, 2, 1) is -1 or 0 or 1,
                Function.Index => arguments.Count switch
                {
                    2 => arguments[1] is not Omitted && !SelectsIndexRange(arguments[1]),
                    3 => (arguments[1] is not Omitted || arguments[2] is not Omitted) &&
                        !SelectsIndexRange(arguments[1]) && !SelectsIndexRange(arguments[2]),
                    _ => false
                },
                _ => true
            };
            if (!validArguments)
                throw new InvalidFormulaException();
            return new Call(function, arguments.ToArray());
        }

        private Expression ReadReference(CellAddress first, string? sheet = null)
        {
            if (!Take(':'))
                return new Reference(first, sheet);
            return new Range(BoundingRange(first, ReadAddress()), sheet);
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
            if (column == 0 || _position - rowStart is < 1 or > 5 || text[rowStart] == '0')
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
                '+' => (Operator.Add, 3, 1),
                '-' => (Operator.Subtract, 3, 1),
                '*' => (Operator.Multiply, 4, 1),
                '/' => (Operator.Divide, 4, 1),
                '^' => (Operator.Power, 5, 1),
                '&' => (Operator.Concat, 2, 1),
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

    private readonly record struct FormulaCell(uint Sheet, CellAddress Address);

    internal sealed partial class Calculator
    {
        private const int MaxStepsPerCell = 100_000;
        private const int MaxEvaluationDepth = 128;
        private const int MaxParsedFormulas = 256;
        private readonly WorkbookCalculator _workbook;
        private readonly CalculationBudget _budget;
        private readonly Dictionary<string, Expression?> _parsed = new(StringComparer.Ordinal);
        private readonly Queue<string> _parseOrder = new();
        private readonly Dictionary<FormulaCell, (bool Supported, CalculationValue? Result)> _formulas = [];
        private readonly Dictionary<FormulaCell, CalculationValue?> _scalars = [];
        private readonly HashSet<FormulaCell> _active = [];
        private FormulaCell _currentCell;
        private uint _sheet => _currentCell.Sheet;
        private int _remaining;

        internal Calculator(WorkbookCalculator workbook, CalculationBudget budget)
        {
            _workbook = workbook;
            _budget = budget;
        }

        internal (bool Supported, ExcelCellValue? Result) Calculate(uint sheet, CellAddress address, string? text)
        {
            var cell = new FormulaCell(sheet, address);
            if (_formulas.TryGetValue(cell, out var cached))
                return (cached.Supported, cached.Result?.ToCellValue());
            var formula = ReadFormula(cell, _workbook.GetWorksheet(sheet), text);
            if (formula is null)
            {
                _formulas[cell] = (false, null);
                return (false, null);
            }
            _remaining = MaxStepsPerCell;
            try
            {
                Step(0, text!.Length);
                return (true, EvaluateFormula(cell, formula, 0)?.ToCellValue());
            }
            catch (CalculationLimitException)
            {
                // Retry a dependency at its own grid address, with a fresh per-cell allowance.
                return (true, null);
            }
        }

        // Cache syntax only. Reference validation still uses each formula's sheet and address.
        private Expression? Parse(string? text)
        {
            if (text is not { Length: > 0 and <= MaxStoredFormulaLength })
                return null;
            if (_parsed.TryGetValue(text, out var expression))
                return expression;

            try
            {
                var displayed = DisplayFormula(text);
                var parser = new Parser(displayed);
                expression = parser.Parse();
                if (displayed.Length - parser.ThisRowStorageOverhead > MaxFormulaLength)
                    expression = null;
            }
            catch (InvalidFormulaException)
            {
                expression = null;
            }

            if (_parsed.Count == MaxParsedFormulas)
                _parsed.Remove(_parseOrder.Dequeue());
            _parsed.Add(text, expression);
            _parseOrder.Enqueue(text);
            return expression;
        }

        private Expression? ReadFormula(FormulaCell cell, ExcelWorksheet worksheet, string? text) =>
            worksheet.IsOrdinaryFormula(cell.Address) && !worksheet.IsCalculatedCell(cell.Address)
                ? ReadSupportedFormula(cell, text) : null;

        private CalculationValue? EvaluateFormula(FormulaCell cell, Expression expression, int depth)
        {
            if (!_active.Add(cell))
                return null;
            var previousCell = _currentCell;
            _currentCell = cell;
            try
            {
                var result = Evaluate(expression, depth + 1);
                return (_formulas[cell] = (true, result?.Type == ExcelCellType.Blank ? Zero : result)).Result;
            }
            finally
            {
                _currentCell = previousCell;
                _active.Remove(cell);
            }
        }

        private CalculationValue? Resolve(FormulaCell cell, int depth)
        {
            Step(depth);
            if (_formulas.TryGetValue(cell, out var formula))
                return formula.Result;
            if (_scalars.TryGetValue(cell, out var scalar))
                return scalar;
            if (_active.Contains(cell))
                return null;
            var address = cell.Address;
            var worksheet = _workbook.GetWorksheet(cell.Sheet);
            if (worksheet.IsCalculatedCell(address))
                return null;
            var value = worksheet.Value(address);
            if (value.Type == ExcelCellType.Blank)
                return new CalculationValue(value);
            if (value.Type != ExcelCellType.Formula)
                return _scalars[cell] = value.Type switch
                {
                    ExcelCellType.Date => null,
                    ExcelCellType.Number => TryFiniteNumber(value.RawValue.AsSpan(), out var number) ? Number(number) : null,
                    _ => new CalculationValue(value)
                };
            Step(depth, Math.Min(value.RawValue?.Length ?? 0, MaxStoredFormulaLength));
            if (ReadFormula(cell, worksheet, value.RawValue) is { } expression)
                return EvaluateFormula(cell, expression, depth);
            _formulas[cell] = (false, null);
            return null;
        }

        private CalculationValue? Evaluate(Expression expression, int depth)
        {
            Step(depth);
            return expression switch
            {
                Constant literal => literal.Value,
                Reference or Name or StructuredReference => FindRange(_currentCell, expression) is { } target
                    ? Resolve(new FormulaCell(target.Sheet, target.Cells.Start), depth + 1) : null,
                Unary unary => EvaluateUnary(unary, depth + 1),
                Binary binary => EvaluateBinary(binary, depth + 1),
                Call { Function: Function.If } conditional => EvaluateIf(conditional.Arguments, depth + 1),
                Call { Function: Function.Round } round => EvaluateRound(round.Arguments, depth + 1),
                Call { Function: Function.Vlookup } lookup => EvaluateVlookup(lookup.Arguments, depth + 1),
                Call { Function: Function.Xlookup or Function.Match } lookup => EvaluateLookup(lookup, depth + 1),
                Call { Function: Function.Index } index => EvaluateIndex(index.Arguments, depth + 1),
                Call { Function: Function.And or Function.Or or Function.Not } logical => EvaluateLogical(logical, depth + 1),
                Call { Function: Function.IfError } recovery => EvaluateIfError(recovery.Arguments, depth + 1),
                Call { Function: Function.Date or Function.Year or Function.Month or Function.Day } date => EvaluateDate(date, depth + 1),
                Call { Function: Function.CountIf or Function.CountIfs or Function.AverageIf or Function.AverageIfs
                    or Function.SumIf or Function.SumIfs } conditional =>
                    EvaluateConditionalAggregate(conditional, depth + 1),
                Call { Function: Function.Concatenate or Function.Trim } text => EvaluateText(text, depth + 1),
                Call aggregate => EvaluateAggregate(aggregate, depth + 1),
                _ => null
            };
        }

        private CalculationValue? EvaluateUnary(Unary unary, int depth)
        {
            var result = Evaluate(unary.Operand, depth);
            if (result is not { } value || value.Type == ExcelCellType.Error)
                return result;
            if (!TryNumericValue(value, out var number))
                return ValueError;
            return Number(unary.Negate ? -number : number);
        }

        private CalculationValue? EvaluateBinary(Binary binary, int depth)
        {
            if (Evaluate(binary.Left, depth) is not { } left)
                return null;
            if (Evaluate(binary.Right, depth) is not { } right)
                return null;
            if (left.Type == ExcelCellType.Error)
                return left;
            if (right.Type == ExcelCellType.Error)
                return right;

            if (binary.Operator == Operator.Concat)
                return Concatenate(left, right, depth);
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

        private CalculationValue? EvaluateIf(Expression[] arguments, int depth)
        {
            var result = Evaluate(arguments[0], depth);
            if (result is not { } condition || condition.Type == ExcelCellType.Error)
                return result;
            if (condition.Type == ExcelCellType.String || !TryNumericValue(condition, out var number))
                return ValueError;
            if (number != 0)
                return Evaluate(arguments[1], depth);
            return arguments.Length == 3 ? Evaluate(arguments[2], depth) : CalculationValue.Boolean(false);
        }

        private CalculationValue? EvaluateRound(Expression[] arguments, int depth)
        {
            var result = Evaluate(arguments[0], depth);
            if (result is not { } value || value.Type == ExcelCellType.Error)
                return result;
            if (!TryNumericValue(value, out var number))
                return ValueError;

            result = Evaluate(arguments[1], depth);
            if (result is not { } digits || digits.Type == ExcelCellType.Error)
                return result;
            return TryNumericValue(digits, out var places) ? Round(number, Math.Truncate(places)) : ValueError;
        }

        private CalculationValue? EvaluateVlookup(Expression[] arguments, int depth)
        {
            var result = Evaluate(arguments[0], depth);
            if (result is not { } key || key.Type == ExcelCellType.Error)
                return result;
            if (key.Type == ExcelCellType.Blank)
                key = Zero;
            if (key.Type == ExcelCellType.String && key.RawValue!.Length > MaxLookupTextLength)
                return ValueError;

            result = Evaluate(arguments[2], depth);
            if (result is not { } index || index.Type == ExcelCellType.Error)
                return result;
            if (!TryNumericValue(index, out var column))
                return ValueError;
            column = Math.Truncate(column);

            if (FindRange(_sheet, arguments[1]) is not { } target)
                return null;
            var cells = target.Cells;
            var usesPattern = key.Type == ExcelCellType.String && key.RawValue!.AsSpan().IndexOfAny('*', '?', '~') >= 0;
            for (var row = cells.Start.Row; row <= cells.End.Row; row++)
            {
                if (Resolve(new FormulaCell(target.Sheet, new CellAddress(row, cells.Start.Column)), depth) is not { } candidate)
                    return null;
                if (candidate.Type != key.Type)
                    continue;

                var matches = key.Type switch
                {
                    ExcelCellType.String when usesPattern => MatchesPattern(key.RawValue!, candidate.RawValue!, depth),
                    ExcelCellType.String => MatchesText(key.RawValue!, candidate.RawValue!, depth),
                    ExcelCellType.Boolean => IsTrue(key.RawValue) == IsTrue(candidate.RawValue),
                    ExcelCellType.Number => key.Number == candidate.Number,
                    _ => key.RawValue == candidate.RawValue
                };
                if (!matches)
                    continue;

                if (column < 1)
                    return ValueError;
                if (column > cells.End.Column - cells.Start.Column + 1)
                    return ReferenceError;
                result = Resolve(new FormulaCell(target.Sheet, new CellAddress(row, cells.Start.Column + (int)column - 1)), depth);
                return result?.Type == ExcelCellType.Blank ? new CalculationValue(LookupBlank) : result;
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

        private CalculationValue? EvaluateAggregate(Call call, int depth)
        {
            var count = 0;
            var total = 0d;
            var extreme = 0d;
            foreach (var argument in call.Arguments)
            {
                if (FindRange(_sheet, argument) is { } target)
                {
                    foreach (var value in AggregateRangeValues(target, depth))
                        if (!Accumulate(value, isReference: true, out var failure))
                            return failure;
                }
                else if (!Accumulate(Evaluate(argument, depth), argument is Call { Function: Function.Index }, out var failure))
                {
                    return failure;
                }
            }
            return call.Function switch
            {
                Function.Count => CalculationValue.Numeric(count),
                Function.Sum => Number(total),
                Function.Average => count == 0 ? DivisionError : Number(total / count),
                _ => Number(extreme)
            };

            bool Accumulate(CalculationValue? result, bool isReference, out CalculationValue? failure)
            {
                failure = null;
                if (result is not { } value)
                    return false;
                if (value.Type == ExcelCellType.Blank && !value.IsLookupBlank ||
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

        private IEnumerable<CalculationValue?> AggregateRangeValues(WorkbookRange target, int depth)
        {
            var worksheet = _workbook.GetWorksheet(target.Sheet);
            var cells = target.Cells;
            if (!worksheet.IntersectsCalculatedRange(cells))
            {
                // Charge for scanning worksheet rows as well as resolving stored cells.
                Step(depth, 1 + (cells.End.Row - cells.Start.Row) / 32);
                foreach (var address in worksheet.Addresses(cells))
                    yield return Resolve(new FormulaCell(target.Sheet, address), depth);
                yield break;
            }

            // A missing cell in an array or data table can have an unavailable calculated result.
            for (var row = cells.Start.Row; row <= cells.End.Row; row++)
                for (var column = cells.Start.Column; column <= cells.End.Column; column++)
                    yield return Resolve(new FormulaCell(target.Sheet, new CellAddress(row, column)), depth);
        }

        private void Step(int depth, int units = 1)
        {
            _remaining -= units;
            if (depth > MaxEvaluationDepth || _remaining < 0 || !_budget.Take(units))
                throw new CalculationLimitException();
        }
    }

    private static CalculationValue Round(double number, double places)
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

    private static CalculationValue Compare(Operator operation, CalculationValue left, CalculationValue right)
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
        return CalculationValue.Boolean(operation switch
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

    private static CalculationValue EmptyOf(ExcelCellType type) => type switch
    {
        ExcelCellType.String => CalculationValue.String(""),
        ExcelCellType.Boolean => CalculationValue.Boolean(false),
        _ => Zero
    };

    private static bool IsTrue(string? value) => value is "1" or "true";

    private static bool TryNumericValue(CalculationValue value, out double number)
    {
        number = 0;
        switch (value.Type)
        {
            case ExcelCellType.Blank:
                return true;
            case ExcelCellType.Boolean:
                number = IsTrue(value.RawValue) ? 1 : 0;
                return true;
            case ExcelCellType.Number:
                number = value.Number;
                return true;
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

    private static CalculationValue Number(double number)
    {
        if (!double.IsFinite(number))
            return NumberError;
        return Math.Abs(number) < MinNormal ? Zero : CalculationValue.Numeric(number);
    }
}
