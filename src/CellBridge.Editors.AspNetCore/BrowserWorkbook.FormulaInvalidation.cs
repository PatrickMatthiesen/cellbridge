using CellBridge.Client.Excel;
using static CellBridge.Editors.AspNetCore.BrowserFormula;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const int MaxFormulaGraphEntries = 50_000;
    private const int MaxFormulaRangeChecks = 1_000_000;

    private static void InvalidateAffectedFormulaCaches(ExcelPackage workbook, WorkbookCalculator calculator,
        IReadOnlyList<FormulaCell> changedValueCells)
    {
        var formulaSheets = new Dictionary<uint, ExcelWorksheet>();
        foreach (var sheet in workbook.ListSheets())
            if (workbook.IsWorksheet(sheet.SheetId) && workbook.SheetPartMayContainFormulas(sheet.SheetId))
                formulaSheets.Add(sheet.SheetId, PlainWorksheet(workbook, sheet.SheetId));
        if (formulaSheets.Count == 0)
            return;

        var cells = new Dictionary<FormulaCell, List<FormulaCell>>();
        var ranges = new Dictionary<uint, List<(CellRange Range, FormulaCell Dependent)>>();
        var fullSheets = new HashSet<uint>();
        var affected = new Dictionary<uint, HashSet<CellAddress>>();
        var pending = new Queue<FormulaCell>();
        foreach (var cell in changedValueCells)
            Enqueue(cell);

        // Use the parser and the save's reference bindings without evaluating or tracing formulas.
        var reader = new Calculator(calculator, new(), iterationLimit: 0);
        var dependencies = new List<WorkbookRange>();
        var sheetFormulas = new List<FormulaCell>();
        var remainingEntries = MaxFormulaGraphEntries;
        foreach (var (sheetId, worksheet) in formulaSheets)
        {
            var selective = !worksheet.HasCalculatedFormulaRanges;
            sheetFormulas.Clear();
            foreach (var address in worksheet.FormulaCells())
            {
                if (--remainingEntries < 0)
                {
                    InvalidateAll();
                    return;
                }

                var formula = new FormulaCell(sheetId, address);
                sheetFormulas.Add(formula);
                if (!selective)
                    continue;

                dependencies.Clear();
                selective = reader.TryReadStaticDependencies(formula, worksheet, dependencies);
                if (!selective)
                    continue;
                if ((remainingEntries -= dependencies.Count) < 0)
                {
                    InvalidateAll();
                    return;
                }

                foreach (var dependency in dependencies)
                {
                    if (dependency.Cells.Start == dependency.Cells.End)
                    {
                        var target = new FormulaCell(dependency.Sheet, dependency.Cells.Start);
                        if (!cells.TryGetValue(target, out var dependents))
                            cells.Add(target, dependents = []);
                        dependents.Add(formula);
                    }
                    else
                    {
                        if (!ranges.TryGetValue(dependency.Sheet, out var dependents))
                            ranges.Add(dependency.Sheet, dependents = []);
                        dependents.Add((dependency.Cells, formula));
                    }
                }
            }

            if (!selective)
            {
                fullSheets.Add(sheetId);
                foreach (var formula in sheetFormulas)
                    Enqueue(formula);
            }
        }

        // A spill can grow beyond its saved range or have no recorded range at all.
        if (fullSheets.Count > 0)
        {
            foreach (var (target, dependents) in cells)
                if (fullSheets.Contains(target.Sheet))
                    foreach (var dependent in dependents)
                        Enqueue(dependent);
            foreach (var sheetId in fullSheets)
                if (ranges.TryGetValue(sheetId, out var dependents))
                    foreach (var (_, dependent) in dependents)
                        Enqueue(dependent);
        }

        var remainingRangeChecks = MaxFormulaRangeChecks;
        while (pending.TryDequeue(out var cell))
        {
            if (cells.TryGetValue(cell, out var direct))
                foreach (var dependent in direct)
                    Enqueue(dependent);
            if (!ranges.TryGetValue(cell.Sheet, out var sheetRanges))
                continue;
            if ((remainingRangeChecks -= sheetRanges.Count) < 0)
            {
                InvalidateAll();
                return;
            }
            foreach (var (range, dependent) in sheetRanges)
                if (range.Contains(cell.Address))
                    Enqueue(dependent);
        }

        foreach (var (sheetId, worksheet) in formulaSheets)
        {
            var changed = fullSheets.Contains(sheetId)
                ? worksheet.InvalidateFormulaCaches()
                : affected.TryGetValue(sheetId, out var targets) && worksheet.InvalidateFormulaCaches(targets);
            if (changed)
                workbook.MarkSheetChanged(sheetId);
        }

        void Enqueue(FormulaCell cell)
        {
            if (!affected.TryGetValue(cell.Sheet, out var addresses))
                affected.Add(cell.Sheet, addresses = []);
            if (addresses.Add(cell.Address))
                pending.Enqueue(cell);
        }

        void InvalidateAll()
        {
            foreach (var (sheetId, worksheet) in formulaSheets)
                if (worksheet.InvalidateFormulaCaches())
                    workbook.MarkSheetChanged(sheetId);
        }
    }
}

internal static partial class BrowserFormula
{
    internal sealed partial class Calculator
    {
        internal bool TryReadStaticDependencies(FormulaCell cell, ExcelWorksheet worksheet, List<WorkbookRange> dependencies)
        {
            // Shared groups and special formula metadata retain the full-sheet invalidation behavior.
            return worksheet.IsOrdinaryFormula(cell.Address, allowXmlSpace: true) &&
                ReadSupportedFormula(cell, worksheet.Value(cell.Address).RawValue) is { } formula && Collect(formula.Expression);

            bool Collect(Expression expression)
            {
                switch (expression)
                {
                    case Reference or Range or Name or StructuredReference:
                        if (FindRange(cell, expression) is not { } target)
                            return false;
                        dependencies.Add(target);
                        return true;
                    case Constant or Omitted:
                        return true;
                    case Unary unary:
                        return Collect(unary.Operand);
                    case Binary binary:
                        return Collect(binary.Left) && Collect(binary.Right);
                    case Call call when HasStaticDependencies(call.Function):
                        if (call.Function is Function.SumIf or Function.AverageIf && call.Arguments.Length == 3)
                        {
                            // Excel sizes the result range from its top-left cell using the criteria range's shape.
                            if (FindRange(cell, call.Arguments[0]) is not { } criteria ||
                                FindRange(cell, call.Arguments[2]) is not { } result ||
                                AlignResults(result, criteria.Cells) is not { } aligned)
                                return false;
                            dependencies.Add(aligned);
                            return Collect(call.Arguments[0]) && Collect(call.Arguments[1]);
                        }
                        foreach (var argument in call.Arguments)
                            if (!Collect(argument))
                                return false;
                        return true;
                    default:
                        return false;
                }
            }
        }

        private static bool HasStaticDependencies(Function function) => function is
            Function.Sum or Function.Min or Function.Max or Function.Average or Function.Count or Function.If or
            Function.Round or Function.Vlookup or Function.IfError or Function.CountIf or Function.CountIfs or
            Function.AverageIf or Function.AverageIfs or Function.SumIf or Function.SumIfs or Function.Date or
            Function.Year or Function.Month or Function.Day or Function.Concatenate or Function.Trim or Function.Xlookup or
            Function.Index or Function.Match or Function.And or Function.Or or Function.Not or Function.Floor or
            Function.Ceiling or Function.RoundUp or Function.RoundDown or Function.Abs or Function.IsError or
            Function.SumProduct or Function.TextJoin or Function.Mod or Function.Sqrt or Function.Power or Function.Log or
            Function.Log10 or Function.Int or Function.Choose;
    }
}
