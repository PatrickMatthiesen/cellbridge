using System.Buffers;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookTables
{
    [GeneratedRegex(@"\[(?:'['\[\]#@]|[^'\[\]#@])+\]", RegexOptions.CultureInvariant)]
    private static partial Regex HeaderSelector();
    private static readonly SearchValues<char> NestedHeaderCharacters = SearchValues.Create(",.:[]#'\"{}$^&*+=-></@\\!()%?`;~");

    private sealed class HeaderRenameTable
    {
        internal HeaderRenameTable(WorksheetPart sheet, TableEntry target)
        {
            Sheet = sheet;
            Target = target;
            var table = Definition(target.Part);
            Id = table.Id!.Value;
            Names = TableNames(table);
            foreach (var column in table.TableColumns!.Elements<TableColumn>())
            {
                var name = DecodeString(column.Name!.Value!);
                if (!Headers.TryAdd(TableColumnReference(name), name))
                    throw ColumnDependencyError();
            }
        }

        internal WorksheetPart Sheet { get; }
        internal TableEntry Target { get; }
        internal uint Id { get; }
        internal Regex Names { get; }
        internal Dictionary<string, string> Headers { get; } = new(StringComparer.OrdinalIgnoreCase);
    }

    private sealed record HeaderFormula(CellAddress Address, List<HeaderFormulaColumn> Columns);

    private readonly record struct HeaderFormulaColumn(int Start, int Length, string Name, bool Nested);

    private static void RewriteHeaderReferences(WorkbookPart book, HeaderRenameTable table, SheetCells cells,
        string oldName, string newName)
    {
        var dependencies = new HeaderRenameDependencies(book);
        if (!dependencies.CanRename(table))
            throw ColumnDependencyError();

        oldName = DecodeString(oldName);
        if (!string.Equals(oldName, newName, StringComparison.OrdinalIgnoreCase) && table.Headers.ContainsKey(TableColumnReference(newName)))
            throw ColumnDependencyError();
        var newSelector = TableColumnReference(newName);
        var cellsBySheet = new Dictionary<WorksheetPart, SheetCells> { [table.Sheet] = cells };
        var rewrites = new List<(Cell Cell, string Text)>();
        long rewrittenBytes = 0;
        foreach (var (part, node) in TableDependencyNodes(book, table.Target.Part))
        {
            if (!dependencies.TryReadFormula(table, part, node, out var reference))
                throw ColumnDependencyError();
            if (reference is null || !reference.Columns.Any(column => SameName(column.Name, oldName)))
                continue;

            var sheet = (WorksheetPart)part;
            if (!cellsBySheet.TryGetValue(sheet, out var sheetCells))
                cellsBySheet.Add(sheet, sheetCells = new SheetCells(sheet));
            if (sheetCells.Find(reference.Address) is not { } cell || HasCellMetadata(cell) ||
                cell.CellFormula is not { } formula || !IsNormalTableFormula(formula) || formula.Text != node.Value)
                throw ColumnDependencyError();

            var result = new StringBuilder(formula.Text.Length);
            var copied = 0;
            foreach (var column in reference.Columns.Where(column => SameName(column.Name, oldName)))
            {
                result.Append(formula.Text, copied, column.Start - copied);
                var wrap = !column.Nested && newName.AsSpan().ContainsAny(NestedHeaderCharacters);
                if (wrap)
                    result.Append('[');
                result.Append(newSelector);
                if (wrap)
                    result.Append(']');
                copied = column.Start + column.Length;
            }

            var rewritten = result.Append(formula.Text.AsSpan(copied)).ToString();
            try
            {
                ExcelFormula.Validate(rewritten);
                var expected = reference.Columns.Select(column => SameName(column.Name, oldName) ? newName : column.Name);
                if (!ReferencedHeaders(table, rewritten).SequenceEqual(expected, StringComparer.OrdinalIgnoreCase))
                    throw ColumnDependencyError();
            }
            catch (ArgumentException)
            {
                throw ColumnDependencyError();
            }
            rewrittenBytes += rewritten.Length * sizeof(char);
            if (rewrittenBytes > BrowserWorkbook.Limits.MaxPartBytes)
                throw ColumnDependencyError();
            rewrites.Add((cell, rewritten));
        }

        foreach (var (cell, text) in rewrites)
        {
            cell.CellFormula!.Text = text;
            cell.CellValue = null;
            cell.DataType = null;
        }
    }

    private sealed class HeaderRenameDependencies(WorkbookPart book)
    {
        private readonly TableDefinitionPart[] _tables = book.WorksheetParts.SelectMany(sheet => sheet.TableDefinitionParts)
            .Distinct().ToArray();
        private readonly TableReferenceCells _formulaCells = new(book);

        internal bool CanRename(HeaderRenameTable target)
        {
            var part = target.Target.Part;
            return part.GetParentParts().Take(2).SequenceEqual([target.Sheet]) &&
                !part.HyperlinkRelationships.Any() && !part.DataPartReferenceRelationships.Any() &&
                !HasHeaderDefinitionDependencies(Definition(part), target.Names) &&
                !book.Workbook!.Descendants<DefinedName>().Any(name => IsAlias(target, name.Name?.Value)) &&
                !_tables.Any(other => other != part && Definition(other) is { } table &&
                    (table.Id?.Value == target.Id || IsAlias(target, table.Name?.Value) || IsAlias(target, table.DisplayName?.Value)));
        }

        internal bool TryReadFormula(HeaderRenameTable target, OpenXmlPart part, XElement node, out HeaderFormula? reference)
        {
            reference = null;
            if (part == target.Target.Part)
                return true;

            var usesTable = UsesTable(node, target.Names, target.Id, part == target.Sheet, target.Target.Range);
            if (!IsTableFormula(node))
                return !usesTable;
            var text = node.Value;
            var dynamicReference = text.Contains("INDIRECT", StringComparison.OrdinalIgnoreCase) ||
                text.Contains("HYPERLINK", StringComparison.OrdinalIgnoreCase) ||
                text.Contains("EVALUATE", StringComparison.OrdinalIgnoreCase);
            if (!usesTable && !dynamicReference)
                return true;
            if (node.Attributes().Any(attribute => attribute.Name.LocalName == "tableId") && usesTable)
                return false;

            var cell = node.Parent;
            var worksheetFormula = part is WorksheetPart && node.Name == S + "f" &&
                cell?.Name == S + "c" && cell.Parent?.Name == S + "row" &&
                cell.Parent.Parent?.Name == S + "sheetData" && cell.Parent.Parent.Parent?.Name == S + "worksheet";
            CellAddress? address = worksheetFormula && ExcelPlainTable.TryRange((string?)cell!.Attribute("r"), out var range) &&
                range.Start == range.End ? range.Start : null;
            var couldUseLocalSelector = part == target.Sheet && (address is null || target.Target.Range.Contains(address.Value));
            var columns = new List<HeaderFormulaColumn>();
            var explicitReferences = 0;
            foreach (Match token in ExcelFormula.StructuralReferenceToken().Matches(text))
            {
                if (token.Groups["function"] is { Success: true } call)
                {
                    var name = call.ValueSpan[(call.ValueSpan.LastIndexOf('.') + 1)..];
                    if (name.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("EVALUATE", StringComparison.OrdinalIgnoreCase))
                        return false;
                }
                if (usesTable && (token.Groups["unsupported"].Success || token.Groups["threeD"].Success))
                    return false;
                if (token.Groups["selector"] is not { Success: true } selector)
                    continue;

                var nameToken = token.Groups["table"];
                if (!nameToken.Success)
                {
                    if (couldUseLocalSelector)
                        return false;
                    if (usesTable)
                    {
                        var prefix = text[..selector.Index].TrimEnd();
                        var names = target.Names.Matches(prefix);
                        if (names.Count != 0 && names[^1].Index + names[^1].Length == prefix.Length)
                            return false;
                    }
                    continue;
                }
                if (!IsAlias(target, nameToken.Value))
                    continue;
                if (address is null || !TryReadRewritableTableFormula(node, out _) ||
                    !_formulaCells.CanRewrite((WorksheetPart)part, address.Value))
                    return false;

                explicitReferences++;
                var inner = selector.ValueSpan[1..^1].Trim(' ');
                if (inner.StartsWith("[", StringComparison.Ordinal))
                    inner = inner[1..].TrimStart(' ');
                if (inner.StartsWith("@", StringComparison.Ordinal) || inner.StartsWith("#This Row", StringComparison.OrdinalIgnoreCase))
                    return false;
                foreach (Match column in HeaderSelector().Matches(selector.Value))
                {
                    if (!target.Headers.TryGetValue(column.Value, out var header))
                        return false;
                    columns.Add(new(selector.Index + column.Index, column.Length, header, column.Length != selector.Length));
                }
            }

            if (!worksheetFormula)
                return !usesTable;
            if (!usesTable || !text.Contains('['))
                return true;
            try
            {
                var references = ExcelFormula.LocalTableReferences(text).Where(binding => IsAlias(target, binding.Name)).ToArray();
                if (references.Length != explicitReferences ||
                    !ReferencedHeaders(references).SequenceEqual(columns.Select(column => column.Name), StringComparer.OrdinalIgnoreCase))
                    return false;
                if (explicitReferences != 0)
                    ExcelFormula.Validate(text);
            }
            catch (ArgumentException)
            {
                return false;
            }
            if (columns.Count != 0)
                reference = new(address!.Value, columns);
            return true;
        }
    }

    private sealed class TableReferenceCells(WorkbookPart book)
    {
        private readonly Dictionary<WorksheetPart, CellRange[]?> _formulaSheets = [];

        internal bool CanRewrite(WorksheetPart part, CellAddress address)
        {
            if (!_formulaSheets.TryGetValue(part, out var ranges))
            {
                var sheet = WorksheetRoot(part);
                var entries = book.Workbook!.Sheets!.Elements<Sheet>().Where(entry => entry.Id?.Value is { } id &&
                    book.TryGetPartById(id, out var related) && related == part).Take(2).ToArray();
                ranges = entries is [var entry] && (entry.State is null || entry.State.Value == SheetStateValues.Visible) &&
                    !sheet.ChildElements.Any(child => child is SheetProtection or ProtectedRanges or CustomSheetViews or WorksheetExtensionList)
                    ? part.TableDefinitionParts.Select(table => ReadRange(Definition(table).Reference)).ToArray()
                    : null;
                _formulaSheets.Add(part, ranges);
            }
            return ranges is not null && !ranges.Any(range => range.Contains(address));
        }
    }

    private static IEnumerable<string> ReferencedHeaders(HeaderRenameTable table, string formula) =>
        ReferencedHeaders(ExcelFormula.LocalTableReferences(formula).Where(binding => IsAlias(table, binding.Name)));

    private static IEnumerable<string> ReferencedHeaders(IEnumerable<(string? Name, string? FirstColumn, string? LastColumn)> references)
    {
        foreach (var (_, first, last) in references)
        {
            if (first is not null)
                yield return first;
            if (last is not null)
                yield return last;
        }
    }

    private static bool IsAlias(HeaderRenameTable table, string? name) =>
        name is not null && table.Names.Match(name) is { Success: true, Index: 0 } match && match.Length == name.Length;

    private static bool SameName(string left, string right) =>
        string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
}
