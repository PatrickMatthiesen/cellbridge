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
    private static void RenameTable(WorkbookPart book, WorksheetPart sheet, TableEntry target, string? name)
    {
        var workbook = book.Workbook ?? throw new InvalidDataException("The workbook has no workbook data.");
        var part = target.Part;
        var table = Definition(part);
        var otherTables = book.WorksheetParts.SelectMany(worksheet => worksheet.TableDefinitionParts)
            .Where(other => other != part).Distinct().Select(Definition).ToArray();
        var definedNames = workbook.Descendants<DefinedName>().Select(defined => defined.Name?.Value).ToArray();
        if (name is null || !IsValidTableName(name) || DecodeString(name) != name ||
            SameName(name, "TRUE") || SameName(name, "FALSE") ||
            definedNames.Contains(name, StringComparer.OrdinalIgnoreCase) ||
            otherTables.Any(other => IsTableAlias(other, name)))
            throw BrowserWorkbook.InputError("Choose a unique table name without spaces or cell references.");

        if (table.DisplayName?.Value is not { } displayName || !IsValidTableName(displayName) ||
            table.Name?.Value is { } internalName && !IsValidTableName(internalName) ||
            !BrowserWorkbook.Grid.Contains(target.Range.End) ||
            !part.GetParentParts().Take(2).SequenceEqual([sheet]) ||
            part.Parts.Any() || part.ExternalRelationships.Any() || part.HyperlinkRelationships.Any() ||
            part.DataPartReferenceRelationships.Any() ||
            WorksheetRoot(sheet).ChildElements.Any(child => child is ProtectedRanges or CustomSheetViews or WorksheetExtensionList) ||
            workbook.CalculationProperties?.ReferenceMode?.Value == ReferenceModeValues.R1C1 ||
            ExcelPlainTable.Read(XElement.Parse(table.OuterXml), int.MaxValue) is null ||
            otherTables.Any(other => other.Id?.Value == table.Id!.Value || IsTableAlias(other, displayName) ||
                table.Name?.Value is { } alias && IsTableAlias(other, alias)) ||
            definedNames.Any(defined => defined is not null && IsTableAlias(table, defined)))
            throw BrowserWorkbook.InputError("Open this table in Excel to rename it safely.");

        if (displayName == name && (table.Name is null || table.Name.Value == name))
            return;

        var id = table.Id!.Value;
        var aliases = TableNames(table);
        var headers = table.TableColumns!.Elements<TableColumn>()
            .Select(column => DecodeString(column.Name!.Value!)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var formulaCells = new TableReferenceCells(book);
        var cellsBySheet = new Dictionary<WorksheetPart, SheetCells>();
        var rewrites = new List<(CellFormula Formula, string Text)>();
        long rewrittenBytes = 0;
        foreach (var dependency in TableDependencyParts(book))
        {
            if (dependency is ConnectionsPart or QueryTablePart || dependency.HyperlinkRelationships.Any(link =>
                {
                    var uri = link.Uri.OriginalString;
                    var fragment = uri.IndexOf('#');
                    return fragment >= 0 && aliases.IsMatch(Uri.UnescapeDataString(uri[(fragment + 1)..]));
                }))
                throw ColumnDependencyError();
            if (dependency is SharedStringTablePart or WorkbookStylesPart ||
                !dependency.ContentType.EndsWith("xml", StringComparison.Ordinal) && dependency is not VmlDrawingPart)
                continue;

            XDocument document;
            using (var reader = BrowserWorkbook.OpenPartReader(dependency, BrowserWorkbook.Limits.MaxPartBytes))
                document = XDocument.Load(reader);
            foreach (var node in document.Descendants())
            {
                if (HasUnsupportedTableNameDependency(node, aliases, id))
                    throw ColumnDependencyError();
                if (!IsTableFormula(node))
                    continue;
                var text = node.Value;
                if (!aliases.IsMatch(text) && !text.Contains("INDIRECT", StringComparison.OrdinalIgnoreCase) &&
                    !text.Contains("HYPERLINK", StringComparison.OrdinalIgnoreCase) &&
                    !text.Contains("EVALUATE", StringComparison.OrdinalIgnoreCase))
                    continue;
                var rewritten = RewriteTableName(text, table, aliases, headers, name);
                if (rewritten is null)
                    continue;
                if (dependency is not WorksheetPart worksheet || !TryReadRewritableTableFormula(node, out var address) ||
                    !formulaCells.CanRewrite(worksheet, address))
                    throw ColumnDependencyError();
                if (!cellsBySheet.TryGetValue(worksheet, out var cells))
                    cellsBySheet.Add(worksheet, cells = new SheetCells(worksheet));
                if (cells.Find(address) is not { } cell || HasCellMetadata(cell) ||
                    cell.CellFormula is not { } formula || !IsNormalTableFormula(formula) || formula.Text != text)
                    throw ColumnDependencyError();

                rewrittenBytes += rewritten.Length * sizeof(char);
                if (rewrittenBytes > BrowserWorkbook.Limits.MaxPartBytes)
                    throw ColumnDependencyError();
                rewrites.Add((formula, rewritten));
            }
        }

        foreach (var (formula, text) in rewrites)
            formula.Text = text;
        table.Name = name;
        table.DisplayName = name;
        BrowserWorkbook.InvalidateCalculation(book, workbook);
    }

    private static bool IsTableAlias(Table table, string name) =>
        string.Equals(table.Name?.Value, name, StringComparison.OrdinalIgnoreCase) ||
        string.Equals(table.DisplayName?.Value, name, StringComparison.OrdinalIgnoreCase);

    private static bool HasUnsupportedTableNameDependency(XElement node, Regex aliases, uint id)
    {
        if (IdentifiesTableId(node, id) || UsesTableNameLocation(node, aliases) ||
            node.Attributes().Any(attribute => attribute.Name.LocalName is
                ("sourceObject" or "refersTo" or "fmlaLink" or "fmlaRange" or "macro") && aliases.IsMatch(attribute.Value)) ||
            node.Name.LocalName == "cfvo" && (string?)node.Attribute("type") == "formula" &&
            aliases.IsMatch((string?)node.Attribute("val") ?? "") ||
            node.Name.LocalName is ("FmlaLink" or "FmlaRange") && aliases.IsMatch(node.Value))
            return true;
        return node.Name.LocalName is ("ext" or "AlternateContent") &&
            (node.DescendantNodes().OfType<XText>().Any(text => aliases.IsMatch(text.Value)) ||
                node.DescendantsAndSelf().Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && aliases.IsMatch(attribute.Value)));
    }

    private static string? RewriteTableName(string text, Table table, Regex aliases,
        HashSet<string> headers, string name)
    {
        StringBuilder? result = null;
        var copied = 0;
        var scanned = 0;
        var references = 0;
        var complex = false;
        foreach (Match token in ExcelFormula.StructuralReferenceToken().Matches(text))
        {
            if (aliases.IsMatch(text.AsSpan(scanned, token.Index - scanned)))
                throw ColumnDependencyError();
            scanned = token.Index + token.Length;
            if (token.Groups["function"] is { Success: true } call)
            {
                var function = call.ValueSpan[(call.ValueSpan.LastIndexOf('.') + 1)..].TrimEnd();
                if (function.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase) ||
                    function.Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase) ||
                    function.Equals("EVALUATE", StringComparison.OrdinalIgnoreCase))
                    throw ColumnDependencyError();
            }
            complex |= token.Groups["unsupported"].Success || token.Groups["threeD"].Success;
            if (token.Groups["table"] is not { Success: true } alias || !IsTableAlias(table, alias.Value))
                continue;

            references++;
            result ??= new StringBuilder(text.Length);
            result.Append(text, copied, alias.Index - copied).Append(name);
            copied = alias.Index + alias.Length;
        }
        if (aliases.IsMatch(text.AsSpan(scanned)))
            throw ColumnDependencyError();
        if (result is null)
            return null;
        if (complex)
            throw ColumnDependencyError();

        var rewritten = result.Append(text.AsSpan(copied)).ToString();
        try
        {
            ExcelFormula.Validate(rewritten);
            var bindings = ExcelFormula.LocalTableReferences(text)
                .Where(reference => reference.Name is { } alias && IsTableAlias(table, alias)).ToArray();
            if (bindings.Length != references || ReferencedHeaders(bindings).Any(header => !headers.Contains(header)))
                throw ColumnDependencyError();
        }
        catch (ArgumentException)
        {
            throw ColumnDependencyError();
        }
        return rewritten;
    }

    private static bool TryReadRewritableTableFormula(XElement node, out CellAddress address)
    {
        address = default;
        if (node.Name != S + "f" || node.Parent is not { } cell || cell.Name != S + "c" ||
            cell.Parent?.Name != S + "row" || cell.Parent.Parent?.Name != S + "sheetData" ||
            cell.Parent.Parent.Parent?.Name != S + "worksheet" ||
            !ExcelPlainTable.TryRange((string?)cell.Attribute("r"), out var range) || range.Start != range.End ||
            (string?)node.Attribute("t") is not (null or "normal") || !ExcelPlainTable.HasOnlyAttributes(node, "t") ||
            node.HasElements || !ExcelPlainTable.HasOnlyAttributes(cell, "r", "s", "t") ||
            cell.Elements().Any(child => child.Name != S + "f" && child.Name != S + "v") ||
            cell.Elements(S + "f").Count() != 1 || cell.Elements(S + "v").Count() > 1)
            return false;
        address = range.Start;
        return true;
    }
}
