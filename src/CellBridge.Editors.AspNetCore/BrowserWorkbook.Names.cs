using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private static readonly Regex R1C1Name = new(@"\AR[0-9]*C[0-9]*\z",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);

    private static readonly Regex RangeNameTokens = new("""
        "(?:[^"]|"")*"|'(?:[^']|'')*'|[\p{L}\p{M}\p{N}_.\\]+
        """,
        RegexOptions.NonBacktracking);

    internal static bool IsAddressableRangeName(string name) =>
        name.Length is > 0 and <= 255 && (char.IsLetter(name[0]) || name[0] == '_') &&
        name.All(character => char.IsLetterOrDigit(character) || character is '_' or '.') &&
        !name.Equals("R", StringComparison.OrdinalIgnoreCase) && !name.Equals("C", StringComparison.OrdinalIgnoreCase) &&
        !name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) && !name.Equals("FALSE", StringComparison.OrdinalIgnoreCase) &&
        !name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) && !name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) &&
        !name.StartsWith("_xlws.", StringComparison.OrdinalIgnoreCase) && !name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) &&
        !R1C1Name.IsMatch(name) && !ExcelPlainTable.TryRange(name, out _);

    private static void EditNamedRange(ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit)
    {
        var name = RequireRangeName(edit.Name);
        var range = RequireNamedRange(edit.Range);
        if (edit.Type is not (null or "sheet"))
            throw InputError("Choose workbook or worksheet scope for the defined name.");
        if (workbook.WorkbookPartLength > BrowserFormula.WorkbookCalculator.MaxMetadataCharacters || book.Workbook is not { } root)
            throw InputError("Open this workbook in Excel to change its defined names.");

        var containers = root.Elements<DefinedNames>().Take(2).ToArray();
        var container = containers.FirstOrDefault();
        if (containers.Length > 1 || root.Elements<AlternateContent>().Any() ||
            container is not null && (container.MCAttributes is not null || container.GetAttributes().Count != 0 ||
                container.ChildElements.Any(child => child is not DefinedName)))
            throw InputError("Open this workbook in Excel to change its defined names.");
        var definitions = container?.Elements<DefinedName>().ToArray() ?? [];
        var sheets = workbook.ListSheets();
        int? scope = edit.Type == "sheet" ? sheets.TakeWhile(entry => entry.SheetId != sheetId).Count() : null;

        if (edit.Kind == "defineName")
        {
            if (definitions.Length >= BrowserFormula.WorkbookCalculator.MaxNames)
                throw InputError("This workbook has reached the browser's defined name limit.");
            CheckCollision();

            if (container is null)
            {
                container = new DefinedNames();
                root.AddChild(container);
            }
            var definition = new DefinedName(NamedRangeReference(edit.Sheet, range)) { Name = name };
            if (scope is { } local)
                definition.LocalSheetId = (uint)local;
            container.Append(definition);
        }
        else
        {
            var updating = edit.Kind == "editName";
            var previousName = updating ? RequireRangeName(edit.PreviousName) : name;
            var previousRange = updating ? RequireNamedRange(edit.PreviousRange) : range;
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            var navigation = scope is null ? calculator.NamedRanges(sheetId) : calculator.LocalNamedRanges(sheetId);
            if (navigation?.GetValueOrDefault(previousName) != previousRange.ToString() || HasTableName(book, previousName))
                throw InputError("Choose an existing defined name with the original scope and range on this worksheet.");
            var definition = definitions.Single(item => NamesMatch(item.Name?.Value, previousName) &&
                (scope is null ? item.LocalSheetId is null :
                    TryNameScope(item.LocalSheetId?.InnerText, sheets.Count, out var index) && index == scope));
            var renamed = !NamesMatch(previousName, name);
            var retargeted = previousRange != range;
            if (updating && renamed)
            {
                CheckCollision();
                if (HasDefinitionDependency(name) || HasNamedRangeDependencies(book, name, scope is null ? null : sheet))
                    throw NamedRangeDependencyError();
            }

            if ((!updating || renamed || retargeted) &&
                (HasDefinitionDependency(previousName) ||
                    HasNamedRangeDependencies(book, previousName, scope is null ? null : sheet,
                        updating && !retargeted ? name : null)))
                throw NamedRangeDependencyError();

            if (updating)
            {
                definition.Name = name;
                if (retargeted)
                    definition.Text = NamedRangeReference(edit.Sheet, range);
            }
            else
            {
                definition.Remove();
                if (!container!.HasChildren)
                    container.Remove();
            }

            bool HasDefinitionDependency(string candidate) => definitions.Any(other => other != definition &&
                UsesRangeName(other.Text, candidate, formula: true,
                    localContext: scope is null || !TryNameScope(other.LocalSheetId?.InnerText, sheets.Count, out var index) ||
                        index == scope));
        }

        InvalidateCalculation(book, root).ForceFullCalculation = true;
        // Keep authored metadata readable within the calculator's workbook-part limit.
        if (Encoding.UTF8.GetByteCount(root.OuterXml) + 64 > BrowserFormula.WorkbookCalculator.MaxMetadataCharacters)
            throw InputError("This workbook has reached the browser's defined name metadata limit.");

        void CheckCollision()
        {
            if (definitions.Any(definition => NamesMatch(definition.Name?.Value, name) &&
                    (scope is null || !TryNameScope(definition.LocalSheetId?.InnerText, sheets.Count, out var index) || index == scope)) ||
                HasTableName(book, name))
                throw InputError("Choose a name that does not clash with a defined name or table.");
        }
    }

    private static string RequireRangeName(string? name) => name is not null && IsAddressableRangeName(name) ? name :
        throw InputError("Choose a name starting with a letter or underscore, without spaces or cell references.");

    private static CellRange RequireNamedRange(string? text) =>
        ExcelPlainTable.TryRange(text, out var range) && Grid.Contains(range.Start) && Grid.Contains(range.End) ? range :
            throw InputError("Choose a range inside the browser grid.");

    private static InvalidDataException NamedRangeDependencyError() =>
        InputError("Open this workbook in Excel to change a name used by formulas, links, or workbook objects.");

    internal static bool TryNameScope(string? value, int sheetCount, out int index) =>
        int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out index) && index < sheetCount;

    private static bool NamesMatch(string? first, string second) => string.Equals(first, second, StringComparison.OrdinalIgnoreCase);

    private static string NamedRangeReference(string sheet, CellRange range)
    {
        var reference = AbsoluteRangeAddress(range.Start);
        if (range.Start != range.End)
            reference += ":" + AbsoluteRangeAddress(range.End);
        return $"'{sheet.Replace("'", "''", StringComparison.Ordinal)}'!{reference}";
    }

    private static string AbsoluteRangeAddress(CellAddress address)
    {
        var text = address.ToString();
        var rowStart = text.Length - address.Row.ToString(CultureInfo.InvariantCulture).Length;
        return "$" + text[..rowStart] + "$" + text[rowStart..];
    }

    private static bool HasTableName(WorkbookPart book, string name)
    {
        foreach (var table in book.WorksheetParts.SelectMany(worksheet => worksheet.TableDefinitionParts))
        {
            using var reader = OpenPartReader(table, Limits.MaxPartBytes);
            if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "table" ||
                reader.NamespaceURI != ExcelPackage.S.NamespaceName)
                throw InputError("Open this workbook in Excel to add a defined name alongside its tables.");
            if (NamesMatch(reader.GetAttribute("name"), name) || NamesMatch(reader.GetAttribute("displayName"), name))
                return true;
        }
        return false;
    }

    private static bool HasNamedRangeDependencies(WorkbookPart book, string name, WorksheetPart? scope,
        string? replacement = null)
    {
        var visited = new HashSet<Uri>();
        var pending = new Stack<OpenXmlPart>();
        var rewrites = new List<(CellFormula Formula, string Text)>();
        pending.Push(book);
        while (pending.TryPop(out var part))
        {
            if (!visited.Add(part.Uri))
                continue;
            foreach (var link in part.Parts)
                pending.Push(link.OpenXmlPart);
            if (part is ConnectionsPart or QueryTablePart or VbaProjectPart || part.HyperlinkRelationships.Any(link =>
                    LinkUsesRangeName(link.Uri.OriginalString, name)))
                return true;
            if (part is SharedStringTablePart or WorkbookStylesPart ||
                !part.ContentType.EndsWith("xml", StringComparison.Ordinal) && part is not VmlDrawingPart)
                continue;
            var sheet = part as WorksheetPart;
            var formulas = sheet is not null && replacement is not null ? new Dictionary<string, int>(StringComparer.Ordinal) : null;
            using (var reader = OpenPartReader(part, Limits.MaxPartBytes))
                if (PartUsesRangeName(reader, name, scope is null || sheet is null || sheet == scope, formulas))
                    return true;
            if (formulas is { Count: > 0 } &&
                !CollectNamedRangeFormulaRewrites(book, sheet!, formulas, name, replacement!, rewrites))
                return true;
        }
        foreach (var (formula, text) in rewrites)
            formula.Text = text;
        return false;
    }

    private static bool LinkUsesRangeName(string target, string name)
    {
        var fragment = target.IndexOf('#');
        return fragment >= 0 && UsesRangeName(Uri.UnescapeDataString(target[(fragment + 1)..]), name, formula: false);
    }

    private static bool PartUsesRangeName(XmlReader reader, string name, bool localContext, Dictionary<string, int>? formulas)
    {
        var extension = -1;
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element)
            {
                if (extension >= reader.Depth)
                    extension = -1;
                if (extension < 0 && !reader.IsEmptyElement && reader.LocalName is "ext" or "AlternateContent")
                    extension = reader.Depth;

                var location = reader.LocalName switch
                {
                    "hyperlink" => reader.GetAttribute("location"),
                    "worksheetSource" => reader.GetAttribute("name"),
                    "webPublishItem" => reader.GetAttribute("sourceObject"),
                    _ => null
                };
                if (location is not null && UsesRangeName(location, name, formula: false) ||
                    reader.LocalName == "cfvo" && reader.GetAttribute("type") == "formula" &&
                    reader.GetAttribute("val") is { } value && UsesRangeName(value, name, formula: true))
                    return true;

                while (reader.MoveToNextAttribute())
                    if ((extension >= 0 || reader.LocalName is "fmlaLink" or "fmlaRange" or "macro") &&
                        UsesRangeName(reader.Value, name, formula: false))
                        return true;
                reader.MoveToElement();

                if (reader.LocalName is "f" or "formula" or "calculatedColumnFormula" or "totalsRowFormula" or "FmlaLink" or "FmlaRange" ||
                    reader.LocalName is "formula1" or "formula2" && reader.NamespaceURI == ExcelPackage.S.NamespaceName)
                {
                    var worksheetFormula = extension < 0 && reader.Depth == 4 && reader.LocalName == "f" &&
                        reader.NamespaceURI == ExcelPackage.S.NamespaceName;
                    var text = reader.ReadElementContentAsString();
                    if (UsesRangeName(text, name, formula: true, localContext: extension >= 0 || localContext))
                    {
                        if (worksheetFormula && BrowserFormula.CountRangeNameReferences(text, name) == 0)
                            continue;
                        if (!worksheetFormula || formulas is null)
                            return true;
                        formulas[text] = formulas.GetValueOrDefault(text) + 1;
                    }
                    continue;
                }
            }
            else if (extension >= 0)
            {
                if (reader.Depth <= extension)
                    extension = -1;
                else if (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA && UsesRangeName(reader.Value, name, formula: false))
                    return true;
            }
            reader.Read();
        }
        return false;
    }

    private static bool UsesRangeName(string text, string name, bool formula, bool localContext = true)
    {
        foreach (var token in RangeNameTokens.EnumerateMatches(text))
        {
            var word = text.AsSpan(token.Index, token.Length);
            var following = text.AsSpan(token.Index + token.Length).TrimStart();
            if (word[0] is '\'' or '"')
            {
                if (!formula && !following.StartsWith("!") && word[1..^1].Equals(name, StringComparison.OrdinalIgnoreCase))
                    return true;
                continue;
            }
            if (!following.StartsWith("!") && word.Equals(name, StringComparison.OrdinalIgnoreCase) &&
                (localContext || text.AsSpan(0, token.Index).TrimEnd().EndsWith("!")))
                return true;
            if (!formula || !following.StartsWith("("))
                continue;
            var function = word[(word.LastIndexOf('.') + 1)..];
            if (function.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase) || function.Equals("EVALUATE", StringComparison.OrdinalIgnoreCase))
                return true;
            if (function.Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase))
            {
                var target = following[1..].TrimStart();
                if (!target.StartsWith("\"https://", StringComparison.OrdinalIgnoreCase) &&
                    !target.StartsWith("\"http://", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        }
        return false;
    }
}
