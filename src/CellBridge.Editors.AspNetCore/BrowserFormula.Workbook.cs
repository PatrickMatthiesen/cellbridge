using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal readonly record struct WorkbookRange(uint Sheet, CellRange Cells);

    private const int MaxTableLabelLength = 255;

    [Flags]
    internal enum TableSection
    {
        Data = 1, Headers = 2, Totals = 4, ThisRow = 8,
        HeadersAndData = Headers | Data, DataAndTotals = Data | Totals, All = Headers | Data | Totals
    }

    private static CellRange BoundingRange(CellAddress first, CellAddress last) =>
        new(new CellAddress(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column)),
            new CellAddress(Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column)));

    internal sealed class WorkbookCalculator
    {
        private const int MaxRestrictedRanges = 512;
        internal const int MaxNames = 512;
        private const int MaxTables = 128;
        internal const int MaxMetadataCharacters = 256 * 1024;
        private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly XNamespace S = ExcelPackage.S;
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private readonly ExcelPackage _workbook;
        private readonly Calculator _calculator;
        private readonly Lazy<Bindings> _bindings;
        private readonly Dictionary<string, uint> _visible;
        private readonly Dictionary<uint, ExcelWorksheet> _worksheets = [];
        private Dictionary<uint, HashSet<CellAddress>>? _invalidPreviewFormulas;

        internal WorkbookCalculator(ExcelPackage workbook, CalculationBudget budget)
        {
            _workbook = workbook;
            _calculator = new Calculator(this, budget, ReadIterationLimit(workbook.WorkbookRoot));
            VisibleWorksheets = workbook.VisibleWorksheets(BrowserWorkbook.MaxSheets);
            _visible = VisibleWorksheets.ToDictionary(
                sheet => sheet.Name, sheet => sheet.SheetId, StringComparer.OrdinalIgnoreCase);
            _bindings = new(ReadBindings);
        }

        internal bool Date1904 => _workbook.Date1904;
        internal IReadOnlyList<ExcelSheet> VisibleWorksheets { get; }
        internal bool HasInvalidPreviewFormulas => _invalidPreviewFormulas is not null;

        internal void TrackCalculations(CalculationSnapshot? seed)
        {
            // Saving can rewrite the workbook part across the bounded metadata reader's size threshold.
            if (_workbook.WorkbookPartLength <= MaxMetadataCharacters)
                _calculator.TrackCalculations(seed);
        }

        internal CalculationSnapshot? Snapshot() => _calculator.Snapshot();

        private static int ReadIterationLimit(XElement root)
        {
            var settings = root.Elements(S + "calcPr").Take(2).ToArray();
            if (settings is not [var calculation] || calculation.HasElements || !string.IsNullOrWhiteSpace(calculation.Value) ||
                (string?)calculation.Attribute("iterate") is not ("1" or "true") ||
                (string?)calculation.Attribute("calcMode") is not (null or "auto") ||
                (string?)calculation.Attribute("refMode") is not (null or "A1") ||
                (string?)calculation.Attribute("fullPrecision") is not (null or "1" or "true"))
                return 0;
            // Exact stability also satisfies any valid positive iterateDelta.
            if (calculation.Attribute("iterateDelta") is { } delta &&
                (!double.TryParse(delta.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var threshold) ||
                    !double.IsFinite(threshold) || threshold <= 0))
                return 0;
            var count = 100u;
            if (calculation.Attribute("iterateCount") is { } steps &&
                (!uint.TryParse(steps.Value, NumberStyles.None, CultureInfo.InvariantCulture, out count) || count == 0))
                return 0;
            return (int)Math.Min(count, 100u);
        }

        internal uint? FindSheet(string name) => _visible.TryGetValue(name, out var sheet) ? sheet : null;

        internal (bool Supported, ExcelCellValue? Result) Calculate(uint sheet, CellAddress address, string? text)
        {
            var (supported, result, _, _) = _calculator.Calculate(sheet, address, text, out _);
            return (supported, result?.ToCellValue());
        }

        internal (bool Supported, string? Value, ExcelCellType? ResultType, bool FixedImportedResult, bool CanAuthor)
            CalculateForDisplay(uint sheet, CellAddress address, string? text, out bool canRetry)
        {
            var (supported, result, fixedImportedResult, canAuthor) = _calculator.Calculate(sheet, address, text, out canRetry);
            return (supported, result?.Display(), result?.Type, fixedImportedResult, canAuthor);
        }

        internal (string? Value, ExcelCellType Type)? RetryForDisplay(uint sheet, CellAddress address, string text) =>
            _calculator.Retry(sheet, address, text) is { } result ? (result.Display(), result.Type) : null;

        internal bool CanAuthor(uint sheet, CellAddress address, string? text) => _calculator.CanAuthor(sheet, address, text);

        internal void IsolateInvalidPreviewFormula(uint sheet, CellAddress address)
        {
            var formulas = _invalidPreviewFormulas ??= [];
            if (!formulas.TryGetValue(sheet, out var addresses))
                formulas.Add(sheet, addresses = []);
            addresses.Add(address);
        }

        internal IReadOnlySet<CellAddress>? InvalidPreviewFormulas(uint sheet) => _invalidPreviewFormulas?.GetValueOrDefault(sheet);

        internal ExcelWorksheet GetWorksheet(uint sheet)
        {
            if (_worksheets.TryGetValue(sheet, out var worksheet))
                return worksheet;
            worksheet = _workbook.Sheet(sheet);
            worksheet.ValidatePlainEditing(BrowserWorkbook.Grid.End.Column, MaxRestrictedRanges);
            _worksheets.Add(sheet, worksheet);
            return worksheet;
        }

        internal WorkbookRange? FindName(uint sheet, string name)
        {
            var names = _bindings.Value.Names;
            if (names.TryGetValue(sheet, out var local) && local.TryGetValue(name, out var target))
                return target;
            return names.GetValueOrDefault(0u)?.GetValueOrDefault(name);
        }

        internal IReadOnlyDictionary<string, string>? NamedRanges(uint sheetId) =>
            _workbook.WorkbookRoot.Element(S + "definedNames")?.HasElements == true
                ? _bindings.Value.NavigationNames.GetValueOrDefault(sheetId) : null;

        internal IReadOnlyDictionary<string, string>? LocalNamedRanges(uint sheetId) =>
            _workbook.WorkbookRoot.Element(S + "definedNames")?.HasElements == true
                ? _bindings.Value.LocalNavigationNames.GetValueOrDefault(sheetId) : null;

        internal WorkbookRange? FindStructuredRange(uint sheet, CellAddress address, string? name, TableSection section,
            string? firstColumn, string? lastColumn)
        {
            var bindings = _bindings.Value;
            if (name is null)
            {
                if (!bindings.TablesBySheet.TryGetValue(sheet, out var local))
                    return null;
                foreach (var candidate in local)
                {
                    if (!candidate.Cells.Contains(address))
                        continue;
                    if (name is not null)
                        return null;
                    name = candidate.Name;
                }
            }

            if (name is null || bindings.Tables.GetValueOrDefault(name) is not { Columns: { } columns } table)
                return null;
            var first = table.Cells.Start.Column;
            var last = table.Cells.End.Column;
            if (firstColumn is not null)
            {
                if (!columns.TryGetValue(firstColumn, out first) || !columns.TryGetValue(lastColumn ?? firstColumn, out last) ||
                    first > last)
                    return null;
            }

            var top = table.Cells.Start.Row;
            var bottom = table.Cells.End.Row;
            var firstData = top + table.Headers;
            var lastData = bottom - table.Totals;
            var (firstRow, lastRow) = section switch
            {
                TableSection.All => (top, bottom),
                TableSection.Headers when table.Headers > 0 => (top, firstData - 1),
                TableSection.Totals when table.Totals > 0 => (lastData + 1, bottom),
                TableSection.ThisRow when address.Row >= firstData && address.Row <= lastData => (address.Row, address.Row),
                TableSection.Data when firstData <= lastData => (firstData, lastData),
                TableSection.HeadersAndData when table.Headers > 0 && firstData <= lastData => (top, lastData),
                TableSection.DataAndTotals when table.Totals > 0 && firstData <= lastData => (firstData, bottom),
                _ => default
            };
            return firstRow == 0 ? null : new WorkbookRange(table.Sheet,
                new CellRange(new CellAddress(firstRow, first), new CellAddress(lastRow, last)));
        }

        private sealed record TableBinding(string Name, uint Sheet, CellRange Cells, int Headers, int Totals,
            Dictionary<string, int>? Columns);

        private sealed class Bindings
        {
            internal Dictionary<uint, Dictionary<string, WorkbookRange?>> Names { get; } = [];
            internal Dictionary<uint, Dictionary<string, string>> NavigationNames { get; } = [];
            internal Dictionary<uint, Dictionary<string, string>> LocalNavigationNames { get; } = [];
            internal Dictionary<string, TableBinding?> Tables { get; } = new(StringComparer.OrdinalIgnoreCase);
            internal Dictionary<uint, List<TableBinding>> TablesBySheet { get; } = [];
        }

        private Bindings ReadBindings()
        {
            try
            {
                // The ZIP length bounds the XML character count. Larger parts can
                // still fit the character limit when they use multibyte encoding.
                var root = _workbook.WorkbookPartLength <= MaxMetadataCharacters ? _workbook.WorkbookRoot :
                    _workbook.TypedWorkbook() is { } part ? ReadRoot(part, S + "workbook") : null;
                if (root is null)
                    return new();

                var bindings = new Bindings();
                var candidates = new List<(uint Scope, string Name)>();
                var shadowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var uncertain = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var editable = ReadNames(root, bindings, candidates, shadowed, uncertain);
                var tableNames = editable ? new HashSet<string>(StringComparer.OrdinalIgnoreCase) : null;
                if (ReadTables(bindings, tableNames) && editable)
                    foreach (var (scope, name) in candidates)
                    {
                        if (bindings.Names[scope][name] is not { } range || tableNames!.Contains(name) ||
                            (scope == 0 ? shadowed.Contains(name) : range.Sheet != scope || uncertain.Contains(name) ||
                                bindings.Names.GetValueOrDefault(0u)?.ContainsKey(name) == true))
                            continue;
                        var navigation = scope == 0 ? bindings.NavigationNames : bindings.LocalNavigationNames;
                        if (!navigation.TryGetValue(range.Sheet, out var names))
                            navigation.Add(range.Sheet, names = new(StringComparer.OrdinalIgnoreCase));
                        _workbook.Charge(144 + name.Length * 2L);
                        names.Add(name, range.Cells.ToString());
                    }
                return bindings;
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException or ArgumentException or FormatException or
                InvalidOperationException or NotSupportedException or OpenXmlPackageException)
            {
                return new();
            }
        }

        private bool ReadNames(XElement root, Bindings bindings, List<(uint Scope, string Name)> candidates,
            HashSet<string> shadowed, HashSet<string> uncertain)
        {
            var containers = root.Elements(S + "definedNames").Take(2).ToArray();
            if (containers.Length == 0)
                return false;
            var sheets = _workbook.ListSheets();
            var count = 0;
            foreach (var element in root.Elements(S + "definedNames").Elements(S + "definedName"))
            {
                if (++count > MaxNames)
                {
                    bindings.Names.Clear();
                    return false;
                }
                if ((string?)element.Attribute("name") is not { Length: > 0 and <= 255 } name ||
                    name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                    continue;
                var sheet = 0u;
                if (element.Attribute("localSheetId") is { } scope)
                {
                    shadowed.Add(name);
                    if (!BrowserWorkbook.TryNameScope(scope.Value, sheets.Count, out var index))
                    {
                        uncertain.Add(name);
                        continue;
                    }
                    sheet = sheets[index].SheetId;
                }
                if (!bindings.Names.TryGetValue(sheet, out var names))
                    bindings.Names.Add(sheet, names = new(StringComparer.OrdinalIgnoreCase));
                var target = element.HasElements || element.Attributes().Any(attribute => attribute.Name.Namespace == XNamespace.None &&
                    attribute.Name.LocalName is "hidden" or "function" or "vbProcedure" or "xlm" or "workbookParameter" &&
                    attribute.Value is not ("0" or "false"))
                    ? null : ReadNamedRange(element.Value);
                if (!names.TryAdd(name, target))
                    names[name] = null;
                if (target is not null && BrowserWorkbook.IsAddressableRangeName(name) &&
                    element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).All(attribute =>
                        attribute.Name.Namespace == XNamespace.None && attribute.Name.LocalName is
                            "name" or "localSheetId" or "comment" or "customMenu" or "description" or "help" or "statusBar" or
                            "hidden" or "function" or "vbProcedure" or "xlm" or "workbookParameter"))
                    candidates.Add((sheet, name));
            }
            return containers is [var container] && !root.Elements(Mc + "AlternateContent").Any() &&
                !container.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) &&
                container.Elements().All(element => element.Name == S + "definedName");
        }

        private WorkbookRange? ReadNamedRange(string formula)
        {
            var text = formula.AsSpan().Trim();
            if (text.Length > MaxFormulaLength)
                return null;
            if (text.StartsWith("="))
                text = text[1..];
            var separator = text.LastIndexOf('!');
            if (separator <= 0)
                return null;

            var qualifier = text[..separator];
            if (qualifier.IndexOfAny("[]:*?/\\") >= 0)
                return null;
            var name = qualifier.ToString();
            if (name.Length > 2 && name[0] == '\'' && name[^1] == '\'')
            {
                name = name[1..^1];
                if (name.Replace("''", "", StringComparison.Ordinal).Contains('\''))
                    return null;
                name = name.Replace("''", "'", StringComparison.Ordinal);
            }
            else if (name.Any(character => !char.IsLetterOrDigit(character) && character is not ('_' or '.')))
                return null;
            var reference = text[(separator + 1)..];
            var colon = reference.IndexOf(':');
            if (!_visible.TryGetValue(name, out var sheet) ||
                AbsoluteAddress(colon < 0 ? reference : reference[..colon]) is not { } start ||
                (colon < 0 ? start : AbsoluteAddress(reference[(colon + 1)..])) is not { } end)
                return null;
            return new WorkbookRange(sheet, BoundingRange(start, end));

            static CellAddress? AbsoluteAddress(ReadOnlySpan<char> address) =>
                address.Length >= 4 && address[0] == '$' && address[1..].Contains('$') &&
                TryAddress(address.ToString()) is { } cell && BrowserWorkbook.Grid.Contains(cell) ? cell : null;
        }

        private bool ReadTables(Bindings bindings, HashSet<string>? ambiguousNames)
        {
            var count = 0;
            WorkbookPart? workbook = null;
            foreach (var sheet in _workbook.ListSheets())
            {
                var id = sheet.SheetId;
                if (!_workbook.HasTableRelationships(_workbook.SheetPath(id)))
                    continue;
                workbook ??= _workbook.TypedWorkbook()
                    ?? throw new InvalidDataException("The workbook has no typed workbook part.");
                if (_workbook.TypedWorksheet(workbook, id) is not { } worksheet ||
                    ReadTableParts(id, worksheet) is not { } list ||
                    list.Elements().Take(MaxTables - count + 1).ToArray() is not { Length: > 0 } references ||
                    references.Length > MaxTables - count || references.Length != worksheet.TableDefinitionParts.Count())
                {
                    bindings.Tables.Clear();
                    bindings.TablesBySheet.Clear();
                    return false;
                }

                count += references.Length;
                var targets = new HashSet<Uri>();
                foreach (var table in references)
                {
                    if (table.Name != S + "tablePart" || Related<TableDefinitionPart>(worksheet, table) is not { } definition ||
                        !targets.Add(definition.Uri) ||
                        ReadRoot(definition, S + "table") is not { } markup)
                    {
                        bindings.Tables.Clear();
                        bindings.TablesBySheet.Clear();
                        return false;
                    }
                    if (ambiguousNames is not null)
                    {
                        if ((string?)markup.Attribute("name") is { Length: > 0 and <= MaxTableLabelLength } name)
                            ambiguousNames.Add(name);
                        if ((string?)markup.Attribute("displayName") is { Length: > 0 and <= MaxTableLabelLength } displayName)
                            ambiguousNames.Add(displayName);
                    }
                    BindTable(id, _visible.ContainsValue(id), markup, bindings);
                }
            }
            return true;
        }

        private XElement? ReadTableParts(uint id, WorksheetPart worksheet)
        {
            if (_workbook.LoadedWorksheetRoot(id) is { } root)
            {
                var lists = root.Elements(S + "tableParts").Take(2).ToArray();
                return root.Name == S + "worksheet" && lists.Length == 1 ? lists[0] : null;
            }

            using var reader = BrowserWorkbook.OpenPartReader(worksheet, BrowserWorkbook.Limits.MaxPartBytes);
            if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "worksheet" ||
                reader.NamespaceURI != S.NamespaceName || !reader.ReadToDescendant("tableParts", S.NamespaceName) ||
                reader.Depth != 1)
                return null;
            var list = (XElement)XNode.ReadFrom(reader);
            while (!reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
                    reader.LocalName == "tableParts" && reader.NamespaceURI == S.NamespaceName)
                    return null;
                reader.Skip();
            }
            return list;
        }

        private static void BindTable(uint sheet, bool visible, XElement markup, Bindings bindings)
        {
            if ((string?)markup.Attribute("displayName") is not { Length: > 0 and <= MaxTableLabelLength } name)
                return;

            TableBinding? table = null;
            if (visible && ReadTableRange(markup) is { } cells)
            {
                var headers = (uint?)markup.Attribute("headerRowCount") ?? 1;
                var totals = (uint?)markup.Attribute("totalsRowCount") ?? 0;
                var columns = headers <= 1 && totals <= 1 && headers + totals <= cells.End.Row - cells.Start.Row + 1 &&
                    BrowserWorkbook.Grid.Contains(cells.Start) && BrowserWorkbook.Grid.Contains(cells.End)
                    ? ReadColumns(markup, cells) : null;
                table = new TableBinding(name, sheet, cells, (int)headers, (int)totals, columns);
                if (!bindings.TablesBySheet.TryGetValue(sheet, out var local))
                    bindings.TablesBySheet.Add(sheet, local = []);
                local.Add(table);
            }
            if (!bindings.Tables.TryAdd(name, table))
                bindings.Tables[name] = null;
        }

        private static CellRange? ReadTableRange(XElement table)
        {
            if ((string?)table.Attribute("ref") is not { Length: > 0 and <= 24 } reference)
                return null;
            var separator = reference.IndexOf(':');
            if (TryAddress(separator < 0 ? reference : reference[..separator]) is not { } start ||
                (separator < 0 ? start : TryAddress(reference[(separator + 1)..])) is not { } end ||
                start.Row > end.Row || start.Column > end.Column)
                return null;
            return new CellRange(start, end);
        }

        private static Dictionary<string, int>? ReadColumns(XElement table, CellRange cells)
        {
            var lists = table.Elements(S + "tableColumns").Take(2).ToArray();
            if (lists.Length != 1)
                return null;
            var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var index = cells.Start.Column;
            foreach (var column in lists[0].Elements())
            {
                if (column.Name != S + "tableColumn" || index > cells.End.Column ||
                    (string?)column.Attribute("name") is not { Length: > 0 } name ||
                    ExcelPackage.DecodeString(name) is not { Length: > 0 and <= MaxTableLabelLength } decoded ||
                    !columns.TryAdd(decoded, index))
                    return null;
                index++;
            }
            return index == cells.End.Column + 1 ? columns : null;
        }

        private static T? Related<T>(OpenXmlPartContainer part, XElement reference) where T : OpenXmlPart =>
            (string?)reference.Attribute(R + "id") is { Length: > 0 } id &&
            part.TryGetPartById(id, out var target) ? target as T : null;

        private static XElement? ReadRoot(OpenXmlPart part, XName expected)
        {
            using var reader = BrowserWorkbook.OpenPartReader(part, MaxMetadataCharacters);
            var element = XElement.Load(reader);
            return element.Name == expected ? element : null;
        }
    }

    private static CellAddress? TryAddress(string text)
    {
        if (text.Length is < 2 or > 12 || !char.IsAsciiDigit(text[^1]))
            return null;
        try
        {
            var address = CellAddress.Parse(text);
            var rowStart = text.AsSpan().LastIndexOfAnyExceptInRange('0', '9') + 1;
            return text[rowStart] == '0' ? null : address;
        }
        catch (ArgumentException)
        {
            return null;
        }
    }

    internal sealed partial class Calculator
    {
        private enum ArgumentKind { Scalar, Reference, Aggregate }

        internal bool CanAuthor(uint sheet, CellAddress address, string? text) =>
            Parse(text) is { CanAuthor: true } formula && CanEvaluate(new FormulaCell(sheet, address), formula.Expression, ArgumentKind.Scalar);

        private ParsedFormula? ReadSupportedFormula(FormulaCell caller, string? text) =>
            Parse(text) is { } formula && CanEvaluate(caller, formula.Expression, ArgumentKind.Scalar) ? formula : null;

        // Check every explicit reference, including those in branches that evaluation can skip.
        private bool CanEvaluate(FormulaCell caller, Expression expression, ArgumentKind kind)
        {
            if (expression is Reference or Range or Name or StructuredReference)
            {
                return FindRange(caller, expression) is { Cells: var cells } &&
                    (kind != ArgumentKind.Scalar || (expression is not Range && cells.Start == cells.End));
            }
            if (kind == ArgumentKind.Reference)
                return false;
            return expression switch
            {
                Unary unary => CanEvaluate(caller, unary.Operand, ArgumentKind.Scalar),
                Binary binary => CanEvaluate(caller, binary.Left, ArgumentKind.Scalar) &&
                    CanEvaluate(caller, binary.Right, ArgumentKind.Scalar),
                Call call => CanEvaluateCall(caller, call),
                _ => true
            };
        }

        private bool CanEvaluateCall(FormulaCell caller, Call call)
        {
            for (var index = 0; index < call.Arguments.Length; index++)
                if (!CanEvaluate(caller, call.Arguments[index], ArgumentType(call.Function, index)))
                    return false;

            // SUMIF and AVERAGEIF extend the result range from its top-left cell.
            if (call.Function is Function.SumIf or Function.AverageIf && call.Arguments.Length == 3)
                return AlignResults(FindRange(caller, call.Arguments[2])!.Value,
                    FindRange(caller, call.Arguments[0])!.Value.Cells) is not null;
            if (call.Function is Function.Xlookup or Function.Match or Function.Index)
                return HasScalarLookupShape(caller, call);
            return true;
        }

        private static ArgumentKind ArgumentType(Function function, int index) => function switch
        {
            Function.Sum or Function.Average or Function.Min or Function.Max or Function.Count => ArgumentKind.Aggregate,
            Function.SumProduct => ArgumentKind.Reference,
            Function.Vlookup when index == 1 => ArgumentKind.Reference,
            Function.Xlookup when index is 1 or 2 => ArgumentKind.Reference,
            Function.Match when index == 1 => ArgumentKind.Reference,
            Function.Index when index == 0 => ArgumentKind.Reference,
            Function.And or Function.Or => ArgumentKind.Aggregate,
            Function.TextJoin when index >= 2 => ArgumentKind.Aggregate,
            Function.CountIf when index == 0 => ArgumentKind.Reference,
            Function.SumIf or Function.AverageIf or Function.CountIfs when index % 2 == 0 => ArgumentKind.Reference,
            Function.SumIfs or Function.AverageIfs when index == 0 || index % 2 == 1 => ArgumentKind.Reference,
            _ => ArgumentKind.Scalar
        };

        private WorkbookRange? FindRange(uint sheet, Expression argument) =>
            FindRange(new FormulaCell(sheet, _currentCell.Address), argument);

        private WorkbookRange? FindRange(FormulaCell caller, Expression argument) => argument switch
        {
            Range range => OnSheet(range.Sheet, range.Cells, caller.Sheet),
            Reference reference => OnSheet(reference.Sheet, new CellRange(reference.Address, reference.Address), caller.Sheet),
            Name name => _workbook.FindName(caller.Sheet, name.Text),
            StructuredReference table => _workbook.FindStructuredRange(caller.Sheet, caller.Address, table.Table,
                table.Section, table.FirstColumn, table.LastColumn),
            _ => null
        };

        private WorkbookRange? OnSheet(string? name, CellRange cells, uint current) =>
            (name is null ? current : _workbook.FindSheet(name)) is { } sheet ? new WorkbookRange(sheet, cells) : null;

        private static WorkbookRange? AlignResults(WorkbookRange target, CellRange shape)
        {
            var start = target.Cells.Start;
            var end = new CellAddress(start.Row + shape.End.Row - shape.Start.Row,
                start.Column + shape.End.Column - shape.Start.Column);
            return BrowserWorkbook.Grid.Contains(end) ? new WorkbookRange(target.Sheet, new CellRange(start, end)) : null;
        }
    }
}
