using System.Globalization;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed partial class ExcelWorksheet
{
    internal static readonly XName StructureRevisionAttribute =
        XName.Get("structureRevision", "urn:cellbridge:spreadsheet:structure");

    private const long MaxFormulaComparisonCharacters = 16L * 1024 * 1024;
    private sealed record Row(XElement Element, SortedList<int, XElement> Cells);
    private readonly ExcelPackage _package;
    private readonly XElement _root;
    private readonly string _part;
    private readonly XElement _data;
    private readonly SortedList<int, Row> _rows = [];
    private readonly (int Min, int Max, uint Style)[] _columns;
    private readonly CellRange[] _merged;
    private (CellRange Range, string Type)[] _formulaRanges;
    private int _formulaCellCount;
    private readonly bool _protected;
    private bool _hasImplicitCoordinates;
    private (CellRange Range, uint HeaderRows)[]? _tableHeaders;
    private PlainEditingRestrictions? _plainEditing;
    private Dictionary<uint, SharedFormula>? _calculableSharedFormulas;

    private sealed record PlainEditingRestrictions(bool ReadOnly, CellRange[] Hyperlinks, CellRange[] Locked,
        CellRange[] Calculated, CellRange[] Shared, CellRange[] Tables, uint[] ColumnStyles,
        ExcelPlainValidation[] Validations, bool CanAddHyperlink, bool CanEditDropdowns);
    private readonly record struct SharedFormula(CellRange Range, CellAddress Address, string Text);

    internal ExcelWorksheet(ExcelPackage package, XElement root, string part)
    {
        _package = package;
        _root = root;
        _part = part;
        _data = root.Element(S + "sheetData") ?? throw new InvalidDataException("The worksheet has no sheetData.");
        _columns = root.Elements(S + "cols").SelectMany(cols => cols.Elements(S + "col")).Select(col =>
            ((int?)col.Attribute("min") ?? 0, (int?)col.Attribute("max") ?? 0, (uint?)col.Attribute("style") ?? 0)).ToArray();
        _merged = root.Elements(S + "mergeCells").Elements(S + "mergeCell")
            .Select(merge => CellRange.Parse(Required(merge, "ref"))).ToArray();
        _protected = IsTrue(root.Element(S + "sheetProtection")?.Attribute("sheet"));
        var ranges = new List<(CellRange Range, string Type)>();
        var rowIndex = 0;
        foreach (var row in _data.Elements(S + "row"))
        {
            var explicitRow = (int?)row.Attribute("r");
            _hasImplicitCoordinates |= explicitRow is null;
            var index = explicitRow ?? rowIndex + 1;
            if (index <= rowIndex || index > CellAddress.LastRow)
                throw new InvalidDataException("Worksheet rows are out of order or out of range.");
            rowIndex = index;
            _package.Charge(128);
            var cells = new SortedList<int, XElement>();
            var column = 0;
            foreach (var cell in row.Elements(S + "c"))
            {
                var reference = (string?)cell.Attribute("r");
                _hasImplicitCoordinates |= reference is null;
                var address = reference is not null
                    ? CellAddress.Parse(reference) : new CellAddress(index, column + 1);
                if (address.Row != index || address.Column <= column || address.Column > CellAddress.LastColumn)
                    throw new InvalidDataException("Worksheet cells are out of order or out of range.");
                column = address.Column;
                _package.Charge(40);
                cells.Add(column, cell);
                var formula = cell.Element(S + "f");
                if (formula is not null)
                    _formulaCellCount++;
                if ((string?)formula?.Attribute("ref") is { } range && (string?)formula.Attribute("t") is { } type)
                {
                    ranges.Add((CellRange.Parse(range), type));
                    if (type == "shared" && (string?)formula.Attribute("si") is { } group)
                        _sharedFormulaMasters.Add(group, (formula, address));
                }
            }
            _rows.Add(index, new Row(row, cells));
        }
        _formulaRanges = ranges.ToArray();
    }

    internal ExcelCell Read(CellAddress address)
    {
        var cell = Find(address);
        var style = Style(address, cell);
        var (value, cached) = ReadValues(cell, address, includeFormulaCache: true);
        return new ExcelCell(address.ToString(), value, cached, cached is not null,
            style, AsDate(cached ?? value, style));
    }

    internal (ExcelCellValue Value, ExcelCellValue? Cached) ReadValues(CellAddress address, bool includeFormulaCache) =>
        ReadValues(Find(address), address, includeFormulaCache);

    private (ExcelCellValue Value, ExcelCellValue? Cached) ReadValues(XElement? cell, CellAddress address,
        bool includeFormulaCache)
    {
        var value = Value(cell, address);
        var cached = includeFormulaCache && value.Type == ExcelCellType.Formula ? FormulaCache(cell!) : null;
        return (value, cached);
    }

    private ExcelCellValue? FormulaCache(XElement cell) => cell.Element(S + "v") is { } result &&
        (result.Value.Length > 0 || (string?)cell.Attribute("t") == "str") ? Scalar(cell) : null;

    internal ExcelCellValue Value(CellAddress address) => Value(Find(address), address);

    internal IEnumerable<CellAddress> Addresses(CellRange? bounds = null)
    {
        var firstRow = bounds?.Start.Row ?? 1;
        var lastRow = bounds?.End.Row ?? CellAddress.LastRow;
        var firstColumn = bounds?.Start.Column ?? 1;
        var lastColumn = bounds?.End.Column ?? CellAddress.LastColumn;
        for (var index = LowerBound(_rows, firstRow); index < _rows.Count; index++)
        {
            var row = _rows.GetKeyAtIndex(index);
            if (row > lastRow)
                yield break;
            var cells = _rows.GetValueAtIndex(index).Cells;
            for (var offset = LowerBound(cells, firstColumn); offset < cells.Count; offset++)
            {
                var column = cells.GetKeyAtIndex(offset);
                if (column > lastColumn)
                    break;
                yield return new CellAddress(row, column);
            }
        }
    }

    internal IEnumerable<CellAddress> AddressesInReverse(CellRange bounds)
    {
        for (var index = LowerBound(_rows, bounds.End.Row + 1) - 1; index >= 0; index--)
        {
            var row = _rows.GetKeyAtIndex(index);
            if (row < bounds.Start.Row)
                yield break;
            var cells = _rows.GetValueAtIndex(index).Cells;
            for (var offset = LowerBound(cells, bounds.End.Column + 1) - 1; offset >= 0; offset--)
            {
                var column = cells.GetKeyAtIndex(offset);
                if (column < bounds.Start.Column)
                    break;
                yield return new CellAddress(row, column);
            }
        }
    }

    private static int LowerBound<T>(SortedList<int, T> positions, int target)
    {
        if (target == 1)
            return 0;
        var low = 0;
        var high = positions.Count;
        while (low < high)
        {
            var middle = low + (high - low) / 2;
            if (positions.GetKeyAtIndex(middle) < target)
                low = middle + 1;
            else
                high = middle;
        }
        return low;
    }

    internal readonly struct GridCell(ExcelWorksheet worksheet, CellAddress address, XElement element, uint? rowStyle)
    {
        internal CellAddress Address => address;
        internal ExcelCellValue ReadValue(bool ignoreCalculatedResult) => worksheet.Value(element, address, ignoreCalculatedResult);
        internal ExcelCellValue? FormulaCache => worksheet.FormulaCache(element);
        internal uint Style => (uint?)element.Attribute("s") ?? rowStyle ?? worksheet.ColumnStyle(address.Column);
        internal bool IsEditable(uint style, bool allowOrdinaryFormula, bool allowSharedFormula = false) =>
            worksheet.IsPlainCellEditable(address, element, style, allowOrdinaryFormula, allowSharedFormula: allowSharedFormula);

        internal string Reference
        {
            get
            {
                var reference = (string?)element.Attribute("r");
                if (reference is null)
                    return address.ToString();

                // The coordinates were parsed when the sheet was indexed. Reuse an uppercase A1 reference.
                var index = 0;
                while (index < reference.Length && reference[index] is >= 'A' and <= 'Z')
                    index++;
                if (index == 0 || index == reference.Length || reference[index] is < '1' or > '9')
                    return address.ToString();
                for (index++; index < reference.Length; index++)
                    if (!char.IsAsciiDigit(reference[index]))
                        return address.ToString();
                return reference;
            }
        }
    }

    internal IEnumerable<GridCell> GridCells(CellRange bounds)
    {
        for (var index = LowerBound(_rows, bounds.Start.Row); index < _rows.Count; index++)
        {
            var rowNumber = _rows.GetKeyAtIndex(index);
            if (rowNumber > bounds.End.Row)
                yield break;
            var row = _rows.GetValueAtIndex(index);
            var style = CustomRowStyle(row);
            var cells = row.Cells;
            for (var offset = LowerBound(cells, bounds.Start.Column); offset < cells.Count; offset++)
            {
                var column = cells.GetKeyAtIndex(offset);
                if (column > bounds.End.Column)
                    break;
                yield return new GridCell(this, new CellAddress(rowNumber, column), cells.GetValueAtIndex(offset), style);
            }
        }
    }

    internal void ValidatePlainEditing(int maxColumns, int maxRanges)
    {
        if (_plainEditing is not null)
            return;

        var readOnly = _root.Elements().Any(element => element.Name.Namespace != S || element.Name.LocalName is
            "sheetProtection" or "protectedRanges" or "pivotTableParts" or "extLst" or "sortState" or "customSheetViews");
        ExcelPlainAutoFilter? activeFilter = null;
        if (!readOnly)
            readOnly = !ReadPlainAutoFilter(maxColumns, out activeFilter);
        var links = _root.Elements(S + "hyperlinks").Elements(S + "hyperlink")
            .Select(link => CellRange.Parse(Required(link, "ref"))).ToArray();
        var calculated = _formulaRanges.Where(formula => formula.Type is "array" or "dataTable")
            .Select(formula => formula.Range).ToArray();
        // Keep shared ranges separate from calculated ranges. A shared range can contain cells without formula caches.
        var sharedRanges = _formulaRanges.Where(formula => formula.Type == "shared").Take(maxRanges + 1)
            .Select(formula => formula.Range).ToArray();
        var shared = sharedRanges.Length <= maxRanges ? new Dictionary<uint, SharedFormula?>() : null;
        readOnly |= shared is null;
        if (links.Length + _merged.Length > maxRanges || calculated.Length > maxRanges)
            throw new InvalidDataException("The worksheet has too many protected or calculated cell ranges for the browser.");
        if (_root.Elements(S + "sheetData").Count() != 1 || _data.Elements().Any(row => row.Name != S + "row"))
            throw new InvalidDataException("Open this workbook in Excel to work with its worksheet structure.");
        var hasSpecialCells = false;
        foreach (var (row, contents) in _rows)
        {
            if (contents.Element.Elements().Any(element => element.Name != S + "c" && element.Name != S + "extLst"))
                throw new InvalidDataException("Open this workbook in Excel to work with its worksheet structure.");
            foreach (var (column, cell) in contents.Cells)
            {
                XElement? formula = null;
                for (var child = cell.FirstNode; child is not null; child = child.NextNode)
                {
                    if (child is not XElement element || element.Name != S + "f")
                        continue;
                    if (formula is not null)
                        throw new InvalidOperationException("The cell contains more than one formula.");
                    formula = element;
                }
                var type = (string?)formula?.Attribute("t");
                if (type is not (null or "normal" or "shared" or "array" or "dataTable"))
                    throw new InvalidDataException("Open this workbook in Excel to work with its formula type.");
                if (!hasSpecialCells)
                    hasSpecialCells = formula is not null && !IsOrdinaryFormula(cell) ||
                        cell.Attribute("cm") is not null || cell.Attribute("vm") is not null;
                if (type is "array" or "dataTable" &&
                    !CellRange.Parse(Required(formula!, "ref")).Contains(new CellAddress(row, column)))
                    throw new InvalidDataException("A calculated range does not include its formula cell.");
                if (type == "shared" && shared is not null)
                {
                    IndexSharedFormula(shared, cell, formula!, new CellAddress(row, column));
                    if (shared.Count > maxRanges)
                        shared = null;
                }
            }
        }
        if (shared is not null)
        {
            _package.Charge(128L * shared.Count);
            _calculableSharedFormulas = [];
            foreach (var (group, master) in shared)
            {
                if (master is { Range: var range } &&
                    !sharedRanges.Where(other => ExcelPlainTable.Intersects(range, other)).Skip(1).Any() &&
                    !calculated.Any(other => ExcelPlainTable.Intersects(range, other)))
                    _calculableSharedFormulas.Add(group, master.Value);
            }
        }

        var columnStyles = new uint[maxColumns + 1];
        foreach (var (min, max, style) in _columns)
        {
            if (min < 1 || max < min || max > CellAddress.LastColumn)
                throw new InvalidDataException("The worksheet has an invalid column range.");
            if (min <= maxColumns)
                Array.Fill(columnStyles, style, min, Math.Min(max, maxColumns) - min + 1);
        }
        var locked = new List<CellRange>();
        var tables = new List<CellRange>();
        var maxLocked = maxRanges - _merged.Length - links.Length;
        var unlockedFormats = 0;
        if (!readOnly)
            readOnly = !ReadConditionalRanges(locked, maxLocked, out unlockedFormats) ||
                !ReadPlainTables(tables, locked, maxLocked - unlockedFormats);
        if (!readOnly && activeFilter is not null)
            readOnly = tables.Concat(_merged).Any(range => ExcelPlainTable.Intersects(range, activeFilter.Range));
        var validations = readOnly ? [] : ExcelPlainValidation.Read(_package, _root, _part);
        readOnly |= validations is null;
        _package.Charge(32L * (locked.Count + links.Length + tables.Count + unlockedFormats));
        var canEditDropdowns = !readOnly && _merged.Length == 0 && tables.Count == 0 && locked.Count == 0 &&
            links.Length == 0 && !hasSpecialCells;
        _plainEditing = new PlainEditingRestrictions(readOnly, links, locked.ToArray(), calculated, sharedRanges,
            tables.ToArray(), columnStyles, validations ?? [], locked.Count + unlockedFormats < maxLocked, canEditDropdowns);
        PlainAutoFilter = readOnly ? null : activeFilter;
    }

    private static void IndexSharedFormula(Dictionary<uint, SharedFormula?> groups,
        XElement cell, XElement formula, CellAddress address)
    {
        if (!TrySharedIndex(formula, out var group))
            return;
        var seenGroup = groups.TryGetValue(group, out var master);
        var reference = (string?)formula.Attribute("ref");
        var text = formula.Value;
        if (formula.HasElements || cell.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                attribute.Name != "r" && attribute.Name != "s" && attribute.Name != "t") ||
            cell.Elements().Any(element => element.Name != S + "f" && element.Name != S + "v") ||
            cell.Elements(S + "v").Skip(1).Any() ||
            formula.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                attribute.Name != "t" && attribute.Name != "si" && attribute.Name != "ref"))
        {
            groups[group] = null;
            return;
        }

        if (seenGroup)
        {
            if (reference is not null || text.Length != 0 || master is null || !master.Value.Range.Contains(address))
                groups[group] = null;
            return;
        }

        groups[group] = reference is not null && text.Length is > 0 and <= ExcelFormula.MaxLength &&
            !string.IsNullOrWhiteSpace(text) && text.AsSpan().TrimStart()[0] != '=' &&
            CellRange.Parse(reference) is var range && range.Contains(address) &&
            // These selectors can shift columns under Excel's fill semantics.
            !ExcelFormula.StructuralReferenceToken().Matches(text).Any(token => token.Groups["selector"].Success)
            ? new SharedFormula(range, address, text) : null;
    }

    private static bool TrySharedIndex(XElement formula, out uint group) =>
        uint.TryParse((string?)formula.Attribute("si"), NumberStyles.Integer, CultureInfo.InvariantCulture, out group);

    private bool ReadPlainTables(List<CellRange> tables, List<CellRange> locked, int maxRanges)
    {
        const int maxTables = 128;
        if (_package.PlainTableParts(_root, _part, maxTables) is not { } parts)
            return false;
        var ids = new HashSet<uint>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in parts)
        {
            if (ExcelPlainTable.Read(part, maxRanges - locked.Count) is not { } table ||
                !ids.Add((uint)part.Attribute("id")!) ||
                !names.Add(Required(part, "displayName")) ||
                tables.Any(range => ExcelPlainTable.Intersects(range, table.Range)) ||
                _merged.Any(range => ExcelPlainTable.Intersects(range, table.Range)))
                return false;
            tables.Add(table.Range);
            // A calculated column can contain literal overrides. Lock them without treating them as formula caches.
            locked.AddRange(table.LockedRanges);
        }
        return true;
    }

    private bool ReadConditionalRanges(List<CellRange> locked, int maxRanges, out int unlocked)
    {
        unlocked = 0;
        int? differentialFormatCount = null;
        foreach (var format in _root.Elements(S + "conditionalFormatting"))
        {
            if (!ExcelPlainTable.HasOnlyAttributes(format, "sqref", "pivot") ||
                !ExcelPlainTable.IsOff(format.Attribute("pivot")) || !format.HasElements || ExcelPlainTable.HasText(format) ||
                format.Elements().Any(rule => rule.Name != S + "cfRule") ||
                format.Descendants().Any(element => element.Name.Namespace != S || element.Name == S + "extLst") ||
                (string?)format.Attribute("sqref") is not { } references)
                return false;

            var remaining = maxRanges - locked.Count - unlocked;
            var targets = references.Split([' ', '\t', '\r', '\n'], remaining + 1, StringSplitOptions.RemoveEmptyEntries);
            if (targets.Length == 0 || targets.Length > remaining)
                return false;
            foreach (var target in targets)
            {
                if (!ExcelPlainTable.TryRange(target, out var range))
                    return false;
                if (targets.Length == 1 && format.Elements().All(rule => IsValueBasedConditionalRule(rule, ref differentialFormatCount)))
                    unlocked++;
                else
                    locked.Add(range);
            }
        }
        return true;
    }

    private bool IsValueBasedConditionalRule(XElement rule, ref int? differentialFormatCount)
    {
        if (!int.TryParse((string?)rule.Attribute("priority"), NumberStyles.None, CultureInfo.InvariantCulture, out var priority) ||
            priority <= 0 || ExcelPlainTable.HasText(rule) || !IsConditionalBoolean(rule.Attribute("stopIfTrue")))
            return false;

        var children = rule.Elements().Take(3).ToArray();
        if ((string?)rule.Attribute("type") == "cellIs")
        {
            if (!ExcelPlainTable.HasOnlyAttributes(rule, "type", "priority", "stopIfTrue", "operator", "dxfId"))
                return false;
            if (rule.Attribute("dxfId") is { } dxfId)
            {
                differentialFormatCount ??= _package.StylesRoot?.Element(S + "dxfs")?.Elements(S + "dxf").Count() ?? 0;
                if (!uint.TryParse(dxfId.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var index) ||
                    index >= differentialFormatCount.Value)
                    return false;
            }

            var operation = (string?)rule.Attribute("operator");
            var count = operation switch
            {
                "equal" or "notEqual" or "lessThan" or "lessThanOrEqual" or "greaterThan" or "greaterThanOrEqual" => 1,
                "between" or "notBetween" => 2,
                _ => 0
            };
            return count > 0 && children.Length == count &&
                children.All(formula => IsConditionalLiteral(formula, allowText: operation == "equal"));
        }

        if (!ExcelPlainTable.HasOnlyAttributes(rule, "type", "priority", "stopIfTrue") || children.Length != 1)
            return false;

        return (string?)rule.Attribute("type") switch
        {
            "dataBar" => IsValueBasedDataBar(children[0]),
            "colorScale" => IsValueBasedColorScale(children[0]),
            _ => false
        };
    }

    private static bool IsConditionalLiteral(XElement formula, bool allowText)
    {
        if (formula.Name != S + "formula" || !ExcelPlainTable.HasOnlyAttributes(formula) ||
            formula.FirstNode is not XText text || text.NextNode is not null || text.Value.Length > 512)
            return false;

        var literal = text.Value.AsSpan().Trim();
        if (literal.StartsWith("="))
            literal = literal[1..].TrimStart();
        if (TryConditionalNumber(literal, out _))
            return true;
        if (!allowText || literal.Length < 2 || literal[0] != '"' || literal[^1] != '"')
            return false;

        var content = literal[1..^1];
        for (var quote = content.IndexOf('"'); quote >= 0; quote = content.IndexOf('"'))
        {
            if (quote + 1 == content.Length || content[quote + 1] != '"')
                return false;
            content = content[(quote + 2)..];
        }
        return true;
    }

    private static bool IsValueBasedDataBar(XElement bar)
    {
        if (bar.Name != S + "dataBar" || !ExcelPlainTable.HasOnlyAttributes(bar, "minLength", "maxLength", "showValue") ||
            (string?)bar.Attribute("showValue") is not (null or "1" or "true") || ExcelPlainTable.HasText(bar))
            return false;
        var min = (string?)bar.Attribute("minLength") ?? "10";
        var max = (string?)bar.Attribute("maxLength") ?? "90";
        var children = bar.Elements().Take(4).ToArray();
        return uint.TryParse(min, NumberStyles.None, CultureInfo.InvariantCulture, out var minimum) &&
            uint.TryParse(max, NumberStyles.None, CultureInfo.InvariantCulture, out var maximum) &&
            minimum <= maximum && maximum <= 100 && children.Length == 3 &&
            IsConditionalThreshold(children[0], "min") && IsConditionalThreshold(children[1], "max") &&
            IsConditionalColor(children[2]);
    }

    private static bool IsValueBasedColorScale(XElement scale)
    {
        if (scale.Name != S + "colorScale" || !ExcelPlainTable.HasOnlyAttributes(scale) || ExcelPlainTable.HasText(scale))
            return false;
        var children = scale.Elements().Take(7).ToArray();
        var stops = children.Length / 2;
        return children.Length is 4 or 6 &&
            IsConditionalThreshold(children[0], "min", allowNumber: true) &&
            IsConditionalThreshold(children[stops - 1], "max", allowNumber: true) &&
            (stops == 2 || IsConditionalThreshold(children[1], "percentile", allowNumber: true)) &&
            children.Skip(stops).All(IsConditionalColor);
    }

    private static bool IsConditionalThreshold(XElement threshold, string kind, bool allowNumber = false)
    {
        if (threshold.Name != S + "cfvo" || !ExcelPlainTable.HasOnlyAttributes(threshold, "type", "val", "gte") ||
            threshold.HasElements || ExcelPlainTable.HasText(threshold) || !IsConditionalBoolean(threshold.Attribute("gte")))
            return false;
        var type = (string?)threshold.Attribute("type");
        var value = (string?)threshold.Attribute("val");
        var hasNumber = TryConditionalNumber(value.AsSpan(), out var number);
        return type == kind && (kind == "percentile" ? hasNumber && number is >= 0 and <= 100 : value is null || hasNumber) ||
            allowNumber && type == "num" && hasNumber;
    }

    private static bool IsConditionalColor(XElement color)
    {
        if (color.Name != S + "color" || !ExcelPlainTable.HasOnlyAttributes(color, "rgb", "theme", "indexed", "auto", "tint") ||
            color.HasElements || ExcelPlainTable.HasText(color) || !ExcelPlainTable.IsOff(color.Attribute("auto")) ||
            color.Attribute("tint") is { } tint && (!TryConditionalNumber(tint.Value, out var value) || value is < -1 or > 1))
            return false;

        return ((string?)color.Attribute("rgb"), (string?)color.Attribute("theme"), (string?)color.Attribute("indexed")) switch
        {
            ({ Length: 8 } rgb, null, null) => rgb.All(Uri.IsHexDigit),
            (null, { } theme, null) => uint.TryParse(theme, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index < 12,
            (null, null, { } indexed) => uint.TryParse(indexed, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index <= 65,
            _ => false
        };
    }

    private static bool IsConditionalBoolean(XAttribute? attribute) => attribute?.Value is null or "0" or "1" or "false" or "true";

    private static bool TryConditionalNumber(ReadOnlySpan<char> text, out double value) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);

    internal bool PlainEditingReadOnly => _plainEditing!.ReadOnly;

    internal bool CanAddPlainHyperlink => _plainEditing!.CanAddHyperlink;

    internal bool CanEditDropdowns => _plainEditing is { CanEditDropdowns: true };

    internal bool CanEditValidations => _plainEditing is { ReadOnly: false };

    internal string? StructureRevision => (string?)_root.Attribute(StructureRevisionAttribute);

    internal ExcelPlainValidation[] PlainValidations => _plainEditing!.Validations;

    internal bool HasDataValidations => _root.Element(S + "dataValidations") is not null;

    internal CellRange[] PlainTables => _plainEditing!.Tables;

    internal ExcelPlainValidation? PlainValidation(CellAddress address)
    {
        foreach (var rule in PlainValidations)
            foreach (var range in rule.Ranges)
                if (range.Contains(address))
                    return rule;
        return null;
    }

    internal IEnumerable<CellRange> MergedRanges => _merged;

    internal IEnumerable<(CellAddress Source, string TargetSheet, CellAddress Target)> InternalLinks(CellRange grid)
    {
        var links = _root.Elements(S + "hyperlinks").Elements(S + "hyperlink");
        Dictionary<string, string>? visibleSheets = null;
        foreach (var group in links.GroupBy(link => CellRange.Parse(Required(link, "ref"))))
        {
            var source = group.Key.Start;
            if (source != group.Key.End || !grid.Contains(source) || group.Count() != 1)
                continue;
            var link = group.First();
            // A relationship ID indicates a linked resource even if a location is also present.
            if (link.Attributes().Any(attribute => attribute.Name.LocalName == "id") ||
                !TryParseInternalLink((string?)link.Attribute("location"), out var name, out var target) ||
                !grid.Contains(target))
                continue;

            visibleSheets ??= _package.Worksheets(visibleOnly: true)
                .ToDictionary(sheet => sheet.Name, sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
            if (visibleSheets.TryGetValue(name, out var sheetName))
            {
                _package.Charge(160L + sheetName.Length * 2L);
                yield return (source, sheetName, target);
            }
        }
    }

    private static bool TryParseInternalLink(string? location, out string sheetName, out CellAddress target)
    {
        sheetName = "";
        target = default;
        // A 31-character sheet name can double every apostrophe. An absolute A1 address needs at most 12 characters.
        if (location is not { Length: > 0 and <= 77 })
            return false;
        var separator = location.LastIndexOf('!');
        if (separator <= 0 || separator == location.Length - 1)
            return false;
        var name = location[..separator];
        if (name.Length >= 2 && name[0] == '\'' && name[^1] == '\'')
        {
            var quoted = name[1..^1];
            if (quoted.Replace("''", "", StringComparison.Ordinal).Contains('\''))
                return false;
            name = quoted.Replace("''", "'", StringComparison.Ordinal);
        }
        else if (name.Any(character => !char.IsLetterOrDigit(character) && character is not ('_' or '.')))
            return false;
        if (name.Length is 0 or > 31 || name.IndexOfAny(['[', ']', ':', '\\', '/', '?', '*']) >= 0 || name.Any(char.IsControl))
            return false;
        try
        {
            target = CellAddress.Parse(location[(separator + 1)..]);
        }
        catch (ArgumentException)
        {
            return false;
        }
        sheetName = name;
        return true;
    }

    internal bool HasDrawing => _root.Element(S + "drawing") is not null;

    internal bool ShowGridLines =>
        (string?)_root.Element(S + "sheetViews")?.Element(S + "sheetView")?.Attribute("showGridLines")
            is not ("0" or "false");

    internal double? DefaultRowHeight => (double?)_root.Element(S + "sheetFormatPr")?.Attribute("defaultRowHeight");

    internal double? DefaultColumnWidth => (double?)_root.Element(S + "sheetFormatPr")?.Attribute("defaultColWidth");

    internal IEnumerable<(int Index, double? Height, bool Hidden)> RowDimensions(int maxRow)
    {
        foreach (var (index, row) in _rows)
        {
            if (index > maxRow)
                yield break;
            var hidden = IsTrue(row.Element.Attribute("hidden"));
            if (hidden || row.Element.Attribute("ht") is not null)
                yield return (index, (double?)row.Element.Attribute("ht"), hidden);
        }
    }

    internal IEnumerable<(int Min, int Max, double? Width, bool Hidden)> ColumnDimensions() =>
        _root.Elements(S + "cols").Elements(S + "col").Select(column =>
            ((int?)column.Attribute("min") ?? 0, (int?)column.Attribute("max") ?? 0,
                (double?)column.Attribute("width"), IsTrue(column.Attribute("hidden"))));

    internal IEnumerable<CellRange> PlainReadOnlyRanges(CellRange bounds, bool allowSharedFormulas = false)
    {
        var restrictions = _plainEditing!;
        var shared = allowSharedFormulas && _editableSharedFormulas is { Count: > 0 } groups
            ? restrictions.Shared.Where(range => !groups.ContainsKey(range)) : restrictions.Shared;
        var ranges = _merged.SelectMany(MergeInterior).Concat(restrictions.Hyperlinks).Concat(restrictions.Locked)
            .Concat(restrictions.Calculated).Concat(shared);
        foreach (var range in ranges)
        {
            var start = new CellAddress(Math.Max(bounds.Start.Row, range.Start.Row),
                Math.Max(bounds.Start.Column, range.Start.Column));
            var end = new CellAddress(Math.Min(bounds.End.Row, range.End.Row),
                Math.Min(bounds.End.Column, range.End.Column));
            if (start.Row <= end.Row && start.Column <= end.Column)
                yield return new CellRange(start, end);
        }
    }

    private static IEnumerable<CellRange> MergeInterior(CellRange range)
    {
        if (range.Start.Column < range.End.Column)
            yield return new CellRange(range.Start with { Column = range.Start.Column + 1 },
                range.End with { Row = range.Start.Row });
        if (range.Start.Row < range.End.Row)
            yield return new CellRange(range.Start with { Row = range.Start.Row + 1 }, range.End);
    }

    internal bool IsPlainCellEditable(CellAddress address, bool allowOrdinaryFormula = false, bool ignoreHyperlink = false,
        bool allowSharedFormula = false)
    {
        var cell = Find(address);
        return IsPlainCellEditable(address, cell, style: null, allowOrdinaryFormula, ignoreHyperlink, allowSharedFormula);
    }

    private bool IsPlainCellEditable(CellAddress address, XElement? cell, uint? style, bool allowOrdinaryFormula,
        bool ignoreHyperlink = false, bool allowSharedFormula = false)
    {
        var restrictions = _plainEditing!;
        if (restrictions.ReadOnly)
            return false;
        foreach (var range in _merged)
            if (range.Start != address && range.Contains(address))
                return false;
        if ((!ignoreHyperlink && Contains(restrictions.Hyperlinks, address)) ||
            Contains(restrictions.Locked, address) || Contains(restrictions.Calculated, address))
            return false;
        if (Contains(restrictions.Shared, address))
            return allowSharedFormula && EditableSharedFormula(cell, address) is not null;

        return IsPlainCellContentEditable(address, cell, style, allowOrdinaryFormula);
    }

    internal CellAddress? FirstUneditableValidationCell(CellRange range, int maxCells)
    {
        foreach (var restricted in PlainReadOnlyRanges(range))
            return restricted.Start;
        foreach (var address in range.Enumerate(maxCells))
            if (!IsPlainCellContentEditable(address, Find(address), style: null, allowOrdinaryFormula: false))
                return address;
        return null;
    }

    private bool IsPlainCellContentEditable(CellAddress address, XElement? cell, uint? style, bool allowOrdinaryFormula)
    {
        var index = style ?? Style(address, cell);
        if (index != 0 && _package.Styles.CellFormat(index) is null)
            return false;
        if (cell is null)
            return true;

        for (var attribute = cell.FirstAttribute; attribute is not null; attribute = attribute.NextAttribute)
            if (!attribute.IsNamespaceDeclaration && attribute.Name != "r" && attribute.Name != "s" && attribute.Name != "t")
                return false;

        var type = (string?)cell.Attribute("t");
        if (allowOrdinaryFormula && IsOrdinaryFormula(cell) && PlainValidation(address) is null &&
            !Contains(_plainEditing!.Tables, address))
        {
            if (type is not (null or "n" or "str" or "b" or "e"))
                return false;
            for (var child = cell.FirstNode; child is not null; child = child.NextNode)
                if (child is XElement element && element.Name != S + "f" && element.Name != S + "v")
                    return false;
            foreach (var range in _formulaRanges)
                if (range.Range.Contains(address))
                    return false;
            return true;
        }

        if (type is not (null or "n" or "s" or "inlineStr" or "str"))
            return false;
        for (var child = cell.FirstNode; child is not null; child = child.NextNode)
            if (child is XElement element && element.Name != S + "v" && element.Name != S + "is")
                return false;

        return type switch
        {
            "s" => IsPlainString(_package.SharedString(RequiredValue(cell)).Markup),
            "inlineStr" => cell.Element(S + "is") is { } inline && IsPlainString(inline),
            _ => true
        };
    }

    internal bool IsOrdinaryFormula(CellAddress address, bool allowXmlSpace = false, bool allowCalculateAlways = false) =>
        IsOrdinaryFormula(Find(address), allowXmlSpace, allowCalculateAlways);

    internal string? SharedFormulaTemplateForCalculation(CellAddress address) =>
        Find(address)?.Element(S + "f") is { } formula ? SharedFormulaForCalculation(formula, address)?.Text : null;

    private SharedFormula? SharedFormulaForCalculation(XElement formula, CellAddress address) =>
        _calculableSharedFormulas is not null && (string?)formula.Attribute("t") == "shared" &&
        TrySharedIndex(formula, out var group) && _calculableSharedFormulas.TryGetValue(group, out var master) &&
        master.Range.Contains(address) ? master : null;

    private static bool IsOrdinaryFormula(XElement? cell, bool allowXmlSpace = false, bool allowCalculateAlways = false)
    {
        if (cell?.Element(S + "f") is not { HasElements: false } formula ||
            cell.Attribute("cm") is not null || cell.Attribute("vm") is not null)
            return false;
        for (var attribute = formula.FirstAttribute; attribute is not null; attribute = attribute.NextAttribute)
            if (!attribute.IsNamespaceDeclaration && (attribute.Name != "t" || attribute.Value != "normal") &&
                !(allowXmlSpace && attribute.Name == XNamespace.Xml + "space" && attribute.Value is "preserve" or "default") &&
                !(allowCalculateAlways && attribute.Name == "ca" && attribute.Value is "0" or "1" or "false" or "true"))
                return false;
        return true;
    }

    private static bool IsPlainString(XElement text)
    {
        for (var child = text.FirstNode; child is not null; child = child.NextNode)
            if (child is XElement element && element.Name != S + "t")
                return false;
        return true;
    }

    private static bool Contains(CellRange[] ranges, CellAddress address)
    {
        foreach (var range in ranges)
            if (range.Contains(address))
                return true;
        return false;
    }

    private static string RequiredValue(XElement cell) => cell.Element(S + "v")?.Value
        ?? throw new InvalidDataException("A cell references a missing shared string index.");

    internal bool IsCalculatedCell(CellAddress address)
    {
        if (_plainEditing is { } restrictions)
            return Contains(restrictions.Calculated, address);
        foreach (var (range, type) in _formulaRanges)
            if (type is ("array" or "dataTable") && range.Contains(address))
                return true;
        return false;
    }

    internal bool IntersectsCalculatedRange(CellRange bounds)
    {
        if (_plainEditing is { } restrictions)
            return restrictions.Calculated.Any(range => ExcelPlainTable.Intersects(range, bounds));
        // Structural edits inspect chart sources before the browser projection builds editing restrictions.
        foreach (var (range, type) in _formulaRanges)
            if (type is ("array" or "dataTable") && ExcelPlainTable.Intersects(range, bounds))
                return true;
        return false;
    }

    internal bool HasFormulaCells => _formulaCellCount > 0 || _formulaRanges.Length > 0;

    internal bool HasCalculatedFormulaRanges => _plainEditing is { } plain
        ? plain.Calculated.Length > 0
        : _formulaRanges.Any(formula => formula.Type is "array" or "dataTable");

    internal IEnumerable<CellAddress> FormulaCells()
    {
        var remaining = _formulaCellCount;
        if (remaining == 0)
            yield break;
        foreach (var (row, contents) in _rows)
        {
            foreach (var (column, cell) in contents.Cells)
            {
                if (cell.Element(S + "f") is null)
                    continue;
                yield return new CellAddress(row, column);
                if (--remaining == 0)
                    yield break;
            }
        }
    }

    internal bool InvalidateFormulaCaches()
    {
        var changed = false;
        foreach (var (row, contents) in _rows)
        {
            foreach (var (column, cell) in contents.Cells)
            {
                if (cell.Element(S + "f") is not null || IsCalculatedCell(new CellAddress(row, column)))
                    changed |= ClearFormulaCache(cell);
            }
        }
        return changed;
    }

    internal bool InvalidateFormulaCaches(IReadOnlySet<CellAddress> targets)
    {
        var changed = false;
        foreach (var address in targets)
            if (Find(address) is { } cell && (cell.Element(S + "f") is not null || IsCalculatedCell(address)))
                changed |= ClearFormulaCache(cell);
        return changed;
    }

    private static bool ClearFormulaCache(XElement cell)
    {
        var value = cell.Element(S + "v");
        var inline = cell.Element(S + "is");
        var type = cell.Attribute("t");
        value?.Remove();
        inline?.Remove();
        type?.Remove();
        return value is not null || inline is not null || type is not null;
    }

    internal string EffectiveStyle(CellAddress address) => _package.Styles.Signature(Style(address, Find(address)));

    internal uint StyleIndex(CellAddress address) => Style(address, Find(address));

    internal IEnumerable<(int Index, uint Style)> PlainRowStyles(int maxRow)
    {
        foreach (var (index, row) in _rows)
        {
            if (index > maxRow)
                yield break;
            if (CustomRowStyle(row) is { } style)
                yield return (index, style);
        }
    }

    internal uint PlainColumnStyle(int column) => _plainEditing!.ColumnStyles[column];

    internal IEnumerable<(int Offset, string? Properties)> StringFormatting(CellAddress address)
    {
        var cell = Find(address);
        var markup = (string?)cell?.Attribute("t") switch
        {
            "inlineStr" => cell.Element(S + "is"),
            "s" when cell.Element(S + "v") is { } index => _package.SharedString(index.Value).Markup,
            _ => null
        };
        return ExcelPackage.StringFormatting(markup);
    }

    private XElement? Find(CellAddress address) =>
        _rows.TryGetValue(address.Row, out var row) && row.Cells.TryGetValue(address.Column, out var cell) ? cell : null;

    private uint Style(CellAddress address, XElement? cell)
    {
        if ((uint?)cell?.Attribute("s") is { } explicitStyle)
            return explicitStyle;
        if (_rows.TryGetValue(address.Row, out var row) && CustomRowStyle(row) is { } rowStyle)
            return rowStyle;
        return ColumnStyle(address.Column);
    }

    private uint ColumnStyle(int column)
    {
        if (_plainEditing is { } plain && column < plain.ColumnStyles.Length)
            return plain.ColumnStyles[column];
        for (var index = _columns.Length - 1; index >= 0; index--)
            if (column >= _columns[index].Min && column <= _columns[index].Max)
                return _columns[index].Style;
        return 0;
    }

    private ExcelCellValue Value(XElement? cell, CellAddress address, bool ignoreCalculatedResult = false)
    {
        if (cell is null)
            return ExcelCellValue.Blank;
        if (cell.Element(S + "f") is { } formula)
        {
            // Dependent shared formulas store a group ID rather than repeating the master's text.
            var text = formula.Value;
            if (text.Length == 0 && (string?)formula.Attribute("t") == "shared")
            {
                if (SharedFormulaForCalculation(formula, address) is { } shared)
                    return new ExcelCellValue(ExcelCellType.Formula, ExcelFormula.Translate(shared.Text, shared.Address, address));
                if (!_sharedFormulaMasters.TryGetValue((string?)formula.Attribute("si") ?? "", out var master))
                {
                    if (_plainEditing is not null)
                        return new ExcelCellValue(ExcelCellType.Formula, null);
                    throw new InvalidDataException("A shared formula has no master cell.");
                }
                var template = master.Formula.Value;
                if (_plainEditing is not null && template.Length > ExcelFormula.MaxLength)
                    return new ExcelCellValue(ExcelCellType.Formula, null);
                text = ExcelFormula.Translate(template, master.Address, address);
            }
            return new ExcelCellValue(ExcelCellType.Formula, text);
        }
        return ignoreCalculatedResult && IsCalculatedCell(address) ? ExcelCellValue.Blank : Scalar(cell);
    }

    private readonly Dictionary<string, (XElement Formula, CellAddress Address)> _sharedFormulaMasters = new(StringComparer.Ordinal);

    private ExcelCellValue Scalar(XElement cell)
    {
        var raw = cell.Element(S + "v")?.Value;
        var type = (string?)cell.Attribute("t");
        if (type == "inlineStr" && cell.Element(S + "is") is { } inline)
            return ExcelCellValue.String(ReadString(inline));
        if (raw is null)
            return ExcelCellValue.Blank;
        return type switch
        {
            "s" => ExcelCellValue.String(_package.SharedString(raw).Text),
            "str" => ExcelCellValue.String(DecodeString(raw)),
            "b" => new ExcelCellValue(ExcelCellType.Boolean, raw),
            "e" => new ExcelCellValue(ExcelCellType.Error, raw),
            "d" => new ExcelCellValue(ExcelCellType.Date, raw),
            null or "n" => raw.Length == 0 ? ExcelCellValue.Blank : new ExcelCellValue(ExcelCellType.Number, raw),
            _ => throw new InvalidDataException($"The worksheet contains an unsupported cell type '{type}'.")
        };
    }

    private DateTime? AsDate(ExcelCellValue value, uint style)
    {
        if (value.Type == ExcelCellType.Date &&
            DateTime.TryParse(value.RawValue, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var iso))
            return iso;
        if (value.Type != ExcelCellType.Number || !_package.Styles.IsDate(style) ||
            !double.TryParse(value.RawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out var serial) ||
            !double.IsFinite(serial))
            return null;
        if (_package.Date1904)
            return FromDays(new DateTime(1904, 1, 1), serial);
        if (serial is >= 60 and < 61)
            return null; // Excel reserves serial 60 for the fictitious date 1900-02-29.
        return FromDays(new DateTime(1899, 12, 31), serial >= 61 ? serial - 1 : serial);
    }

    private static DateTime? FromDays(DateTime epoch, double serial) =>
        serial >= (DateTime.MinValue - epoch).TotalDays && serial < (DateTime.MaxValue - epoch).TotalDays
            ? epoch.AddDays(serial) : null;

    internal static bool Equivalent(ExcelCellValue first, ExcelCellValue second)
    {
        if (first == second)
            return true;
        if (first.Type != second.Type)
            return false;
        if (first.Type == ExcelCellType.Boolean)
            return BooleanValue(first.RawValue) == BooleanValue(second.RawValue);
        return first.Type == ExcelCellType.Number &&
            double.TryParse(first.RawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out var left) &&
            double.TryParse(second.RawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out var right) && left == right;
    }

    private static bool BooleanValue(string? value) => value is "1" or "true";

    internal bool IsProtected => _root.Element(S + "sheetProtection") is not null ||
        _root.Element(S + "protectedRanges") is not null;

    internal void CheckEditable(CellAddress address)
    {
        var cell = Find(address);
        if (_protected && _package.Styles.IsLocked(Style(address, cell)))
            throw new InvalidOperationException($"Cell {address} is locked on a protected worksheet.");
        if (_merged.Any(range => range.Contains(address) && range.Start != address))
            throw new InvalidOperationException($"Cell {address} is a non-origin cell in a merged range.");
        _tableHeaders ??= _package.Tables(_root, _part).Select(table =>
            (CellRange.Parse(Required(table, "ref")), (uint?)table.Attribute("headerRowCount") ?? 1)).ToArray();
        if (_tableHeaders.Any(table => table.Range.Contains(address) && address.Row - table.Range.Start.Row < table.HeaderRows))
            throw new InvalidOperationException($"Cell {address} belongs to a table header.");
        var formulaType = (string?)cell?.Element(S + "f")?.Attribute("t");
        if (formulaType is "shared" or "array" or "dataTable" || cell?.Attribute("cm") is not null ||
            cell?.Attribute("vm") is not null || _formulaRanges.Any(range => range.Range.Contains(address)))
            throw new InvalidOperationException($"Cell {address} belongs to a shared formula, array, data table, spill range, or cell metadata type.");
    }

    internal HashSet<CellAddress> Apply(IReadOnlyDictionary<CellAddress, ExcelCellValue> edits, bool persist = true,
        IReadOnlySet<CellAddress>? exactNumbers = null)
    {
        if (_plainEditing is { Tables.Length: > 0 } restrictions &&
            edits.Any(edit => edit.Value.Type == ExcelCellType.Formula && Contains(restrictions.Tables, edit.Key)))
            throw new InvalidDataException("Enter a value in the table cell. Use Excel to add a table formula.");

        var changed = new HashSet<CellAddress>();
        var textCountDelta = 0L;
        foreach (var (address, value) in edits.OrderBy(pair => pair.Key))
        {
            var previous = Value(address);
            if (exactNumbers?.Contains(address) == true ? previous == value : Equivalent(previous, value))
                continue;
            if (persist)
                textCountDelta += (value.Type == ExcelCellType.String ? 1 : 0) - (previous.Type == ExcelCellType.String ? 1 : 0);
            Write(address, value);
            changed.Add(address);
        }
        if (!persist)
            return changed;
        if (textCountDelta != 0)
            _package.AdjustTextStringCount(textCountDelta);
        ReapplyPlainAutoFilter(changed);
        foreach (var rowIndex in changed.Select(address => address.Row).Distinct())
        {
            var row = _rows[rowIndex];
            if (row.Cells.Count == 0 && row.Element.Attributes().All(attr => attr.Name.LocalName is "r" or "spans") &&
                !row.Element.Elements().Any())
            {
                row.Element.Remove();
                _rows.Remove(rowIndex);
                continue;
            }
            row.Element.SetAttributeValue("spans", row.Cells.Count == 0 ? null : $"{row.Cells.Keys[0]}:{row.Cells.Keys[^1]}");
        }
        if (changed.Count > 0)
            UpdateDimension();
        return changed;
    }

    internal void ApplyStyles(IReadOnlyDictionary<CellAddress, uint> edits)
    {
        var inserted = false;
        foreach (var (address, style) in edits.OrderBy(pair => pair.Key))
        {
            var cell = Find(address);
            if (cell is null)
            {
                cell = GetOrCreateCell(address, out var row);
                row.Element.SetAttributeValue("spans", $"{row.Cells.Keys[0]}:{row.Cells.Keys[^1]}");
                inserted = true;
            }
            cell.SetAttributeValue("s", style);
        }
        if (inserted)
            UpdateDimension();
    }

    private XElement GetOrCreateCell(CellAddress address, out Row row)
    {
        if (!_rows.TryGetValue(address.Row, out var existingRow))
        {
            var element = new XElement(S + "row", new XAttribute("r", address.Row));
            _rows.Add(address.Row, existingRow = new Row(element, []));
            var index = _rows.IndexOfKey(address.Row);
            if (index + 1 < _rows.Count)
                _rows.Values[index + 1].Element.AddBeforeSelf(element);
            else
                _data.Add(element);
        }
        row = existingRow;
        if (!row.Cells.TryGetValue(address.Column, out var cell))
        {
            cell = new XElement(S + "c", new XAttribute("r", address.ToString()));
            var style = Style(address, cell);
            if (style != 0)
                cell.SetAttributeValue("s", style);
            row.Cells.Add(address.Column, cell);
            var index = row.Cells.IndexOfKey(address.Column);
            if (index + 1 < row.Cells.Count)
                row.Cells.Values[index + 1].AddBeforeSelf(cell);
            else if (row.Element.Element(S + "extLst") is { } extension)
                extension.AddBeforeSelf(cell);
            else
                row.Element.Add(cell);
        }
        return cell;
    }

    private void Write(CellAddress address, ExcelCellValue value)
    {
        var cell = GetOrCreateCell(address, out var row);
        if (cell.Element(S + "f") is not null)
            _formulaCellCount--;
        cell.Elements().Where(element => element.Name == S + "v" || element.Name == S + "f" || element.Name == S + "is").Remove();
        cell.SetAttributeValue("t", null);
        switch (value.Type)
        {
            case ExcelCellType.Blank:
                if (!cell.HasElements && cell.Attributes().All(attr => attr.Name == "r"))
                {
                    cell.Remove();
                    row.Cells.Remove(address.Column);
                }
                break;
            case ExcelCellType.String:
                cell.SetAttributeValue("t", "inlineStr");
                cell.AddFirst(new XElement(S + "is", new XElement(S + "t",
                    new XAttribute(XNamespace.Xml + "space", "preserve"), EncodeString(value.RawValue!))));
                break;
            case ExcelCellType.Formula:
                cell.AddFirst(new XElement(S + "f", value.RawValue));
                _formulaCellCount++;
                break;
            case ExcelCellType.Boolean:
                cell.SetAttributeValue("t", "b");
                cell.AddFirst(new XElement(S + "v", BooleanValue(value.RawValue) ? "1" : "0"));
                break;
            case ExcelCellType.Number:
                cell.AddFirst(new XElement(S + "v", value.RawValue));
                break;
        }
    }

    private string ActualDimension()
    {
        var firstRow = 0;
        var lastRow = 0;
        var firstColumn = CellAddress.LastColumn;
        var lastColumn = 0;
        foreach (var (index, row) in _rows)
        {
            if (row.Cells.Count == 0)
                continue;
            if (firstRow == 0)
                firstRow = index;
            lastRow = index;
            firstColumn = Math.Min(firstColumn, row.Cells.Keys[0]);
            lastColumn = Math.Max(lastColumn, row.Cells.Keys[^1]);
        }
        if (firstRow == 0)
            return "A1";
        return new CellRange(new CellAddress(firstRow, firstColumn), new CellAddress(lastRow, lastColumn)).ToString();
    }

    private void UpdateDimension()
    {
        // Make implicit coordinates explicit before a row or column insertion changes their interpretation.
        if (_hasImplicitCoordinates)
        {
            foreach (var (rowIndex, row) in _rows)
            {
                if (row.Element.Attribute("r") is null)
                    row.Element.SetAttributeValue("r", rowIndex);
                foreach (var (column, cell) in row.Cells)
                    if (cell.Attribute("r") is null)
                        cell.SetAttributeValue("r", new CellAddress(rowIndex, column).ToString());
            }
            _hasImplicitCoordinates = false;
        }
        var dimension = _root.Element(S + "dimension");
        if (dimension is null)
        {
            dimension = new XElement(S + "dimension");
            if (_root.Element(S + "sheetPr") is { } properties)
                properties.AddAfterSelf(dimension);
            else
                _root.AddFirst(dimension);
        }
        dimension.SetAttributeValue("ref", ActualDimension());
    }

    internal bool StructureDiffers(ExcelWorksheet remote)
    {
        if (!StructuralMarkup().SequenceEqual(remote.StructuralMarkup()) ||
            _package.Date1904 != remote._package.Date1904 || _package.DefinedNames != remote._package.DefinedNames ||
            ColumnLayoutMoved(remote) || RowStyleMoved(remote))
            return true;

        // OOXML does not record the operation that produced a cell grid. Detect
        // identifiable values that moved as evidence of insertion, deletion or sorting.
        var movements = new Dictionary<ExcelCellValue, ValueMovement>();
        var styledBlankMovements = new Dictionary<string, ValueMovement>(StringComparer.Ordinal);
        // Keep raw formula matches and also look for references Excel adjusted during a shift.
        var formulaMovements = new Dictionary<ExcelCellValue, ValueMovement>();
        // A shift can adjust references that neither raw nor relative signatures match.
        var formulaChanges = new Dictionary<(bool IsRow, int Index, string Pattern, FormulaChange Change), FormulaPatterns>();
        long intactCharactersRemaining = MaxFormulaComparisonCharacters;
        long wildcardCharactersRemaining = MaxFormulaComparisonCharacters;
        foreach (var (row, data) in _rows)
        foreach (var (column, cell) in data.Cells)
        {
            var address = new CellAddress(row, column);
            var before = Value(cell, address);
            var remoteCell = remote.Find(address);
            var after = remote.Value(remoteCell, address);
            var beforeBlankStyle = ExplicitBlankStyle(cell, before);
            var afterBlankStyle = remote.ExplicitBlankStyle(remoteCell, after);
            if (beforeBlankStyle != afterBlankStyle && EffectiveStyle(address) != remote.EffectiveStyle(address))
                RecordStyledBlankMovement(beforeBlankStyle, afterBlankStyle, address);
            if (Equivalent(before, after))
                continue;

            var hadFormula = before.Type == ExcelCellType.Formula;
            var hasFormula = after.Type == ExcelCellType.Formula;
            if (hadFormula && HasAlignedFormulaChange(address, before, FormulaChange.Removed) ||
                hasFormula && HasAlignedFormulaChange(address, after, FormulaChange.Introduced))
                return true;

            RecordMovement(movements, before, after, address);
            if (hadFormula || hasFormula)
                RecordMovement(formulaMovements, RelativeFormula(before, address), RelativeFormula(after, address), address,
                    formulasOnly: true);
        }
        foreach (var (row, data) in remote._rows)
        foreach (var (column, cell) in data.Cells)
        {
            var address = new CellAddress(row, column);
            if (Find(address) is not null)
                continue;
            var after = remote.Value(cell, address);
            RecordStyledBlankMovement(null, remote.ExplicitBlankStyle(cell, after), address);
            var hasFormula = after.Type == ExcelCellType.Formula;
            if (hasFormula && HasAlignedFormulaChange(address, after, FormulaChange.Introduced))
                return true;

            RecordMovement(movements, ExcelCellValue.Blank, after, address);
            if (hasFormula)
                RecordMovement(formulaMovements, ExcelCellValue.Blank, RelativeFormula(after, address), address);
        }

        return HasMovement(movements.Values) || HasMovement(formulaMovements.Values) || HasMovement(styledBlankMovements.Values);

        void RecordStyledBlankMovement(string? before, string? after, CellAddress address)
        {
            if (before == after)
                return;
            // Styling or unstyling one blank is common. Require corroborating movements.
            if (before is not null)
            {
                _package.Charge(48);
                FindMovement(styledBlankMovements, before, before.Length).Removed.Add(new Occurrence(address, false));
            }
            if (after is not null)
            {
                _package.Charge(48);
                FindMovement(styledBlankMovements, after, after.Length).Added.Add(new Occurrence(address, false));
            }
        }

        bool HasAlignedFormulaChange(CellAddress address, ExcelCellValue formula, FormulaChange change)
        {
            var relaxed = ExcelFormula.ReferencePattern(formula.RawValue!);
            var rowPattern = ExcelFormula.ReferencePattern(formula.RawValue!, fixedRow: true);
            var columnPattern = ExcelFormula.ReferencePattern(formula.RawValue!, fixedRow: false);
            var broken = ExcelFormula.HasBrokenReference(rowPattern);
            var opposite = change == FormulaChange.Introduced ? FormulaChange.Removed : FormulaChange.Introduced;
            return OnAxis(true, address.Row, address.Column, rowPattern, columnPattern) ||
                   OnAxis(false, address.Column, address.Row, columnPattern, rowPattern);

            bool OnAxis(bool isRow, int index, int position, string fixedPattern, string movingPattern)
            {
                var movement = new FormulaPosition(movingPattern, position);
                if (formulaChanges.TryGetValue((isRow, index, relaxed, opposite), out var previous) &&
                    ((broken ? MatchesFixedPatterns(previous.Intact, fixedPattern, movement) :
                        previous.Intact.TryGetValue(fixedPattern, out var intact) && MatchesPositions(intact, movement)) ||
                        MatchesFixedPatterns(previous.Broken, fixedPattern, movement)))
                    return true;

                var key = (isRow, index, relaxed, change);
                if (!formulaChanges.TryGetValue(key, out var patterns))
                {
                    _package.Charge(192L + relaxed.Length * 2L);
                    formulaChanges.Add(key, patterns = new());
                }
                var byFixedPattern = broken ? patterns.Broken : patterns.Intact;
                if (!byFixedPattern.TryGetValue(fixedPattern, out var positions))
                {
                    _package.Charge(128L + fixedPattern.Length * 2L);
                    byFixedPattern.Add(fixedPattern, positions = []);
                }
                _package.Charge(64L + movingPattern.Length * 2L);
                positions.Add(movement);
                return false;
            }
        }

        bool MatchesFixedPatterns(Dictionary<string, List<FormulaPosition>> alternatives, string pattern,
            FormulaPosition position)
        {
            foreach (var (candidate, positions) in alternatives)
            {
                ChargeFormulaComparison(pattern.Length, broken: true);
                if (ExcelFormula.CompatibleReferences(pattern, candidate) && MatchesPositions(positions, position, broken: true))
                    return true;
            }
            return false;
        }

        bool MatchesPositions(List<FormulaPosition> alternatives, FormulaPosition position, bool broken = false)
        {
            foreach (var candidate in alternatives)
            {
                if (candidate.Index == position.Index)
                    continue;
                ChargeFormulaComparison(position.Pattern.Length, broken);
                if (ExcelFormula.CompatibleReferences(position.Pattern, candidate.Pattern, candidate.Index - position.Index))
                    return true;
            }
            return false;
        }

        void ChargeFormulaComparison(int length, bool broken)
        {
            ref var remaining = ref (broken ? ref wildcardCharactersRemaining : ref intactCharactersRemaining);
            remaining -= length;
            if (remaining < 0)
                throw new InvalidDataException(broken ? "Worksheet merge exceeds the broken-reference comparison limit." :
                    "Worksheet merge exceeds the formula movement comparison limit.");
        }
    }

    private string? ExplicitBlankStyle(XElement? cell, ExcelCellValue value)
    {
        if (value.Type != ExcelCellType.Blank || (uint?)cell?.Attribute("s") is not { } index || index == 0)
            return null;
        var signature = _package.Styles.Signature(index);
        return signature != _package.Styles.Signature(0) ? signature : null;
    }

    private enum FormulaChange { Introduced, Removed }
    private readonly record struct FormulaPosition(string Pattern, int Index);

    private sealed class FormulaPatterns
    {
        internal Dictionary<string, List<FormulaPosition>> Intact { get; } = new(StringComparer.Ordinal);
        internal Dictionary<string, List<FormulaPosition>> Broken { get; } = new(StringComparer.Ordinal);
    }

    private static ExcelCellValue RelativeFormula(ExcelCellValue value, CellAddress address) =>
        value.Type == ExcelCellType.Formula
            ? value with { RawValue = ExcelFormula.RelativeSignature(value.RawValue!, address) } : value;

    private void RecordMovement(Dictionary<ExcelCellValue, ValueMovement> movements, ExcelCellValue before,
        ExcelCellValue after, CellAddress address, bool formulasOnly = false)
    {
        if (Equivalent(before, after))
            return;
        var source = !formulasOnly || before.Type == ExcelCellType.Formula ? FindValueMovement(movements, before) : null;
        var destination = !formulasOnly || after.Type == ExcelCellType.Formula ? FindValueMovement(movements, after) : null;
        if (source is not null)
        {
            _package.Charge(48);
            source.Removed.Add(new Occurrence(address, after.Type == ExcelCellType.Blank));
        }
        if (destination is not null)
        {
            _package.Charge(48);
            destination.Added.Add(new Occurrence(address, before.Type == ExcelCellType.Blank));
        }
        if (source is null || destination is null || source == destination)
            return;
        if (source.Replacements is null)
        {
            _package.Charge(64);
            source.Replacements = [];
        }
        _package.Charge(16);
        source.Replacements.Add(destination);
        destination.IncomingReplacements++;
    }

    private bool HasMovement(ICollection<ValueMovement> movements)
    {
        var offsets = new HashSet<(int Row, int Column)>();
        foreach (var movement in movements)
        {
            var source = movement.Removed;
            var destination = movement.Added;
            if (source.Count == 0 || destination.Count == 0)
                continue;
            // An occurrence at a cleared or newly filled cell can reveal a shift
            // even when another occurrence of the same value was overwritten.
            if (HasAlignedBlankEndpoint(source, destination) || HasAlignedBlankEndpoint(destination, source))
                return true;

            // Moving across both axes needs a second occurrence with the same displacement.
            var from = source.First;
            var to = destination.First;
            var offset = (to.Row - from.Row, to.Column - from.Column);
            if (!offsets.Add(offset) || (source.Count > 1 && destination.Count > 1 &&
                offset == (destination.Last.Row - source.Last.Row, destination.Last.Column - source.Last.Column)))
                return true;
        }
        return HasReplacementCycle(movements);
    }

    private bool HasAlignedBlankEndpoint(Occurrences endpoints, Occurrences other)
    {
        if (!endpoints.HasBlank)
            return false;
        if (endpoints.Count == 1)
            return other.AlignedWith(endpoints.First, requireBlank: false);
        if (other.Count == 1)
            return endpoints.AlignedWith(other.First, requireBlank: true);

        _package.Charge(64L + 64L * endpoints.Count);
        var rows = new HashSet<int>();
        var columns = new HashSet<int>();
        foreach (var endpoint in endpoints.Items)
            if (endpoint.OtherIsBlank)
            {
                rows.Add(endpoint.Address.Row);
                columns.Add(endpoint.Address.Column);
            }
        return other.Items.Any(item => rows.Contains(item.Address.Row) || columns.Contains(item.Address.Column));
    }

    private static bool HasReplacementCycle(ICollection<ValueMovement> movements)
    {
        // Follow replacements by value. A sort can close a cycle even if
        // some cells stayed in place or other changes occurred alongside it.
        var ready = new Queue<ValueMovement>();
        foreach (var movement in movements)
            if (movement.IncomingReplacements == 0)
                ready.Enqueue(movement);

        var remaining = movements.Count;
        while (ready.TryDequeue(out var movement))
        {
            remaining--;
            if (movement.Replacements is not { } replacements)
                continue;
            foreach (var replacement in replacements)
                if (--replacement.IncomingReplacements == 0)
                    ready.Enqueue(replacement);
        }
        return remaining > 0;
    }

    private sealed class ValueMovement
    {
        internal Occurrences Removed;
        internal Occurrences Added;
        internal List<ValueMovement>? Replacements;
        internal int IncomingReplacements;
    }

    private readonly record struct Occurrence(CellAddress Address, bool OtherIsBlank);

    private struct Occurrences
    {
        private Occurrence _first;
        private List<Occurrence>? _additional;
        internal CellAddress First { get; private set; }
        internal CellAddress Last { get; private set; }
        internal int Count { get; private set; }
        internal bool HasBlank { get; private set; }

        internal void Add(Occurrence occurrence)
        {
            var address = occurrence.Address;
            if (Count == 0)
                _first = occurrence;
            else
                (_additional ??= []).Add(occurrence);
            if (Count == 0 || address.CompareTo(First) < 0)
                First = address;
            if (Count == 0 || address.CompareTo(Last) > 0)
                Last = address;
            Count++;
            HasBlank |= occurrence.OtherIsBlank;
        }

        internal IEnumerable<Occurrence> Items
        {
            get
            {
                yield return _first;
                if (_additional is not null)
                    foreach (var occurrence in _additional)
                        yield return occurrence;
            }
        }

        internal bool AlignedWith(CellAddress address, bool requireBlank) =>
            Items.Any(item => (!requireBlank || item.OtherIsBlank) &&
                (item.Address.Row == address.Row || item.Address.Column == address.Column));
    }

    private ValueMovement? FindValueMovement(Dictionary<ExcelCellValue, ValueMovement> values, ExcelCellValue value)
    {
        if (value.Type == ExcelCellType.Blank)
            return null;
        if (value.Type == ExcelCellType.Number &&
            double.TryParse(value.RawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            value = ExcelCellValue.Number(number == 0 ? 0 : number);
        else if (value.Type == ExcelCellType.Boolean)
            value = ExcelCellValue.Boolean(BooleanValue(value.RawValue));
        return FindMovement(values, value, value.RawValue?.Length ?? 0);
    }

    private ValueMovement FindMovement<TKey>(Dictionary<TKey, ValueMovement> values, TKey value, int textLength)
        where TKey : notnull
    {
        if (values.TryGetValue(value, out var movement))
            return movement;

        _package.Charge(144L + textLength * 2L);
        movement = new ValueMovement();
        values.Add(value, movement);
        return movement;
    }

    private bool RowStyleMoved(ExcelWorksheet remote)
    {
        var before = RowStyles();
        var after = remote.RowStyles();
        if (before.Keys.ToHashSet().SetEquals(after.Keys))
            return false;

        return HasMovedStyle(before, after, _rows, remote._rows) ||
            HasMovedStyle(after, before, remote._rows, _rows);

        static bool HasMovedStyle(Dictionary<int, string> source, Dictionary<int, string> destination,
            SortedList<int, Row> sourceRows, SortedList<int, Row> destinationRows)
        {
            var changedStyles = destination.Where(row => source.GetValueOrDefault(row.Key) != row.Value)
                .Select(row => row.Value).ToHashSet(StringComparer.Ordinal);
            foreach (var (index, style) in source)
            {
                if (destination.GetValueOrDefault(index) == style || !changedStyles.Contains(style))
                    continue;
                if (!destinationRows.ContainsKey(index))
                    return true;

                // A one-row shift can leave both style endpoints occupied.
                // The row just below the source must disappear or, in reverse, appear.
                if (destination.GetValueOrDefault(index - 1) == style &&
                    source.GetValueOrDefault(index - 1) != style && sourceRows.ContainsKey(index - 1) &&
                    sourceRows.ContainsKey(index + 1) && !destinationRows.ContainsKey(index + 1))
                    return true;
            }
            return false;
        }
    }

    private Dictionary<int, string> RowStyles()
    {
        var styles = new Dictionary<int, string>();
        var defaultStyle = _package.Styles.Signature(0);
        bool hasStyledColumn = _columns.Any(column => _package.Styles.Signature(column.Style) != defaultStyle);
        foreach (var (index, row) in _rows)
        {
            if (CustomRowStyle(row) is not { } style)
                continue;
            var signature = _package.Styles.Signature(style);
            if (signature == defaultStyle && !hasStyledColumn)
                continue;
            _package.Charge(64);
            styles.Add(index, signature);
        }
        return styles;
    }

    private static uint? CustomRowStyle(Row row) => IsTrue(row.Element.Attribute("customFormat"))
        ? (uint?)row.Element.Attribute("s") ?? 0 : null;

    private bool ColumnLayoutMoved(ExcelWorksheet remote)
    {
        var before = ColumnLayouts().ToHashSet();
        var after = remote.ColumnLayouts().ToHashSet();
        var beforeCoverage = ColumnCoverage(before).ToArray();
        var afterCoverage = ColumnCoverage(after).ToArray();
        if (beforeCoverage.SequenceEqual(afterCoverage))
            return false;

        // A matching old and new layout is evidence of movement only when at
        // least one candidate range intersects changed column coverage.
        _package.Charge((CellAddress.LastColumn + 2L) * sizeof(int));
        var coverageChanges = new int[CellAddress.LastColumn + 2];
        foreach (var (min, max) in beforeCoverage)
        {
            coverageChanges[min]++;
            coverageChanges[max + 1]--;
        }
        foreach (var (min, max) in afterCoverage)
        {
            coverageChanges[min]--;
            coverageChanges[max + 1]++;
        }
        int coverage = 0, changedColumns = 0;
        for (int column = 1; column <= CellAddress.LastColumn; column++)
        {
            coverage += coverageChanges[column];
            if (coverage != 0)
                changedColumns++;
            coverageChanges[column] = changedColumns;
        }

        var removed = before.Except(after).ToArray();
        var added = after.Except(before).ToArray();
        return MatchesChangedCoverage(removed, added) || MatchesChangedCoverage(added, removed);

        bool MatchesChangedCoverage(IEnumerable<(int Min, int Max, string Signature)> endpoints,
            IEnumerable<(int Min, int Max, string Signature)> other)
        {
            var signatures = endpoints.Where(range => coverageChanges[range.Max] != coverageChanges[range.Min - 1])
                .Select(range => range.Signature).ToHashSet(StringComparer.Ordinal);
            return other.Any(range => signatures.Contains(range.Signature));
        }
    }

    private static IEnumerable<(int Min, int Max)> ColumnCoverage(IEnumerable<(int Min, int Max, string Signature)> ranges)
    {
        int min = 0, max = 0;
        foreach (var range in ranges.OrderBy(range => range.Min))
        {
            if (range.Min > max + 1 || min == 0)
            {
                if (min != 0)
                    yield return (min, max);
                min = range.Min;
            }
            max = Math.Max(max, range.Max);
        }
        if (min != 0)
            yield return (min, max);
    }

    private IEnumerable<(int Min, int Max, string Signature)> ColumnLayouts()
    {
        foreach (var column in _root.Elements(S + "cols").SelectMany(cols => cols.Elements(S + "col")))
        {
            var min = (int?)column.Attribute("min") ?? 0;
            var max = (int?)column.Attribute("max") ?? 0;
            if (min < 1 || max < min || max > CellAddress.LastColumn)
                continue;
            var properties = new XElement(column);
            properties.Attribute("min")?.Remove();
            properties.Attribute("max")?.Remove();
            var style = _package.Styles.Signature((uint?)column.Attribute("style") ?? 0);
            properties.SetAttributeValue("style", style == _package.Styles.Signature(0) ? null : style);
            if (!properties.HasElements && !properties.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration))
                continue;
            _package.Charge(256);
            yield return (min, max, ExcelStyles.Signature(properties));
        }
    }

    private IEnumerable<string> StructuralMarkup()
    {
        foreach (var element in _root.Elements())
            if (element.Name.Namespace == S && element.Name.LocalName is
                "sheetProtection" or "protectedRanges" or "mergeCells" or "autoFilter" or "sortState" or
                "rowBreaks" or "colBreaks" or "dataValidations" or "conditionalFormatting" or "hyperlinks")
                yield return ExcelStyles.Signature(element);

        foreach (var range in _formulaRanges)
            yield return $"{range.Type}:{range.Range}";
        foreach (var table in _package.Tables(_root, _part))
            yield return ExcelStyles.Signature(table);
        foreach (var (index, row) in _rows)
            foreach (var attribute in row.Element.Attributes()
                .Where(attribute => attribute.Name.Namespace == XNamespace.None &&
                    attribute.Name.LocalName is "ht" or "customHeight" or "hidden" or "outlineLevel" or "collapsed")
                .OrderBy(attribute => attribute.Name.LocalName, StringComparer.Ordinal))
                yield return $"row:{index}:{attribute.Name}={attribute.Value}";
        if ((string?)_root.Element(S + "dimension")?.Attribute("ref") is { } declared &&
            CellRange.Parse(declared).ToString() != ActualDimension())
            yield return "dimension:" + CellRange.Parse(declared);
    }

}
