using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Client.Excel;

internal sealed class ExcelMemoryBudget(long limit)
{
    private long _remaining = limit;

    internal void Charge(long bytes)
    {
        if (bytes > _remaining)
            throw new InvalidDataException("The workbook exceeds the Excel session memory budget.");
        _remaining -= bytes;
    }
}

internal sealed class ExcelPackage : IDisposable
{
    internal static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XName RevisionUid = XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
    private static readonly XName TableColumnUid = XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string RootRelationships = "_rels/.rels";
    private const string ContentTypes = "[Content_Types].xml";
    private const string WorkbookContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private readonly RawExcelZip _zip;
    private readonly ExcelMemoryBudget _budget;
    private readonly ExcelWorkbookLimits _limits;
    private readonly Dictionary<string, XDocument> _loaded = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, XDocument> _changes = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _removed = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<uint, ExcelWorksheet> _worksheets = [];
    private readonly Dictionary<uint, string?> _sheetUids = [];
    private readonly Dictionary<uint, (ExcelSheet Sheet, string Path, bool IsWorksheet, string? State)> _sheets = [];
    private readonly string _workbookPart;
    private readonly string _workbookRelationships;
    private readonly bool _requireStandardWorkbook;
    private readonly XElement _sheetList;
    private readonly XElement _relationships;
    private Dictionary<string, (uint SheetId, XElement Table, CellRange Range)>? _tablesByName;
    private Dictionary<XElement, HashSet<string>>? _tableColumnNames;
    private ExcelStyles? _styles;
    private string? _themeSignature;
    private (XElement Markup, string Text)[]? _strings;

    internal ExcelPackage(byte[] bytes, ExcelWorkbookLimits limits, ExcelMemoryBudget budget,
        bool requireStandardWorkbook = false)
    {
        _limits = limits;
        _budget = budget;
        _requireStandardWorkbook = requireStandardWorkbook;
        if (bytes.LongLength > limits.MaxPackageBytes)
            throw new InvalidDataException("The workbook exceeds the package size limit.");

        _zip = new RawExcelZip(bytes, limits.MaxExpandedBytes, budget, limits.MaxPartBytes, limits.MaxEntries);
        try
        {
            _workbookPart = requireStandardWorkbook ? FindStandardWorkbookPart() : "xl/workbook.xml";
            _workbookRelationships = RelationshipsPath(_workbookPart);
            var workbook = Root(_workbookPart, S + "workbook");
            _relationships = Root(_workbookRelationships, P + "Relationships");
            if (requireStandardWorkbook)
            {
                var ids = new HashSet<string>(StringComparer.Ordinal);
                foreach (var relationship in _relationships.Elements(P + "Relationship"))
                    if (Required(relationship, "Id") is not { Length: > 0 } id || !ids.Add(id))
                        throw new InvalidDataException("A workbook relationship has a missing or duplicate ID.");
            }
            _sheetList = workbook.Element(S + "sheets")
                ?? throw new InvalidDataException("The workbook has no sheet list.");
            Date1904 = IsTrue(workbook.Element(S + "workbookPr")?.Attribute("date1904"));
            foreach (var sheet in _sheetList.Elements(S + "sheet"))
            {
                var name = Required(sheet, "name");
                var id = (uint?)sheet.Attribute("sheetId") ?? 0;
                var relationship = Relationship(_relationships, Required(sheet, R + "id"));
                var isWorksheet = (string?)relationship.Attribute("Type") == R.NamespaceName + "/worksheet";
                var path = requireStandardWorkbook && !isWorksheet ? "" : ResolvePart(_workbookPart, relationship);
                var state = (string?)sheet.Attribute("state");
                if (id == 0 || !_sheets.TryAdd(id, (new ExcelSheet(id, name), path, isWorksheet, state)))
                    throw new InvalidDataException("The workbook contains an invalid or duplicate sheetId.");
            }
        }
        catch
        {
            _zip.Dispose();
            throw;
        }
    }

    internal bool Date1904 { get; }
    internal string DefinedNames => _sheetList.Parent?.Element(S + "definedNames") is { } names
        ? ExcelStyles.Signature(names) : "";
    internal IReadOnlyList<ExcelSheet> ListSheets() => _sheets.Values.Select(entry => entry.Sheet).ToArray();
    internal IReadOnlyList<ExcelSheet> VisibleWorksheets(int maxSheets)
    {
        if (_sheets.Count == 0 || _sheets.Count > maxSheets)
            throw new InvalidDataException($"The workbook must contain between 1 and {maxSheets} sheets.");
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var visible = new List<ExcelSheet>();
        foreach (var (sheet, path, isWorksheet, state) in _sheets.Values)
        {
            if (string.IsNullOrWhiteSpace(sheet.Name) || sheet.Name.Length > 31 || !names.Add(sheet.Name) ||
                state is not (null or "visible" or "hidden" or "veryHidden") || isWorksheet && !paths.Add(path))
                throw new InvalidDataException("The workbook contains an invalid worksheet entry.");
            if (isWorksheet && (state is null or "visible"))
                visible.Add(sheet);
        }
        if (visible.Count == 0)
            throw new InvalidDataException("The workbook has no visible worksheets the browser can open.");
        return visible;
    }

    internal bool BlocksPlainEdits()
    {
        var workbook = _sheetList.Parent!;
        return workbook.Element(S + "workbookProtection") is not null ||
            workbook.Element(S + "fileSharing")?.Attributes().Any(attribute => attribute.Name.LocalName != "userName") == true ||
            _zip.ContainsPathPrefix("_xmlsignatures/") ||
            Root(RootRelationships, P + "Relationships").Elements(P + "Relationship").Any(relationship =>
                (string?)relationship.Attribute("Type") == P.NamespaceName + "/digital-signature/origin") ||
            _relationships.Elements(P + "Relationship").Any(relationship =>
                (string?)relationship.Attribute("Type") == R.NamespaceName + "/revisionHeaders");
    }

    internal bool CalculationIncomplete =>
        (string?)_sheetList.Parent?.Element(S + "calcPr")?.Attribute("calcCompleted") is "0" or "false";

    internal bool HasStructuredDataRelationships(string part)
    {
        var relationships = RelationshipsPath(part);
        return _zip.Contains(relationships) &&
            Root(relationships, P + "Relationships").Elements(P + "Relationship").Any(relationship =>
                (string?)relationship.Attribute("Type") is
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" or
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" or
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table");
    }

    internal bool HasSheet(uint id) => _sheets.ContainsKey(id);
    internal string SheetPath(uint id) => _sheets[id].Path;
    internal bool IsWorksheet(uint id) => _sheets[id].IsWorksheet;
    internal string? SheetUid(uint id)
    {
        var path = SheetPath(id);
        if (_loaded.TryGetValue(path, out var document))
            return (string?)document.Root?.Attribute(RevisionUid);
        if (!_sheetUids.TryGetValue(id, out var uid))
        {
            uid = _zip.ReadRootAttribute(path, RevisionUid);
            Charge(64L + (uid?.Length ?? 0) * 2L);
            _sheetUids.Add(id, uid);
        }
        return uid;
    }

    internal ExcelStyles Styles => _styles ??= new ExcelStyles(OptionalWorkbookPart("styles") is { } part
        ? Root(part, S + "styleSheet") : null, ThemeSignature);

    private string ThemeSignature() => _themeSignature ??= OptionalWorkbookPart("theme") is { } part
        ? ExcelStyles.Signature(Root(part, XName.Get("theme", "http://schemas.openxmlformats.org/drawingml/2006/main")))
        : "";

    internal ExcelWorksheet Sheet(uint id)
    {
        if (!_sheets.TryGetValue(id, out var sheet))
            throw new ArgumentException($"Sheet ID {id} is absent from the workbook.", nameof(id));
        if (!_worksheets.TryGetValue(id, out var worksheet))
        {
            var root = Root(sheet.Path, S + "worksheet");
            _worksheets.Add(id, worksheet = new ExcelWorksheet(this, root, sheet.Path));
        }
        return worksheet;
    }

    internal (XElement Markup, string Text) SharedString(string index)
    {
        if (_strings is null)
        {
            _strings = Root(SharedStringsPart(), S + "sst").Elements(S + "si").Select(element =>
            {
                var text = ReadString(element);
                Charge(16 + text.Length * 2L);
                return (element, text);
            }).ToArray();
        }
        if (!int.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out var offset) ||
            offset >= _strings.Length)
            throw new InvalidDataException("A cell references an invalid shared string index.");
        return _strings[offset];
    }

    private string SharedStringsPart() => OptionalWorkbookPart("sharedStrings")
        ?? throw new InvalidDataException("A cell references a missing shared string table.");

    internal void AdjustTextStringCount(long delta)
    {
        if (OptionalWorkbookPart("sharedStrings") is not { } part)
            return;
        var table = Root(part, S + "sst");
        var count = (string?)table.Attribute("count");
        if (count is null && table.Attribute("uniqueCount") is null)
            return;

        // Count is the number of text strings in the workbook, including inline cells.
        if (uint.TryParse(count, NumberStyles.Integer, CultureInfo.InvariantCulture, out var previous) &&
            previous + delta is >= 0 and <= uint.MaxValue)
        {
            table.SetAttributeValue("count", previous + delta);
            // Keep all items so references in other cells keep their indices.
            table.SetAttributeValue("uniqueCount", table.Elements(S + "si").Count());
        }
        else
        {
            // The optional attributes must be paired. Omit both if the delta cannot produce a count.
            table.SetAttributeValue("count", null);
            table.SetAttributeValue("uniqueCount", null);
        }
        MarkChanged(part);
    }

    internal static string ReadString(XElement value) => string.Concat(value.Elements()
        .Where(element => element.Name == S + "t" || element.Name == S + "r")
        .Select(element => DecodeString(element.Name == S + "t" ? element.Value : element.Element(S + "t")?.Value ?? "")));

    internal static IEnumerable<(int Offset, string? Properties)> StringFormatting(XElement? value)
    {
        if (value is null)
            yield break;

        var offset = value.Element(S + "t") is { } plain ? DecodeString(plain.Value).Length : 0;
        string? previous = null;
        // Compare where the formatting changes so equivalent runs can be split or joined.
        foreach (var run in value.Elements(S + "r"))
        {
            var text = run.Element(S + "t");
            if (text is null || text.Value.Length == 0)
                continue;
            var properties = run.Element(S + "rPr") is { HasElements: true } format
                ? ExcelStyles.Signature(format) : null;
            if (properties != previous)
                yield return (offset, properties);
            previous = properties;
            offset += DecodeString(text.Value).Length;
        }
    }

    internal void MarkSheetChanged(uint sheetId) => MarkChanged(_sheets[sheetId].Path);

    internal void RequestRecalculation()
    {
        var workbook = Root(_workbookPart, S + "workbook");
        var calculation = workbook.Element(S + "calcPr");
        if (calculation is null)
        {
            calculation = new XElement(S + "calcPr");
            var preceding = workbook.Element(S + "definedNames") ?? workbook.Element(S + "externalReferences")
                ?? workbook.Element(S + "functionGroups") ?? _sheetList;
            preceding.AddAfterSelf(calculation);
        }
        else if (IsTrue(calculation.Attribute("fullCalcOnLoad")) &&
            (string?)calculation.Attribute("calcCompleted") is "0" or "false")
        {
            return;
        }

        calculation.SetAttributeValue("fullCalcOnLoad", true);
        calculation.SetAttributeValue("calcCompleted", false);
        MarkChanged(_workbookPart);
    }

    internal uint AddSheet(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 31 || name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 ||
            name.Any(char.IsControl) || name.StartsWith('\'') || name.EndsWith('\'') ||
            name.Equals("History", StringComparison.OrdinalIgnoreCase) ||
            _sheets.Values.Any(entry => entry.Sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("The sheet name is invalid or already in use.", nameof(name));
        XmlConvert.VerifyXmlChars(name);
        if (IsTrue(_sheetList.Parent?.Element(S + "workbookProtection")?.Attribute("lockStructure")))
            throw new InvalidOperationException("The workbook structure is protected.");

        uint id = _sheets.Count == 0 ? 1 : checked(_sheets.Keys.Max() + 1);
        var relationshipId = $"rIdSheet{id}";
        while (_relationships.Elements().Any(r => (string?)r.Attribute("Id") == relationshipId))
            relationshipId += "_";
        var path = $"xl/worksheets/sheet{id}.xml";
        while (_zip.Contains(path) || _changes.ContainsKey(path))
            path = path.Insert(path.Length - 4, "_");
        _sheetList.Add(new XElement(S + "sheet", new XAttribute("name", name), new XAttribute("sheetId", id),
            new XAttribute(R + "id", relationshipId)));
        _relationships.Add(new XElement(P + "Relationship", new XAttribute("Id", relationshipId),
            new XAttribute("Type", R.NamespaceName + "/worksheet"), new XAttribute("Target", path[3..])));
        var types = Root(ContentTypes, Ct + "Types");
        types.Add(new XElement(Ct + "Override", new XAttribute("PartName", "/" + path),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
        _changes.Add(path, new XDocument(new XElement(S + "worksheet",
            new XElement(S + "dimension", new XAttribute("ref", "A1")), new XElement(S + "sheetData"))));
        _sheets.Add(id, (new ExcelSheet(id, name), path, true, null));
        MarkChanged(_workbookPart);
        MarkChanged(_workbookRelationships);
        MarkChanged(ContentTypes);
        return id;
    }

    internal void PruneCalculationChain(uint sheetId, HashSet<CellAddress> changed)
    {
        if (changed.Count == 0 || FindWorkbookRelationship("calcChain") is not { } relationship)
            return;
        var path = ResolvePart(_workbookPart, relationship);
        var chain = Root(path, S + "calcChain");
        uint? originalSheet = null;
        uint? writtenSheet = null;
        var modified = false;
        foreach (var cell in chain.Elements(S + "c").ToArray())
        {
            var explicitSheet = (uint?)cell.Attribute("i");
            originalSheet = explicitSheet ?? originalSheet
                ?? throw new InvalidDataException("The calculation chain is missing its first sheet ID.");
            if (originalSheet == sheetId && changed.Contains(CellAddress.Parse(Required(cell, "r"))))
            {
                cell.Remove();
                modified = true;
                continue;
            }
            if (explicitSheet is null && writtenSheet != originalSheet)
                cell.SetAttributeValue("i", originalSheet);
            writtenSheet = originalSheet;
        }
        if (!modified)
            return;
        if (chain.Elements(S + "c").Any())
        {
            MarkChanged(path);
            return;
        }

        // The chain schema requires at least one cell. Remove its package registrations
        // only when all its original entries have been pruned.
        _removed.Add(path);
        relationship.Remove();
        MarkChanged(_workbookRelationships);
        var types = Root(ContentTypes, Ct + "Types");
        types.Elements(Ct + "Override").Where(entry =>
            string.Equals((string?)entry.Attribute("PartName"), "/" + path, StringComparison.OrdinalIgnoreCase)).Remove();
        MarkChanged(ContentTypes);
    }

    internal IEnumerable<XElement> Tables(XElement worksheet, string part)
    {
        var tableIds = worksheet.Element(S + "tableParts")?.Elements(S + "tablePart");
        if (tableIds is null)
            yield break;
        var rels = Root(RelationshipsPath(part), P + "Relationships");
        foreach (var table in tableIds)
            yield return Root(ResolvePart(part, Relationship(rels, Required(table, R + "id"))), S + "table");
    }

    internal string ValidateTableReference(uint sheetId, CellAddress address, string? name,
        string? firstColumn, string? lastColumn)
    {
        var tables = TablesByName();
        name ??= tables.SingleOrDefault(entry => entry.Value.SheetId == sheetId && entry.Value.Range.Contains(address)).Key
            ?? throw new ArgumentException($"Cell {address} must belong to a table to use an unqualified structured reference.");
        if (!tables.TryGetValue(name, out var binding))
            throw new ArgumentException($"The formula in cell {address} references unknown table '{name}'.");
        if (firstColumn is null)
            return name;

        _tableColumnNames ??= [];
        if (!_tableColumnNames.TryGetValue(binding.Table, out var columns))
        {
            columns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var column in TableColumns(binding.Table))
            {
                var columnName = DecodeString(Required(column, "name"));
                Charge(64L + columnName.Length * 2L);
                columns.Add(columnName);
            }
            _tableColumnNames.Add(binding.Table, columns);
        }
        var missing = !columns.Contains(firstColumn) ? firstColumn :
            lastColumn is not null && !columns.Contains(lastColumn) ? lastColumn : null;
        if (missing is not null)
            throw new ArgumentException($"The formula in cell {address} references unknown column '{missing}' in table '{name}'.");
        return name;
    }

    internal bool TableBindingDiffers(ExcelPackage current, string name)
    {
        var before = TablesByName().GetValueOrDefault(name);
        var after = current.TablesByName().GetValueOrDefault(name);
        if (before.Table is null || after.Table is null)
            return before.Table != after.Table;

        // Relationship IDs and part paths can be reassigned when a workbook is repacked.
        return before.SheetId != after.SheetId || !SameText(SheetUid(before.SheetId), current.SheetUid(after.SheetId)) ||
            !SameIdentity(before.Table, after.Table, RevisionUid) ||
            before.Range != after.Range ||
            ((uint?)before.Table.Attribute("headerRowCount") ?? 1) != ((uint?)after.Table.Attribute("headerRowCount") ?? 1) ||
            ((uint?)before.Table.Attribute("totalsRowCount") ?? 0) != ((uint?)after.Table.Attribute("totalsRowCount") ?? 0) ||
            !TableColumns(before.Table).SequenceEqual(TableColumns(after.Table), EqualityComparer<XElement>.Create((left, right) =>
                left is not null && right is not null && SameIdentity(left, right, TableColumnUid) &&
                SameText((string?)left.Attribute("name"), (string?)right.Attribute("name"))));

        static bool SameIdentity(XElement left, XElement right, XName uid) =>
            (uint?)left.Attribute("id") == (uint?)right.Attribute("id") && SameText((string?)left.Attribute(uid), (string?)right.Attribute(uid));
        static bool SameText(string? left, string? right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
    }

    private static IEnumerable<XElement> TableColumns(XElement table) =>
        table.Element(S + "tableColumns")?.Elements(S + "tableColumn") ?? [];

    internal string? ExternalWorkbookTarget(uint index)
    {
        if (index is 0 or > int.MaxValue)
            return null;

        // Formula indices address the ordered list, independently of relationship IDs and part names.
        var reference = _sheetList.Parent?.Element(S + "externalReferences")?
            .Elements(S + "externalReference").ElementAtOrDefault((int)index - 1);
        if ((string?)reference?.Attribute(R + "id") is not { Length: > 0 } referenceId)
            return null;

        var relationship = _relationships.Elements(P + "Relationship").SingleOrDefault(rel =>
            (string?)rel.Attribute("Id") == referenceId);
        if (relationship is null || (string?)relationship.Attribute("Type") != R.NamespaceName + "/externalLink" ||
            (string?)relationship.Attribute("TargetMode") == "External" ||
            (string?)relationship.Attribute("Target") is not { Length: > 0 })
            return null;

        var part = ResolvePart(_workbookPart, relationship);
        if (!_zip.Contains(part))
            return null;
        var externalBook = Root(part, S + "externalLink").Element(S + "externalBook");
        var relationshipsPart = RelationshipsPath(part);
        if ((string?)externalBook?.Attribute(R + "id") is not { Length: > 0 } bookId || !_zip.Contains(relationshipsPart))
            return null;

        var path = Root(relationshipsPart, P + "Relationships").Elements(P + "Relationship").SingleOrDefault(rel =>
            (string?)rel.Attribute("Id") == bookId);
        // The target is package metadata. External workbooks are never opened here.
        return path is not null && (string?)path.Attribute("Type") == R.NamespaceName + "/externalLinkPath" &&
            (string?)path.Attribute("TargetMode") == "External" &&
            (string?)path.Attribute("Target") is { Length: > 0 } target ? target : null;
    }

    private Dictionary<string, (uint SheetId, XElement Table, CellRange Range)> TablesByName()
    {
        if (_tablesByName is not null)
            return _tablesByName;

        var tables = new Dictionary<string, (uint, XElement, CellRange)>(StringComparer.OrdinalIgnoreCase);
        foreach (var (id, (_, part, isWorksheet, _)) in _sheets)
        {
            if (!isWorksheet)
                continue;
            var relationshipsPart = RelationshipsPath(part);
            if (!_zip.Contains(relationshipsPart))
                continue;
            var relationships = Root(relationshipsPart, P + "Relationships");
            if (!relationships.Elements(P + "Relationship").Any(rel => (string?)rel.Attribute("Type") == R.NamespaceName + "/table"))
                continue;
            foreach (var table in Tables(Root(part, S + "worksheet"), part))
            {
                var name = Required(table, "displayName");
                Charge(112L + name.Length * 2L);
                if (!tables.TryAdd(name, (id, table, CellRange.Parse(Required(table, "ref")))))
                    throw new InvalidDataException("The workbook contains duplicate table names.");
            }
        }
        return _tablesByName = tables;
    }

    private static string RelationshipsPath(string part)
    {
        var separator = part.LastIndexOf('/');
        return part[..(separator + 1)] + "_rels/" + part[(separator + 1)..] + ".rels";
    }

    internal byte[] Save()
    {
        var workbook = Root(_workbookPart, S + "workbook");
        if (workbook.Element(RevisionUid.Namespace + "revisionPtr") is { } revisionPointer)
        {
            // MS-XLSX 2.4.72 reserves this runtime metadata for Excel.
            revisionPointer.Remove();
            MarkChanged(_workbookPart);
        }
        // Account for replacement ZIP, output stream growth and returned buffer.
        _budget.Charge(_zip.PackageBytes * 3L);
        foreach (var (path, document) in _changes)
        {
            var growthBound = document.Descendants().Sum(element =>
                24L + element.Name.LocalName.Length * 4 +
                element.Attributes().Sum(attribute => 12L + (attribute.Name.LocalName.Length + attribute.Value.Length) * 6L) +
                element.Nodes().OfType<XText>().Sum(text => text.Value.Length * 6L));
            _budget.Charge(growthBound * 3);
        }
        return _zip.Rewrite(_changes, _removed, _limits, _budget);
    }

    internal void Charge(long bytes) => _budget.Charge(bytes);

    private void MarkChanged(string path) => _changes.TryAdd(path, _loaded[path]);

    private XElement Root(string part, XName name)
    {
        if (!_loaded.TryGetValue(part, out var document))
        {
            document = _zip.ReadXml(part, _budget, _limits.MaxXmlDepth);
            _loaded.Add(part, document);
        }
        if (document.Root?.Name != name)
            throw new InvalidDataException($"'{part}' is not an OOXML {name.LocalName} part.");
        return document.Root;
    }

    private string? OptionalWorkbookPart(string type) =>
        FindWorkbookRelationship(type) is { } relationship ? ResolvePart(_workbookPart, relationship) : null;

    private XElement? FindWorkbookRelationship(string type) =>
        _relationships.Elements(P + "Relationship").SingleOrDefault(r =>
            (string?)r.Attribute("Type") == R.NamespaceName + "/" + type);

    private string FindStandardWorkbookPart()
    {
        var relationship = Root(RootRelationships, P + "Relationships").Elements(P + "Relationship")
            .SingleOrDefault(item => (string?)item.Attribute("Type") == R.NamespaceName + "/officeDocument")
            ?? throw new InvalidDataException("The workbook has no Office document relationship.");
        var path = ResolvePart("", relationship);
        var manifest = Root(ContentTypes, Ct + "Types");
        var type = manifest.Elements(Ct + "Override")
            .SingleOrDefault(item => (string?)item.Attribute("PartName") == "/" + path)
            ?? manifest.Elements(Ct + "Default").SingleOrDefault(item =>
                string.Equals((string?)item.Attribute("Extension"), Path.GetExtension(path).TrimStart('.'),
                    StringComparison.OrdinalIgnoreCase));
        if ((string?)type?.Attribute("ContentType") != WorkbookContentType)
            throw new InvalidDataException("Save the file as a standard .xlsx workbook before opening it in the browser.");
        return path;
    }

    private static XElement Relationship(XElement relationships, string id) =>
        relationships.Elements(P + "Relationship").SingleOrDefault(r => (string?)r.Attribute("Id") == id)
        ?? throw new InvalidDataException($"The workbook relationship '{id}' is missing.");

    private string ResolvePart(string source, XElement relationship)
    {
        var target = Required(relationship, "Target");
        if (_requireStandardWorkbook)
        {
            if (target.Length == 0 || target.IndexOfAny(['\\', ':', '%', '?', '#']) >= 0 ||
                target.Any(char.IsControl) || (string?)relationship.Attribute("TargetMode") is not (null or "Internal"))
                throw new InvalidDataException("An Excel part relationship has an invalid package target.");

            var absolute = target.StartsWith('/');
            var depth = absolute ? 0 : source.Count(character => character == '/');
            foreach (var segment in (absolute ? target[1..] : target).Split('/'))
            {
                if (segment is "" or "." || segment == ".." && depth == 0)
                    throw new InvalidDataException("An Excel part relationship has an invalid package target.");
                depth += segment == ".." ? -1 : 1;
            }
            if (depth == 0)
                throw new InvalidDataException("An Excel part relationship has an invalid package target.");
        }
        var origin = new Uri("https://package.invalid/" + source);
        if ((string?)relationship.Attribute("TargetMode") == "External" ||
            !Uri.TryCreate(origin, target, out var uri) || uri.Host != origin.Host ||
            uri.Scheme != origin.Scheme || uri.Query.Length > 0 || uri.Fragment.Length > 0)
            throw new InvalidDataException("An Excel part relationship has an invalid package target.");
        var path = uri.AbsolutePath.TrimStart('/');
        return _requireStandardWorkbook ? Uri.UnescapeDataString(path) : path;
    }

    internal static string Required(XElement element, XName name) => (string?)element.Attribute(name)
        ?? throw new InvalidDataException($"The {element.Name.LocalName} element has no {name.LocalName} attribute.");

    internal static bool IsTrue(XAttribute? value) => value?.Value is "1" or "true";

    internal static string DecodeString(string value) => DecodeEscapes.Replace(value,
        match => ((char)ushort.Parse(match.ValueSpan[2..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString());

    internal static string EncodeString(string value)
    {
        value = DecodeEscapes.Replace(value, match => "_x005F_" + match.Value[1..]);
        return InvalidStringXml.Replace(value, match => $"_x{(int)match.Value[0]:X4}_");
    }

    private static readonly System.Text.RegularExpressions.Regex DecodeEscapes = new(@"_x[0-9A-Fa-f]{4}_");
    private static readonly System.Text.RegularExpressions.Regex InvalidStringXml = new(@"[\u0000-\u0008\u000B\u000C\u000D-\u001F\uFFFE\uFFFF]");

    public void Dispose() => _zip.Dispose();
}
