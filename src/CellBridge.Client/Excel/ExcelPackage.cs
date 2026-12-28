using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Excel;

internal sealed class ExcelPackage : IDisposable
{
    internal static readonly XNamespace S = ExcelWorkbookPart.WorkbookNamespace;
    private static readonly XNamespace Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private static readonly XName RevisionUid = Revision + "uid";
    private static readonly XName RevisionPointer = Revision + "revisionPtr";
    private static readonly XNamespace Revision10 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10";
    private static readonly XNamespace MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XName TableColumnUid = XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string RootRelationships = ExcelWorkbookPart.RootRelationships;
    private const string ContentTypes = ExcelWorkbookPart.ContentTypes;
    internal const string CheckpointWorkbookPart = "xl/workbook.xml";
    private readonly RawOfficeZip _zip;
    private readonly PackageMemoryBudget _budget;
    private readonly ExcelWorkbookLimits _limits;
    private readonly CancellationToken _readCancellation;
    private readonly Dictionary<string, XDocument> _loaded = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, XDocument> _changes = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _removed = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<uint, ExcelWorksheet> _worksheets = [];
    private readonly Dictionary<uint, string?> _sheetUids = [];
    private readonly Dictionary<uint, (ExcelSheet Sheet, string Path, bool IsWorksheet, string? State, string RelationshipId)> _sheets = [];
    private readonly string _workbookPart;
    private readonly string _workbookRelationships;
    private readonly bool _requireStandardWorkbook;
    private readonly XElement _sheetList;
    private readonly XElement _relationships;
    private readonly RawOfficeZip.EditorInput? _editorInput;
    private System.IO.Packaging.Package? _typedPackageView;
    private Lazy<SpreadsheetDocument>? _typedDocument;
    private Dictionary<string, (uint SheetId, XElement Table, CellRange Range)>? _tablesByName;
    private Dictionary<XElement, HashSet<string>>? _tableColumnNames;
    private ExcelStyles? _styles;
    private string? _themeSignature;
    private (XElement Markup, string Text)[]? _strings;
    private Dictionary<string, int>? _incomingPartRelationships;
    private bool _indexedIncomingPartRelationships;
    private long _remainingOptionalLeafBytes = 4L * 1024 * 1024;

    internal ExcelPackage(byte[] bytes, ExcelWorkbookLimits limits, PackageMemoryBudget budget,
        bool requireStandardWorkbook = false)
        : this(new RawOfficeZip.Snapshot(bytes), limits, budget, requireStandardWorkbook, null)
    {
    }

    internal ExcelPackage(RawOfficeZip.EditorInput input, ExcelWorkbookLimits limits, PackageMemoryBudget budget,
        bool checkpointOnly = false, CancellationToken ct = default)
        : this(null, limits, budget, requireStandardWorkbook: true, input, checkpointOnly, ct)
    {
        _editorInput = input;
    }

    internal ExcelPackage(RawOfficeZip.Snapshot snapshot, ExcelWorkbookLimits limits, PackageMemoryBudget budget,
        bool requireStandardWorkbook = false)
        : this(snapshot, limits, budget, requireStandardWorkbook, null)
    {
    }

    private ExcelPackage(RawOfficeZip.Snapshot? snapshot, ExcelWorkbookLimits limits, PackageMemoryBudget budget,
        bool requireStandardWorkbook, RawOfficeZip.EditorInput? editorInput, bool checkpointOnly = false,
        CancellationToken ct = default)
    {
        _limits = limits;
        _budget = budget;
        _readCancellation = ct;
        _requireStandardWorkbook = requireStandardWorkbook;
        if ((editorInput?.Length ?? snapshot!.Length) > limits.MaxPackageBytes)
            throw new InvalidDataException("The workbook exceeds the package size limit.");

        _zip = editorInput is null
            ? snapshot!.Open(limits.PackageLimits, budget)
            : new RawOfficeZip(editorInput, limits.PackageLimits, budget);
        try
        {
            var format = DetectWorkbookFormat();
            _workbookPart = format.Path;
            MacroEnabled = format.Format?.MacroEnabled == true;
            if (checkpointOnly && (_workbookPart != CheckpointWorkbookPart || MacroEnabled))
                throw new NotSupportedException("The workbook is outside the collaboration checkpoint format.");
            if (MacroEnabled)
            {
                _macroReadOnly = OfficeMacroPackage.RequiresReadOnly(_zip.PartPaths, part => LoadPart(part).CreateReader());
            }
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
                var relationshipId = Required(sheet, R + "id");
                var relationship = Relationship(_relationships, relationshipId);
                var isWorksheet = (string?)relationship.Attribute("Type") == R.NamespaceName + "/worksheet";
                var path = requireStandardWorkbook && !isWorksheet ? "" : ResolvePart(_workbookPart, relationship);
                var state = (string?)sheet.Attribute("state");
                if (id == 0 || !_sheets.TryAdd(id, (new ExcelSheet(id, name), path, isWorksheet, state, relationshipId)))
                    throw new InvalidDataException("The workbook contains an invalid or duplicate sheetId.");
            }
        }
        catch
        {
            _zip.Dispose();
            throw;
        }

        (string Path, OfficeDocumentFormat? Format) DetectWorkbookFormat()
        {
            const string conventional = "xl/workbook.xml";
            if (requireStandardWorkbook || !_zip.Contains(conventional))
                return ExcelWorkbookPart.Find(part => LoadPart(part).CreateReader(), _readCancellation);
            if (!_zip.Contains(ContentTypes))
                return (conventional, null);
            using var manifest = LoadPart(ContentTypes).CreateReader();
            var (contentType, hasMacroMain, hasVba) =
                ExcelWorkbookPart.ReadContentTypeAsync(manifest, conventional, default).GetAwaiter().GetResult();
            var selected = OfficeDocumentFormat.ForMainContentType(contentType);
            if (!hasMacroMain && hasVba)
                throw new InvalidDataException("A macro-free workbook contains VBA part declarations.");
            return hasMacroMain
                ? ExcelWorkbookPart.Find(part => LoadPart(part).CreateReader())
                : (conventional, selected);
        }
    }

    internal bool Date1904 { get; }
    internal bool MacroEnabled { get; }
    private readonly bool _macroReadOnly;
    internal long PackageLength => _zip.PackageBytes;
    internal XElement WorkbookRoot => _sheetList.Parent!;
    internal long WorkbookPartLength => _zip.PartLength(_workbookPart);
    internal string DefinedNames => _sheetList.Parent?.Element(S + "definedNames") is { } names
        ? ExcelStyles.Signature(names) : "";

    private Dictionary<(string Name, int Scope), string?>? _plainValidationNames;

    internal string? PlainValidationName(string part, string name)
    {
        if (_plainValidationNames is null)
        {
            _plainValidationNames = [];
            var containers = _sheetList.Parent!.Elements(S + "definedNames").Take(2).ToArray();
            if (containers.Length != 1)
                return null;
            var names = containers[0].Elements().Take(4_097).ToArray();
            if (names.Length > 4_096)
                return null;
            Charge(128L * names.Length);
            foreach (var element in names)
            {
                var scope = -1;
                if (element.Name != S + "definedName" ||
                    element.Attribute("name")?.Value is not { Length: > 0 and <= 255 } candidate ||
                    element.Attribute("localSheetId") is { } local &&
                    (!int.TryParse(local.Value, NumberStyles.None, CultureInfo.InvariantCulture, out scope) ||
                     scope < 0 || scope >= _sheets.Count))
                {
                    _plainValidationNames.Clear();
                    return null;
                }
                var key = (candidate.ToUpperInvariant(), scope);
                var reference = !element.HasElements && element.Value.Length <= 96 &&
                    !IsTrue(element.Attribute("function")) && !IsTrue(element.Attribute("vbProcedure")) &&
                    !IsTrue(element.Attribute("xlm")) ? element.Value : null;
                if (!_plainValidationNames.TryAdd(key, reference))
                    _plainValidationNames[key] = null;
            }
        }

        var index = 0;
        var normalized = name.ToUpperInvariant();
        foreach (var sheet in _sheets.Values)
        {
            if (string.Equals(sheet.Path, part, StringComparison.OrdinalIgnoreCase) &&
                _plainValidationNames.TryGetValue((normalized, index), out var local))
                return local;
            index++;
        }
        return _plainValidationNames.GetValueOrDefault((normalized, -1));
    }

    internal bool TryPlainValidationSheet(string name, out uint id)
    {
        foreach (var (sheet, _, isWorksheet, _, _) in _sheets.Values)
        {
            if (isWorksheet && string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                id = sheet.SheetId;
                return true;
            }
        }
        id = 0;
        return false;
    }

    internal IReadOnlyList<ExcelSheet> ListSheets() => _sheets.Values.Select(entry => entry.Sheet).ToArray();
    internal IReadOnlyList<ExcelSheet> VisibleWorksheets(int maxSheets)
    {
        if (_sheets.Count == 0 || _sheets.Count > maxSheets)
            throw new InvalidDataException($"The workbook must contain between 1 and {maxSheets} sheets.");
        var visible = Worksheets(visibleOnly: true);
        if (visible.Count == 0)
            throw new InvalidDataException("The workbook has no visible worksheets the browser can open.");
        return visible;
    }

    internal IReadOnlyList<ExcelSheet> Worksheets(bool visibleOnly = false)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var worksheets = new List<ExcelSheet>();
        foreach (var (sheet, path, isWorksheet, state, _) in _sheets.Values)
        {
            if (string.IsNullOrWhiteSpace(sheet.Name) || sheet.Name.Length > 31 || !names.Add(sheet.Name) ||
                state is not (null or "visible" or "hidden" or "veryHidden") || isWorksheet && !paths.Add(path))
                throw new InvalidDataException("The workbook contains an invalid worksheet entry.");
            if (isWorksheet && (!visibleOnly || state is null or "visible"))
                worksheets.Add(sheet);
        }
        return worksheets;
    }

    internal bool BlocksPlainEdits()
    {
        var workbook = _sheetList.Parent!;
        return _macroReadOnly || workbook.Element(S + "workbookProtection") is not null ||
            workbook.Element(S + "fileSharing")?.Attributes().Any(attribute => attribute.Name.LocalName != "userName") == true ||
            _zip.ContainsPathPrefix("_xmlsignatures/") ||
            Root(RootRelationships, P + "Relationships").Elements(P + "Relationship").Any(relationship =>
                (string?)relationship.Attribute("Type") == P.NamespaceName + "/digital-signature/origin") ||
            _relationships.Elements(P + "Relationship").Any(relationship =>
                (string?)relationship.Attribute("Type") == R.NamespaceName + "/revisionHeaders");
    }

    internal uint? CollaborationCheckpointSheet()
    {
        // The UID is on the worksheet root. Resolve the sole workbook sheet
        // using metadata before opening any worksheet payload.
        if (_workbookPart != CheckpointWorkbookPart || MacroEnabled || _sheets.Count != 1 || BlocksPlainEdits() ||
            WorkbookRoot.Descendants(S + "sheets").Take(2).Count() != 1 ||
            WorkbookRoot.Descendants(MarkupCompatibility + "AlternateContent").Any(alternate =>
                alternate.Descendants().Any(element => element.Name == S + "sheet" ||
                    element.Name == S + "workbookProtection" || element.Name == S + "fileSharing")) ||
            _sheetList.Elements().Any(element => element.Name != S + "sheet"))
            return null;

        return Worksheets() is [var sheet] ? sheet.SheetId : null;
    }

    internal bool SupportsCollaborationCheckpointTarget(uint sheetId, Guid sheetUid)
    {
        var path = SheetPath(sheetId);
        if (!HasSpreadsheetPartType(path, "worksheet"))
            return false;

        var root = Root(path, S + "worksheet");
        var uid = SheetUid(sheetId);
        if (uid is null ? sheetUid != Guid.Empty : !Guid.TryParseExact(uid, "B", out var actual) || actual != sheetUid)
            return false;

        // Cell operations alone cannot maintain filter visibility or table and
        // pivot state. Alternate worksheet content can hide competing targets.
        var data = root.Elements(S + "sheetData").Take(2).ToArray();
        return data is [var sheetData] &&
            sheetData.Elements().All(row => row.Name == S + "row" &&
                row.Elements().All(child => child.Name == S + "c" || child.Name == S + "extLst")) &&
            !root.Elements().Any(element => element.Name.Namespace != S || element.Name.LocalName is
                "autoFilter" or "sortState" or "tableParts" or "pivotTableParts" or "customSheetViews") &&
            !root.Elements(S + "sheetPr").Any(properties =>
                (string?)properties.Attribute("filterMode") is not (null or "0" or "false")) &&
            !WorksheetRelationships(path).Any(relationship => ((string?)relationship.Attribute("Type")) is
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" or
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" or
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" or
                "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView");
    }

    internal async ValueTask<bool> CanCheckpointWorksheetAsync(ExcelCollaborationCheckpoint.Source source, uint sheetId, Guid sheetUid,
        CancellationToken ct)
    {
        var path = SheetPath(sheetId);
        if (!HasSpreadsheetPartType(path, "worksheet"))
            return false;
        ReadCollaborationRevisionPointer();
        await source.WarmAsync(ct, path, RelationshipsPath(path)).ConfigureAwait(false);
        if (!SupportsCollaborationCheckpointTarget(sheetId, sheetUid))
            return false;

        var root = Root(path, S + "worksheet");
        if (root.Elements().Any(element => element.Name.LocalName is
                "sheetProtection" or "protectedRanges" or "mergeCells") ||
            root.Descendants(MarkupCompatibility + "AlternateContent").Any())
            return false;

        var sharedStringsPart = OptionalWorkbookPart("sharedStrings");
        var calcChainPart = OptionalWorkbookPart("calcChain");
        if ((sharedStringsPart is not null && !HasSpreadsheetPartType(sharedStringsPart, "sharedStrings")) ||
            (calcChainPart is not null && !HasSpreadsheetPartType(calcChainPart, "calcChain")))
            return false;
        if (sharedStringsPart is not null || calcChainPart is not null)
            await source.WarmAsync(ct, sharedStringsPart ?? "", calcChainPart ?? "")
                .ConfigureAwait(false);

        // These parts can be touched by changing an ordinary string or by pruning a
        // changed cell from the calculation chain.
        if (sharedStringsPart is not null)
        {
            var strings = Root(sharedStringsPart, S + "sst");
            if (strings.Attribute("count") is not null || strings.Attribute("uniqueCount") is not null)
                ChargeRewritePart(_loaded[sharedStringsPart], ct);
        }
        if (calcChainPart is not null)
        {
            var chain = Root(calcChainPart, S + "calcChain");
            uint? currentSheet = null;
            foreach (var cell in chain.Elements())
            {
                ct.ThrowIfCancellationRequested();
                currentSheet = (uint?)cell.Attribute("i") ?? currentSheet;
                if (cell.Name != S + "c" || currentSheet != sheetId)
                    return false;
                _ = CellAddress.Parse(Required(cell, "r"));
            }
            ChargeRewritePart(_loaded[calcChainPart], ct);
        }

        if (!SupportsPlainCheckpointCells(root, ct))
            return false;

        ChargeRewritePart(_loaded[_workbookPart], ct);
        ChargeRewritePart(_loaded[path], ct);
        return true;
    }

    private bool SupportsPlainCheckpointCells(XElement root, CancellationToken ct)
    {
        foreach (var column in root.Elements(S + "cols").Elements(S + "col"))
        {
            ct.ThrowIfCancellationRequested();
            var min = (int?)column.Attribute("min") ?? 0;
            var max = (int?)column.Attribute("max") ?? 0;
            _ = (uint?)column.Attribute("style");
            if (min < 1 || max < min || max > CellAddress.LastColumn)
                return false;
        }

        // Match the worksheet editor's coordinate validation and index budget in a
        // forward pass. Check ranges and metadata anywhere on the sheet because the
        // next batch can target an address that has no stored cell.
        var previousRow = 0;
        foreach (var row in root.Element(S + "sheetData")!.Elements(S + "row"))
        {
            ct.ThrowIfCancellationRequested();
            var rowIndex = (int?)row.Attribute("r") ?? previousRow + 1;
            if (rowIndex <= previousRow || rowIndex > CellAddress.LastRow)
                return false;
            previousRow = rowIndex;
            _ = (uint?)row.Attribute("s");
            Charge(128);
            var previousColumn = 0;
            foreach (var cell in row.Elements(S + "c"))
            {
                ct.ThrowIfCancellationRequested();
                var address = (string?)cell.Attribute("r") is { } reference
                    ? CellAddress.Parse(reference) : new CellAddress(rowIndex, previousColumn + 1);
                if (address.Row != rowIndex || address.Column <= previousColumn || address.Column > CellAddress.LastColumn ||
                    !IsPlainCheckpointCell(cell))
                    return false;
                previousColumn = address.Column;
                Charge(40);
            }
        }
        return true;
    }

    private bool IsPlainCheckpointCell(XElement cell)
    {
        if (cell.Attribute("cm") is not null || cell.Attribute("vm") is not null)
            return false;
        _ = (uint?)cell.Attribute("s");
        var formula = cell.Element(S + "f");
        var value = cell.Element(S + "v");
        var inline = cell.Element(S + "is");
        if (cell.Elements().Count() != (formula is null ? 0 : 1) + (value is null ? 0 : 1) + (inline is null ? 0 : 1) ||
            formula is not null && (formula.HasElements || formula.Attribute("ref") is not null ||
                formula.Attribute("si") is not null || (string?)formula.Attribute("t") is not (null or "normal")) ||
            value?.HasElements == true)
            return false;

        var raw = value?.Value;
        switch ((string?)cell.Attribute("t"))
        {
            case "inlineStr":
                return inline is not null && formula is null && value is null;
            case "s":
                if (inline is not null || formula is not null || raw is null)
                    return false;
                _ = SharedString(raw);
                return true;
            case null:
            case "n":
                return inline is null && (string.IsNullOrEmpty(raw) ||
                    double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number));
            case "b":
                return inline is null && (raw is null or "0" or "1" or "true" or "false");
            case "e":
            case "d":
            case "str":
                return inline is null;
            default:
                return false;
        }
    }

    private bool HasSpreadsheetPartType(string path, string type) =>
        PartContentType(Root(ContentTypes, Ct + "Types"), path) ==
        $"application/vnd.openxmlformats-officedocument.spreadsheetml.{type}+xml";

    internal bool CalculationIncomplete =>
        (string?)_sheetList.Parent?.Element(S + "calcPr")?.Attribute("calcCompleted") is "0" or "false";

    internal XElement[]? PlainTableParts(XElement worksheet, string part, int maxTables)
    {
        const string tableType = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
        var tableRelationship = R.NamespaceName + "/table";
        var relationshipsPart = RelationshipsPath(part);
        var containers = worksheet.Elements(S + "tableParts").Take(2).ToArray();
        if (containers.Length > 1)
            return null;

        var ids = new HashSet<string>(StringComparer.Ordinal);
        var tableRelationships = new Dictionary<string, XElement>(StringComparer.Ordinal);
        if (_zip.Contains(relationshipsPart))
        {
            var relationships = LoadPart(relationshipsPart).Root;
            if (relationships?.Name != P + "Relationships" || ExcelPlainTable.HasText(relationships))
                return null;
            foreach (var relationship in relationships.Elements())
            {
                if (relationship.Name != P + "Relationship" ||
                    (string?)relationship.Attribute("Id") is not { Length: > 0 } id || !ids.Add(id) ||
                    (string?)relationship.Attribute("Type") is not { Length: > 0 } type ||
                    (string?)relationship.Attribute("Target") is not { Length: > 0 } ||
                    (string?)relationship.Attribute("TargetMode") is not (null or "Internal" or "External") ||
                    relationship.HasElements || ExcelPlainTable.HasText(relationship) ||
                    !ExcelPlainTable.HasOnlyAttributes(relationship, "Id", "Type", "Target", "TargetMode") ||
                    type == R.NamespaceName + "/pivotTable" || type == R.NamespaceName + "/queryTable")
                    return null;
                if (type == tableRelationship)
                {
                    if (tableRelationships.Count == maxTables)
                        return null;
                    tableRelationships.Add(id, relationship);
                }
            }
        }

        if (containers.Length == 0)
            return tableRelationships.Count == 0 ? [] : null;
        var container = containers[0];
        var references = container.Elements().Take(maxTables + 1).ToArray();
        if (!ExcelPlainTable.HasOnlyAttributes(container, "count") || ExcelPlainTable.HasText(container) || references.Length == 0 ||
            references.Length != tableRelationships.Count ||
            !ExcelPlainTable.HasCount(container, references.Length))
            return null;

        var types = Root(ContentTypes, Ct + "Types");
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var tables = new List<XElement>(references.Length);
        foreach (var reference in references)
        {
            if (reference.Name != S + "tablePart" || reference.HasElements || ExcelPlainTable.HasText(reference) ||
                !ExcelPlainTable.HasOnlyAttributes(reference, R + "id") ||
                (string?)reference.Attribute(R + "id") is not { } id ||
                !tableRelationships.Remove(id, out var relationship))
                return null;

            string path;
            try
            {
                XmlConvert.VerifyNCName(id);
                path = ResolvePart(part, relationship);
            }
            catch (Exception error) when (error is InvalidDataException or XmlException or ArgumentException)
            {
                return null;
            }

            if (!paths.Add(path) || !_zip.Contains(path) || _zip.Contains(RelationshipsPath(path)) ||
                PartContentType(types, path) != tableType ||
                LoadPart(path).Root is not { } table || table.Name != S + "table")
                return null;
            tables.Add(table);
        }
        return tables.ToArray();
    }

    private static string? PartContentType(XElement types, string path)
    {
        var partName = "/" + path;
        var matches = types.Elements(Ct + "Override").Where(entry =>
            string.Equals((string?)entry.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
        if (matches.Length == 0)
        {
            var extension = Path.GetExtension(path).TrimStart('.');
            matches = types.Elements(Ct + "Default").Where(entry =>
                string.Equals((string?)entry.Attribute("Extension"), extension, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
        }
        return matches.Length == 1 ? (string?)matches[0].Attribute("ContentType") : null;
    }

    internal bool HasTableRelationships(string part)
        => WorksheetRelationships(part).Any(relationship => (string?)relationship.Attribute("Type") == R.NamespaceName + "/table");

    private IEnumerable<XElement> WorksheetRelationships(string part)
    {
        var relationships = RelationshipsPath(part);
        return _zip.Contains(relationships)
            ? Root(relationships, P + "Relationships").Elements(P + "Relationship")
            : [];
    }

    // The browser uses the SDK for typed part relationships. Open the original
    // ZIP once and keep it available for formula bindings and charts.
    internal WorkbookPart? TypedWorkbook()
    {
        if (_typedDocument is null)
        {
            if (_editorInput is null)
                return null;
            _typedDocument = new(() =>
            {
                _typedPackageView = OfficePackageView.Open(_zip, _budget);
                return SpreadsheetDocument.Open(_typedPackageView, new OpenSettings
                {
                    MaxCharactersInPart = _limits.MaxPartBytes,
                    MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2013)
                });
            });
        }

        var document = _typedDocument.Value;
        return document.DocumentType is (SpreadsheetDocumentType.Workbook or SpreadsheetDocumentType.MacroEnabledWorkbook) &&
            document.WorkbookPart is { } workbook &&
            SamePartPath(workbook, _workbookPart) ? workbook : null;
    }

    internal WorksheetPart? TypedWorksheet(WorkbookPart workbook, uint id)
    {
        var sheet = _sheets[id];
        return sheet.IsWorksheet && workbook.TryGetPartById(sheet.RelationshipId, out var part) &&
            part is WorksheetPart worksheet && SamePartPath(worksheet, sheet.Path) ? worksheet : null;
    }

    private static bool SamePartPath(OpenXmlPart part, string path) =>
        part.Uri.OriginalString.AsSpan().TrimStart('/').Equals(path, StringComparison.OrdinalIgnoreCase);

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

    internal XElement? StylesRoot => OptionalWorkbookPart("styles") is { } part
        ? Root(part, S + "styleSheet") : null;

    internal XElement? ThemeRoot => OptionalWorkbookPart("theme") is { } part
        ? Root(part, XName.Get("theme", "http://schemas.openxmlformats.org/drawingml/2006/main")) : null;

    internal ExcelStyles Styles => _styles ??= new ExcelStyles(StylesRoot, ThemeSignature);

    private string ThemeSignature() => _themeSignature ??= ThemeRoot is { } theme ? ExcelStyles.Signature(theme) : "";

    internal void SaveStyles(XElement styles)
    {
        if (OptionalWorkbookPart("styles") is { } existingPart)
        {
            MarkChanged(existingPart);
            return;
        }

        var workbookDirectory = _workbookPart[..(_workbookPart.LastIndexOf('/') + 1)];
        var types = Root(ContentTypes, Ct + "Types");
        var registered = types.Elements(Ct + "Override").Select(entry => (string?)entry.Attribute("PartName"))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var path = workbookDirectory + "styles.xml";
        for (var index = 2; _zip.Contains(path) || _changes.ContainsKey(path) || registered.Contains("/" + path); index++)
            path = $"{workbookDirectory}styles{index}.xml";

        var ids = _relationships.Elements(P + "Relationship").Select(entry => (string?)entry.Attribute("Id"))
            .ToHashSet(StringComparer.Ordinal);
        var id = "rIdStyles";
        for (var index = 2; ids.Contains(id); index++)
            id = $"rIdStyles{index}";

        _relationships.Add(new XElement(P + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", R.NamespaceName + "/styles"), new XAttribute("Target", path[workbookDirectory.Length..])));
        types.Add(new XElement(Ct + "Override", new XAttribute("PartName", "/" + path),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml")));
        _changes.Add(path, new XDocument(styles));
        MarkChanged(_workbookRelationships);
        MarkChanged(ContentTypes);
    }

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

    internal void ValidateSheetName(string name, uint? exceptSheetId = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 31 || name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 ||
            name.Any(char.IsControl) || name.StartsWith('\'') || name.EndsWith('\'') ||
            name.Equals("History", StringComparison.OrdinalIgnoreCase) ||
            _sheets.Values.Any(entry => entry.Sheet.SheetId != exceptSheetId &&
                entry.Sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("The sheet name is invalid or already in use.", nameof(name));
        XmlConvert.VerifyXmlChars(name);
    }

    internal uint AddSheet(string name)
    {
        if (MacroEnabled) throw new NotSupportedException("Macro-enabled workbooks support cell edits only.");
        ValidateSheetName(name);
        if (IsTrue(_sheetList.Parent?.Element(S + "workbookProtection")?.Attribute("lockStructure")))
            throw new InvalidOperationException("The workbook structure is protected.");

        uint id = _sheets.Count == 0 ? 1 : checked(_sheets.Keys.Max() + 1);
        var relationshipId = $"rIdSheet{id}";
        while (_relationships.Elements().Any(r => (string?)r.Attribute("Id") == relationshipId))
            relationshipId += "_";
        var workbookDirectory = _workbookPart[..(_workbookPart.LastIndexOf('/') + 1)];
        var path = $"{workbookDirectory}worksheets/sheet{id}.xml";
        while (_zip.Contains(path) || _changes.ContainsKey(path))
            path = path.Insert(path.Length - 4, "_");
        _sheetList.Add(new XElement(S + "sheet", new XAttribute("name", name), new XAttribute("sheetId", id),
            new XAttribute(R + "id", relationshipId)));
        _relationships.Add(new XElement(P + "Relationship", new XAttribute("Id", relationshipId),
            new XAttribute("Type", R.NamespaceName + "/worksheet"), new XAttribute("Target", path[workbookDirectory.Length..])));
        var types = Root(ContentTypes, Ct + "Types");
        types.Add(new XElement(Ct + "Override", new XAttribute("PartName", "/" + path),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
        _changes.Add(path, new XDocument(new XElement(S + "worksheet",
            new XElement(S + "dimension", new XAttribute("ref", "A1")), new XElement(S + "sheetData"))));
        _sheets.Add(id, (new ExcelSheet(id, name), path, true, null, relationshipId));
        MarkChanged(_workbookPart);
        MarkChanged(_workbookRelationships);
        MarkChanged(ContentTypes);
        return id;
    }

    internal void EditExtendedProperties(Func<XElement, bool> edit)
    {
        var relationship = Root(RootRelationships, P + "Relationships").Elements(P + "Relationship").SingleOrDefault(
            entry => (string?)entry.Attribute("Type") == R.NamespaceName + "/extended-properties");
        if (relationship is null)
            return;

        var path = ResolvePart("", relationship);
        if (edit(Root(path, XName.Get("Properties", "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"))))
            MarkChanged(path);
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
        foreach (var (id, (_, part, isWorksheet, _, _)) in _sheets)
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

    internal static string RelationshipsPath(string part)
    {
        var separator = part.LastIndexOf('/');
        return part[..(separator + 1)] + "_rels/" + part[(separator + 1)..] + ".rels";
    }

    internal byte[] Save()
    {
        PrepareSave();
        return _zip.Rewrite(_changes, _removed, _limits.PackageLimits, _budget);
    }

    internal MemoryStream SaveForEditor()
    {
        PrepareSave();
        return _zip.RewriteForEditor(_changes, _removed, _limits.PackageLimits, _budget);
    }

    internal CompositePackageStream SaveCollaborationCheckpoint(string documentId, long savedRevision, Guid revisionId)
    {
        var workbook = WorkbookRoot;
        var pointer = ReadCollaborationRevisionPointer() ?? new XElement(RevisionPointer);
        if (pointer.Parent is not null)
            pointer.Remove();
        (workbook.Element(S + "bookViews") ?? _sheetList).AddBeforeSelf(pointer);
        pointer.SetAttributeValue("revIDLastSave", savedRevision);
        pointer.SetAttributeValue("documentId", XmlConvert.VerifyXmlChars(documentId));
        pointer.SetAttributeValue(Revision10 + "uidLastSave", revisionId.ToString("B").ToUpperInvariant());

        var ignorable = workbook.Attribute(MarkupCompatibility + "Ignorable");
        var prefixes = ((string?)ignorable ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).ToList();
        IncludeNamespace(Revision, "xr");
        IncludeNamespace(Revision10, "xr10");
        workbook.SetAttributeValue(MarkupCompatibility + "Ignorable", string.Join(' ', prefixes));
        MarkChanged(_workbookPart);
        ChargeRewrite(materializesPackage: false);
        return (CompositePackageStream)_zip.RewriteForEditor(_changes, _removed, _limits.PackageLimits, _budget);

        void IncludeNamespace(XNamespace ns, string preferred)
        {
            var prefix = workbook.GetPrefixOfNamespace(ns);
            if (string.IsNullOrEmpty(prefix))
            {
                prefix = preferred;
                for (int suffix = 2; workbook.GetNamespaceOfPrefix(prefix) is not null; suffix++)
                    prefix = preferred + suffix.ToString(CultureInfo.InvariantCulture);
                workbook.SetAttributeValue(XNamespace.Xmlns + prefix, ns.NamespaceName);
            }
            if (!prefixes.Contains(prefix, StringComparer.Ordinal))
                prefixes.Add(prefix);
        }
    }

    private XElement? ReadCollaborationRevisionPointer()
    {
        var pointers = WorkbookRoot.Descendants(RevisionPointer).Take(2).ToArray();
        if (pointers.Length > 1 || pointers is [var existing] && (existing.Parent != WorkbookRoot || existing.HasElements))
            throw new InvalidDataException("The workbook has an ambiguous revision pointer.");
        return pointers.Length == 0 ? null : pointers[0];
    }

    internal OfficePackageUpdate SaveForSession()
    {
        PrepareSave();
        return _zip.RewriteForSession(_changes, _removed, _limits.PackageLimits, _budget);
    }

    internal XDocument? WorksheetRelationshipDocument(uint sheetId)
    {
        var path = RelationshipsPath(SheetPath(sheetId));
        return _zip.Contains(path) ? LoadPart(path) : null;
    }

    internal MemoryStream SaveWorksheetWithRelationshipsForEditor(uint sheetId, XDocument relationships)
    {
        var path = SheetPath(sheetId);
        MarkChanged(path);
        _changes.Add(RelationshipsPath(path), relationships);
        ChargeRewrite();
        return _zip.RewriteForEditor(_changes, _removed, _limits.PackageLimits, _budget);
    }

    internal XDocument ContentTypeDocument() => LoadPart(ContentTypes);

    internal string? ReadWorksheetLeafPart(uint sheetId, XElement relationship, string contentType, long maximumBytes,
        out XDocument? document)
    {
        document = null;
        var path = ResolvePart(SheetPath(sheetId), relationship);
        if (!_zip.Contains(path) || _zip.PartLength(path) > maximumBytes || _zip.Contains(RelationshipsPath(path)) ||
            IncomingPartRelationships()?.GetValueOrDefault(path) != 1 ||
            PartContentType(Root(ContentTypes, Ct + "Types"), path) != contentType)
            return null;
        if (!_loaded.TryGetValue(path, out document))
        {
            var bytes = _zip.PartLength(path);
            if (bytes > _remainingOptionalLeafBytes)
                return null;
            _remainingOptionalLeafBytes -= bytes;
            // Bound XML with very many small nodes before it can consume the workbook's normal read budget.
            var allowance = 128 * 1024 + 12 * bytes;
            document = _zip.ReadXml(path, new PackageMemoryBudget(allowance), _limits.MaxXmlDepth);
            Charge(allowance);
            _loaded.Add(path, document);
        }
        return path;
    }

    internal bool CanAddLeafPart(string path) => !_zip.Contains(path) && !_zip.Contains(RelationshipsPath(path)) &&
        IncomingPartRelationships()?.GetValueOrDefault(path) == 0 &&
        !Root(ContentTypes, Ct + "Types").Elements(Ct + "Override").Any(entry =>
            string.Equals((string?)entry.Attribute("PartName"), "/" + path, StringComparison.OrdinalIgnoreCase));

    private Dictionary<string, int>? IncomingPartRelationships()
    {
        if (_indexedIncomingPartRelationships)
            return _incomingPartRelationships;

        _indexedIncomingPartRelationships = true;
        // A worksheet-owned part must not be modified through a second relationship elsewhere in the package.
        // Limit this optional scan independently of normal workbook reads.
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var remainingBytes = 1024 * 1024L;
        var remainingRelationships = 8_192;
        foreach (var path in _zip.PartPaths.Where(path => path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            var slash = path.LastIndexOf('/');
            var directory = slash < 0 ? "" : path[..slash];
            var parent = directory.LastIndexOf('/');
            if (!directory.AsSpan(parent + 1).Equals("_rels", StringComparison.OrdinalIgnoreCase))
                continue;
            remainingBytes -= _zip.PartLength(path);
            if (remainingBytes < 0)
                return null;
            var source = path.Equals(RootRelationships, StringComparison.OrdinalIgnoreCase)
                ? "" : directory[..(parent + 1)] + path[(slash + 1)..^5];
            var root = Root(path, P + "Relationships");
            foreach (var relationship in root.Elements())
            {
                if (--remainingRelationships < 0 || relationship.Name != P + "Relationship" ||
                    (string?)relationship.Attribute("TargetMode") is not (null or "Internal" or "External"))
                    return null;
                if ((string?)relationship.Attribute("TargetMode") == "External")
                    continue;
                var target = ResolvePart(source, relationship);
                counts[target] = counts.GetValueOrDefault(target) + 1;
            }
        }
        Charge(128L * counts.Count);
        return _incomingPartRelationships = counts;
    }

    internal MemoryStream SaveWorksheetPartsForEditor(uint sheetId, XDocument relationships,
        IReadOnlyDictionary<string, XDocument> parts, IEnumerable<string> removed, bool updateMetadata)
    {
        if (updateMetadata)
        {
            var sheet = SheetPath(sheetId);
            MarkChanged(sheet);
            var relationshipPath = RelationshipsPath(sheet);
            if (relationships.Root!.HasElements)
                _changes.Add(relationshipPath, relationships);
            else if (_zip.Contains(relationshipPath))
                _removed.Add(relationshipPath);
            MarkChanged(ContentTypes);
        }
        foreach (var (path, document) in parts)
            _changes.Add(path, document);
        _removed.UnionWith(removed);
        ChargeRewrite();
        return _zip.RewriteForEditor(_changes, _removed, _limits.PackageLimits, _budget);
    }

    internal MemoryStream UnchangedForEditor() => _zip.UnchangedForEditor();

    internal OfficePackageEdit? CreatePartEdit() =>
        _editorInput?.ChunkMapStream is not null && !_zip.PartPaths.Any(OfficePackageView.IsInterleavedPiece)
            ? new(_zip, _limits.PackageLimits, _budget) : null;

    internal MemoryStream CopyForAuthoring()
    {
        var input = _editorInput ?? throw new InvalidOperationException("Workbook authoring requires editor input.");
        Charge(input.Length);
        var copy = new MemoryStream(input.Length);
        if (input.HasBytes)
        {
            copy.Write(input.Content);
        }
        else
        {
            using var source = _zip.OpenPackageStream();
            source.CopyTo(copy);
        }
        copy.Position = 0;
        return copy;
    }

    private void PrepareSave()
    {
        if (MacroEnabled && BlocksPlainEdits())
            throw new NotSupportedException("The macro-enabled workbook is read-only.");
        var workbook = Root(_workbookPart, S + "workbook");
        if (!MacroEnabled && workbook.Element(RevisionPointer) is { } revisionPointer)
        {
            // MS-XLSX 2.4.72 reserves this runtime metadata for Excel.
            revisionPointer.Remove();
            MarkChanged(_workbookPart);
        }
        ChargeRewrite();
    }

    private void ChargeRewrite(bool materializesPackage = true)
    {
        if (materializesPackage)
            _budget.Charge(_zip.PackageBytes * 3L);
        foreach (var document in _changes.Values)
            ChargeRewritePart(document);
    }

    private void ChargeRewritePart(XDocument document, CancellationToken ct = default)
    {
        long growthBound = 0;
        foreach (var element in document.Descendants())
        {
            ct.ThrowIfCancellationRequested();
            long attributeBound = 0;
            for (var attribute = element.FirstAttribute; attribute is not null; attribute = attribute.NextAttribute)
            {
                var contribution = 12L + (attribute.Name.LocalName.Length + attribute.Value.Length) * 6L;
                attributeBound = checked(attributeBound + contribution);
            }

            long textBound = 0;
            for (var node = element.FirstNode; node is not null; node = node.NextNode)
            {
                if (node is XText text)
                    textBound = checked(textBound + text.Value.Length * 6L);
            }

            var elementBound = 24L + element.Name.LocalName.Length * 4 + attributeBound + textBound;
            growthBound = checked(growthBound + elementBound);
        }
        _budget.Charge(growthBound * 3);
    }

    internal void Charge(long bytes) => _budget.Charge(bytes);

    internal XElement? LoadedWorksheetRoot(uint id) => _loaded.GetValueOrDefault(SheetPath(id))?.Root;

    internal XDocument? ReadExistingPart(string path, long maximumBytes, PackageMemoryBudget budget) =>
        _zip.Contains(path) && _zip.PartLength(path) <= maximumBytes
            ? _loaded.GetValueOrDefault(path) ?? _zip.ReadXml(path, budget, _limits.MaxXmlDepth)
            : null;

    internal void ReplaceExistingPart(string path, XDocument document)
    {
        if (!_zip.Contains(path))
            throw new InvalidDataException($"The workbook is missing '{path}'.");
        _loaded[path] = document;
        MarkChanged(path);
    }

    private void MarkChanged(string path) => _changes.TryAdd(path, _loaded[path]);

    private XElement Root(string part, XName name)
    {
        var root = LoadPart(part).Root;
        if (root?.Name != name)
            throw new InvalidDataException($"'{part}' is not an OOXML {name.LocalName} part.");
        return root;
    }

    private XDocument LoadPart(string part)
    {
        if (!_loaded.TryGetValue(part, out var document))
        {
            document = _zip.ReadXml(part, _budget, _limits.MaxXmlDepth,
                _readCancellation.CanBeCanceled ? _ => _readCancellation.ThrowIfCancellationRequested() : null);
            _loaded.Add(part, document);
        }
        return document;
    }

    private string? OptionalWorkbookPart(string type) =>
        FindWorkbookRelationship(type) is { } relationship ? ResolvePart(_workbookPart, relationship) : null;

    private XElement? FindWorkbookRelationship(string type) =>
        _relationships.Elements(P + "Relationship").SingleOrDefault(r =>
            (string?)r.Attribute("Type") == R.NamespaceName + "/" + type);

    private static XElement Relationship(XElement relationships, string id) =>
        relationships.Elements(P + "Relationship").SingleOrDefault(r => (string?)r.Attribute("Id") == id)
        ?? throw new InvalidDataException($"The workbook relationship '{id}' is missing.");

    private string ResolvePart(string source, XElement relationship) =>
        ExcelWorkbookPart.ResolvePart(source, Required(relationship, "Target"),
            (string?)relationship.Attribute("TargetMode"), _requireStandardWorkbook);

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

    public void Dispose()
    {
        try
        {
            if (_typedDocument is { IsValueCreated: true })
                _typedDocument.Value.Dispose();
        }
        finally
        {
            _typedPackageView?.Close();
            _zip.Dispose();
        }
    }
}
