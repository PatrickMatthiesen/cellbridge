using System.Globalization;
using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const string ChartRelationshipPrefix = Transitional + "officeDocument/2006/relationships/";
        private const string SpreadsheetContentPrefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        private const string EmbeddedWorkbookType = SpreadsheetContentPrefix + "sheet";
        private const double MaxChartNumber = 1e100;
        private static readonly XNamespace SheetNamespace = Transitional + "spreadsheetml/2006/main";
        private static readonly XNamespace MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly OfficePackageLimits EmbeddedChartLimits = new()
        {
            MaxPackageBytes = 512 * 1024,
            MaxExpandedBytes = 2 * 1024 * 1024,
            MaxPartBytes = 512 * 1024,
            MaxEntries = 64,
            MaxXmlDepth = 32
        };

        private readonly PackageMemoryBudget _chartEditBudget = new(24 * 1024 * 1024);
        private Dictionary<string, ChartPackageLink[]>? _chartIncomingLinks;
        private bool _checkedChartLinks;
        private int _remainingChartDataProbes = BrowserWorkbookCharts.MaxCharts;

        private sealed record ChartPackageLink(string Source, string Id, string Type, string? Target);
        private sealed record ChartSheetCell(XDocument Sheet, string Path, XElement Cell);
        private sealed record ChartSharedStrings(string Path, XDocument Document, XElement[] Items, string?[] Values,
            bool ValidReferences = true);
        private readonly record struct ChartReferencePoint(XElement Value, ChartSheetCell Source, XElement? CellValue, double Number);
        private sealed record ChartPointSource(XElement CachedValue, ChartSheetCell Source, XElement CellValue, double Number);
        private sealed record EditableChartSeries(int Id, ChartPointSource[] Points,
            ChartReferencePoint? Name, ChartReferencePoint[]? Categories);
        private sealed record EditableChart(string Path, XDocument Chart, string WorkbookPath, RawOfficeZip Workbook,
            EditableChartSeries[] Series, Dictionary<ChartSheetCell, List<XElement>> LabelCaches, ChartSharedStrings? SharedStrings)
            : IDisposable
        {
            public void Dispose() => Workbook.Dispose();
        }

        private MemoryStream EditChartPoint(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0 and { } shape, ChartPoint: { } command, X: null, Y: null,
                    Width: null, Height: null, Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0,
                    Rows: 1, Columns: 1, Target: null, Positions: null, ExtraProperties: null or { Count: 0 } } ||
                command.SlideId != slide.Id || command.Series < 0 || command.Point < 0)
                throw new InvalidDataException("Choose a chart point on the current slide and send its saved and new values.");

            if (FormatChartEditNumber(command.Value) is not { } number)
                throw new InvalidDataException("Enter a number Excel can store with up to 15 significant digits.");

            var frame = slide.Tree.Elements(P + "graphicFrame").FirstOrDefault(element => Id(ShapeProperties(element)) == shape);
            if (frame is null || ReadChartFrame(slide, frame) is not { } native)
                throw new InvalidDataException("Choose an editable PowerPoint chart.");

            using var editable = ReadEditableChart(slide, frame, native);
            if (editable?.Series.SingleOrDefault(series => series.Id == command.Series) is not { } series ||
                command.Point >= series.Points.Length || series.Points[command.Point] is not { } point ||
                point.Number != command.Expected || FormatChartEditNumber(command.Expected) is null)
                throw new InvalidDataException("The chart point is read-only or its saved value has changed.");

            if (command.Value == point.Number)
                return _zip.UnchangedForEditor();

            point.CachedValue.Value = number;
            point.CellValue.Value = number;
            var sheetChanges = new Dictionary<string, XDocument> { [point.Source.Path] = point.Source.Sheet };
            return RewriteChartData(editable, sheetChanges);
        }

        private MemoryStream RewriteChartData(EditableChart editable, Dictionary<string, XDocument> workbookChanges)
        {
            var workbook = editable.Workbook.Rewrite(workbookChanges, new HashSet<string>(), EmbeddedChartLimits, _chartEditBudget);
            var chartChanges = new Dictionary<string, XDocument> { [editable.Path] = editable.Chart };
            return _zip.RewriteForEditor(chartChanges, new HashSet<string>(), Limits, _budget,
                replacedPart: (editable.WorkbookPath, workbook));
        }

        private EditableChart? ReadEditableChart(Slide slide, XElement frame, SlideChartFrame native)
        {
            if (_locked || _remainingChartDataProbes-- <= 0 ||
                OnlyElement(OnlyElement(frame, P + "nvGraphicFramePr"), P + "cNvGraphicFramePr") is not { } properties ||
                properties.Elements().Any(element => element.Name != A + "graphicFrameLocks" || element.HasElements ||
                    element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Value is not ("0" or "false"))) ||
                properties.Elements().Skip(1).Any() || HasProtection(slide.Tree.Document!.Root!))
                return null;

            RawOfficeZip? workbook = null;
            try
            {
                var chartPath = PartPath(native.Part);
                var chartId = (string)native.Reference.Attribute(R + "id")!;
                var incoming = ReadChartIncomingLinks();
                if (incoming is null || !HasOnlyChartLink(incoming, chartPath, slide.Path, chartId, "chart") ||
                    !UsesRelationshipOnce(slide.Tree.Document!.Root!, chartId))
                    return null;

                var chart = _zip.ReadXml(chartPath, _chartEditBudget, Limits.MaxXmlDepth);
                var root = chart.Root!;
                var c = SlideChartNamespace;
                if (root.Descendants().Any(element => element.Name.Namespace != c && element.Name.Namespace != A ||
                        element.Name.LocalName is "extLst" or "protection" or "pivotSource" or "pivotFmts" or "userShapes" or
                            "trendline" or "errBars" or "dPt") ||
                    OnlyElement(root, c + "externalData") is not { } data ||
                    data.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) != 1 ||
                    data.Elements().Any(element => element.Name != c + "autoUpdate" || !IsOff((string?)element.Attribute("val"))) ||
                    data.Elements().Skip(1).Any() ||
                    (string?)data.Attribute(R + "id") is not { Length: > 0 and <= 128 } workbookId ||
                    !UsesRelationshipOnce(root, workbookId) || HasUnsupportedCompatibility(root) ||
                    !native.Part.TryGetPartById(workbookId, out var target) || target is not EmbeddedPackagePart part ||
                    part.ContentType != EmbeddedWorkbookType)
                    return null;

                var workbookPath = PartPath(part);
                if (!HasOnlyChartLink(incoming, workbookPath, chartPath, workbookId, "package") ||
                    _zip.Contains(RelationshipsPath(workbookPath)) ||
                    !_zip.Contains(workbookPath) || _zip.PartLength(workbookPath) is <= 0 ||
                    _zip.PartLength(workbookPath) > EmbeddedChartLimits.MaxPackageBytes)
                    return null;

                // The SDK can omit unsupported relationship kinds.
                if (ReadChartPackageLinks(_zip, RelationshipsPath(chartPath), chartPath).Length != 1)
                    return null;

                var bytes = new byte[(int)_zip.PartLength(workbookPath)];
                _chartEditBudget.Charge(bytes.Length);
                using (var stream = _zip.OpenPart(workbookPath))
                    stream.ReadExactly(bytes);
                workbook = new RawOfficeZip(bytes, EmbeddedChartLimits.MaxExpandedBytes, _chartEditBudget,
                    EmbeddedChartLimits.MaxPartBytes, EmbeddedChartLimits.MaxEntries);
                var cells = ReadChartWorkbookCells(workbook, out var sharedStrings);
                var labelCaches = new Dictionary<ChartSheetCell, List<XElement>>();
                var series = ReadEditableChartSeries(root, native.Chart, cells, sharedStrings?.Values ?? [], labelCaches);
                var result = new EditableChart(chartPath, chart, workbookPath, workbook, series, labelCaches, sharedStrings);
                workbook = null;
                return result;
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException
                or ArgumentException or FormatException or InvalidOperationException or NotSupportedException or OpenXmlPackageException)
            {
                return null;
            }
            finally
            {
                workbook?.Dispose();
            }
        }

        private static bool IsOff(string? value) => value is "0" or "false";

        private bool UsesRelationshipOnce(XElement root, string id) =>
            root.DescendantsAndSelf().Attributes().Count(attribute => attribute.Name.Namespace == R && attribute.Value == id) == 1;

        private Dictionary<string, ChartPackageLink[]>? ReadChartIncomingLinks()
        {
            if (!_checkedChartLinks)
            {
                _checkedChartLinks = true;
                _chartIncomingLinks = ReadChartPackageLinks(_zip)
                    .Where(link => link.Target is not null)
                    .GroupBy(link => link.Target!, StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.OrdinalIgnoreCase);
            }
            return _chartIncomingLinks;
        }

        private static bool HasOnlyChartLink(Dictionary<string, ChartPackageLink[]> incoming, string target,
            string source, string id, string kind) =>
            incoming.TryGetValue(target, out var links) && links is [{ } link] &&
            link.Source == source && link.Id == id && link.Type == ChartRelationshipPrefix + kind;

        private IEnumerable<ChartPackageLink> ReadChartPackageLinks(RawOfficeZip zip)
        {
            foreach (var path in zip.PartPaths)
            {
                // Refuse ambiguous URI spellings, including percent-encoded aliases of known parts.
                var name = path.TrimEnd('/');
                if (!IsPlainPartPath(name) || name.Split('/').Any(segment => segment.EndsWith('.')))
                    throw InvalidChartData();

                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                    continue;

                var marker = path.LastIndexOf("_rels/", StringComparison.Ordinal);
                if (marker < 0 || marker != 0 && path[marker - 1] != '/')
                    throw InvalidChartData();
                var source = path[..marker] + path[(marker + "_rels/".Length)..^".rels".Length];
                if (source.Length == 0 ? path != RootRelationshipsPath : !zip.Contains(source))
                    throw InvalidChartData();
                foreach (var link in ReadChartPackageLinks(zip, path, source))
                    yield return link;
            }
        }

        private ChartPackageLink[] ReadChartPackageLinks(RawOfficeZip zip, string path, string source)
        {
            if (!zip.Contains(path))
                return [];
            if (zip.PartLength(path) > 128 * 1024 ||
                zip.ReadXml(path, _chartEditBudget, EmbeddedChartLimits.MaxXmlDepth).Root is not { } root ||
                root.Name != Relationships + "Relationships" || !OnlyAttributes(root))
                throw InvalidChartData();

            var ids = new HashSet<string>(StringComparer.Ordinal);
            return root.Elements().Select(element =>
            {
                if (element.Name != Relationships + "Relationship" || element.HasElements ||
                    !OnlyAttributes(element, "Id", "Type", "Target", "TargetMode") ||
                    (string?)element.Attribute("Id") is not { Length: > 0 and <= 128 } id || !ids.Add(id) ||
                    (string?)element.Attribute("Type") is not { Length: > 0 and <= 256 } type ||
                    (string?)element.Attribute("Target") is not { Length: > 0 and <= 2048 } target)
                    throw InvalidChartData();

                var mode = (string?)element.Attribute("TargetMode");
                if (mode == "External")
                    return new ChartPackageLink(source, id, type, null);
                if (mode is not (null or "Internal") || !IsPlainPartPath(target.TrimStart('/')) || target.StartsWith("//", StringComparison.Ordinal))
                    throw InvalidChartData();
                var origin = new Uri("/" + source, UriKind.Relative);
                var resolved = PackUriHelper.ResolvePartUri(origin, new Uri(target, UriKind.Relative)).OriginalString.TrimStart('/');
                if (!zip.Contains(resolved))
                    throw InvalidChartData();

                return new ChartPackageLink(source, id, type, zip.FindPartPath(resolved));
            }).ToArray();
        }

        private static bool IsPlainPartPath(string name) =>
            name.Length is > 0 and <= 2048 && !name.EndsWith('/') && !name.Contains("//", StringComparison.Ordinal) &&
            name.All(character => char.IsAsciiLetterOrDigit(character) || character is '/' or '-' or '_' or '.' or '[' or ']');

        private static bool OnlyAttributes(XElement element, params XName[] names) =>
            element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || names.Contains(attribute.Name));

        private static bool OnlyChildren(XElement element, XNamespace ns, params string[] names) =>
            element.Elements().All(child => child.Name.Namespace == ns && names.Contains(child.Name.LocalName));

        private static InvalidDataException InvalidChartData() =>
            new("This chart requires an unsupported embedded workbook or chart data source.");

        private Dictionary<string, Dictionary<CellAddress, ChartSheetCell>> ReadChartWorkbookCells(RawOfficeZip zip,
            out ChartSharedStrings? strings)
        {
            var s = SheetNamespace;
            var rel = (XNamespace)ChartRelationshipPrefix.TrimEnd('/');
            var types = zip.ReadXml(ContentTypesPath, _chartEditBudget, EmbeddedChartLimits.MaxXmlDepth).Root;
            if (types?.Name != ContentTypes + "Types" || !OnlyAttributes(types) ||
                !OnlyChildren(types, ContentTypes, "Default", "Override"))
                throw InvalidChartData();

            var overrides = types.Elements(ContentTypes + "Override").ToDictionary(
                element => !element.HasElements && OnlyAttributes(element, "PartName", "ContentType") &&
                    (string?)element.Attribute("PartName") is { Length: > 1 } path && path[0] == '/' &&
                    IsPlainPartPath(path[1..]) && zip.FindPartPath(path[1..]) == path[1..] ? path[1..] : throw InvalidChartData(),
                element => (string?)element.Attribute("ContentType"), StringComparer.OrdinalIgnoreCase);
            if (overrides.Values.Any(type => type is not (SpreadsheetContentPrefix + "sheet.main+xml" or
                    SpreadsheetContentPrefix + "worksheet+xml" or SpreadsheetContentPrefix + "sharedStrings+xml" or
                    SpreadsheetContentPrefix + "styles+xml" or SpreadsheetContentPrefix + "table+xml" or
                    "application/vnd.openxmlformats-officedocument.theme+xml" or
                    "application/vnd.openxmlformats-package.core-properties+xml" or
                    "application/vnd.openxmlformats-officedocument.extended-properties+xml")))
                throw InvalidChartData();

            var defaults = new HashSet<string>();
            foreach (var element in types.Elements(ContentTypes + "Default"))
            {
                var extension = (string?)element.Attribute("Extension");
                var contentType = (string?)element.Attribute("ContentType");
                if (element.HasElements || !OnlyAttributes(element, "Extension", "ContentType") ||
                    (extension, contentType) is not (("xml", "application/xml") or
                        ("rels", "application/vnd.openxmlformats-package.relationships+xml")) || !defaults.Add(extension))
                    throw InvalidChartData();
            }

            var packageLinks = ReadChartPackageLinks(zip).ToArray();
            if (packageLinks.Any(link => link.Target is null) ||
                packageLinks.Select(link => link.Target).Distinct(StringComparer.OrdinalIgnoreCase).Count() != packageLinks.Length)
                throw InvalidChartData();

            var links = packageLinks.ToLookup(link => link.Source, StringComparer.OrdinalIgnoreCase);
            var main = links[""].SingleOrDefault(link => link.Type == ChartRelationshipPrefix + "officeDocument")?.Target;
            if (main is null || overrides.GetValueOrDefault(main) != SpreadsheetContentPrefix + "sheet.main+xml" ||
                links[""].Any(link => link.Type is not (ChartRelationshipPrefix + "officeDocument" or
                    ChartRelationshipPrefix + "extended-properties" or
                    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties")))
                throw InvalidChartData();

            var workbook = zip.ReadXml(main, _chartEditBudget, EmbeddedChartLimits.MaxXmlDepth).Root;
            if (workbook?.Name != s + "workbook" ||
                !OnlyChildren(workbook, s, "fileVersion", "workbookPr", "bookViews", "sheets", "calcPr") ||
                OnlyElement(workbook, s + "sheets") is not { } sheetList || !OnlyChildren(sheetList, s, "sheet") ||
                HasUnsupportedWorkbookMarkup(workbook) ||
                links[main].Any(link => link.Type is not (ChartRelationshipPrefix + "worksheet" or
                    ChartRelationshipPrefix + "styles" or ChartRelationshipPrefix + "theme" or ChartRelationshipPrefix + "sharedStrings")))
                throw InvalidChartData();

            var sharedStrings = links[main].SingleOrDefault(link => link.Type == ChartRelationshipPrefix + "sharedStrings")?.Target;
            strings = null;
            if (sharedStrings is not null)
            {
                if (overrides.GetValueOrDefault(sharedStrings) != SpreadsheetContentPrefix + "sharedStrings+xml")
                    throw InvalidChartData();
                var document = zip.ReadXml(sharedStrings, _chartEditBudget, EmbeddedChartLimits.MaxXmlDepth);
                if (document.Root is not { } items ||
                    items.Name != s + "sst" || !OnlyChildren(items, s, "si"))
                    throw InvalidChartData();

                var entries = items.Elements().ToArray();
                strings = new(sharedStrings, document, entries, entries.Select(ReadPlainCellText).ToArray());
            }

            var sheets = new Dictionary<string, Dictionary<CellAddress, ChartSheetCell>>(StringComparer.OrdinalIgnoreCase);
            var sheetPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var sheetIds = new HashSet<int>();
            foreach (var sheet in sheetList.Elements())
            {
                var id = (string?)sheet.Attribute(rel + "id");
                var path = links[main].SingleOrDefault(link => link.Id == id && link.Type == ChartRelationshipPrefix + "worksheet")?.Target;
                if (sheets.Count == 8 || sheet.HasElements || !OnlyAttributes(sheet, "name", "sheetId", rel + "id", "state") ||
                    !TryChartIndex((string?)sheet.Attribute("sheetId"), out var sheetId) || sheetId == 0 || !sheetIds.Add(sheetId) ||
                    path is null || !sheetPaths.Add(path) ||
                    overrides.GetValueOrDefault(path) != SpreadsheetContentPrefix + "worksheet+xml" ||
                    (string?)sheet.Attribute("name") is not { Length: > 0 and <= 31 } name)
                    throw InvalidChartData();
                sheets.Add(name, ReadChartWorksheet(zip, path));
            }

            // An unused table relationship is harmless. Active tables require worksheet tableParts, which are excluded.
            if (sheets.Count == 0 || links[main].Count(link => link.Type == ChartRelationshipPrefix + "worksheet") != sheets.Count ||
                links.Any(group => group.Key.Length > 0 && group.Key != main &&
                    (!sheetPaths.Contains(group.Key) || group.Any(link => link.Target is null ||
                        link.Type != ChartRelationshipPrefix + "table" ||
                        overrides.GetValueOrDefault(link.Target) != SpreadsheetContentPrefix + "table+xml"))) ||
                zip.PartPaths.Any(path => path != ContentTypesPath && !path.EndsWith('/') &&
                    !path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && !overrides.ContainsKey(path)))
                throw InvalidChartData();

            if (strings is { } table && sheets.Values.SelectMany(cells => cells.Values).Any(source =>
                (string?)source.Cell.Attribute("t") == "s" &&
                (!TryChartIndex((string?)source.Cell.Element(s + "v"), out var index) || index >= table.Items.Length)))
                strings = table with { ValidReferences = false };

            return sheets;
        }

        private Dictionary<CellAddress, ChartSheetCell> ReadChartWorksheet(RawOfficeZip zip, string path)
        {
            var s = SheetNamespace;
            var document = zip.ReadXml(path, _chartEditBudget, EmbeddedChartLimits.MaxXmlDepth);
            var root = document.Root;
            if (root?.Name != s + "worksheet" || !OnlyChildren(root, s, "dimension", "sheetViews", "sheetFormatPr",
                    "cols", "sheetData", "printOptions", "pageMargins", "pageSetup", "headerFooter") ||
                HasUnsupportedWorkbookMarkup(root) ||
                OnlyElement(root, s + "sheetData") is not { } data || !OnlyChildren(data, s, "row"))
                throw InvalidChartData();

            var rows = new HashSet<int>();
            var cells = new Dictionary<CellAddress, ChartSheetCell>();
            foreach (var row in data.Elements())
            {
                if (!TryChartIndex((string?)row.Attribute("r"), out var rowIndex) || rowIndex is < 1 or > CellAddress.LastRow ||
                    !rows.Add(rowIndex) || !OnlyChildren(row, s, "c"))
                    throw InvalidChartData();

                foreach (var cell in row.Elements())
                {
                    if (cells.Count == 8_192 || !OnlyAttributes(cell, "r", "s", "t") ||
                        !OnlyChildren(cell, s, "v", "is") || cell.Elements().Skip(1).Any() ||
                        (string?)cell.Attribute("r") is not { Length: > 0 and <= 10 } address)
                        throw InvalidChartData();

                    var parsed = CellAddress.Parse(address);
                    if (parsed.Row != rowIndex || parsed.ToString() != address || !cells.TryAdd(parsed, new(document, path, cell)))
                        throw InvalidChartData();
                }
            }

            return cells;
        }

        private static bool HasUnsupportedWorkbookMarkup(XElement root) =>
            HasUnsupportedCompatibility(root) ||
            root.DescendantsAndSelf().Any(element => element.Name.Namespace != SheetNamespace ||
                element.Name.LocalName is "f" or "extLst" or "sheetProtection" or "workbookProtection" or "protectedRanges" ||
                element.Attributes().Any(attribute => attribute.Name.LocalName is "cm" or "vm" or "ph"));

        private static bool HasUnsupportedCompatibility(XElement root) =>
            root.DescendantsAndSelf().Attributes().Any(attribute => attribute.Name.Namespace == MarkupCompatibility &&
                (attribute.Parent != root || attribute.Name.LocalName != "Ignorable"));

        private static string? ReadPlainCellText(XElement container) =>
            container.Elements().Take(2).ToArray() is [var text] && text.Name == SheetNamespace + "t" &&
            text.Nodes().All(node => node is XText) && text.Value.Length <= BrowserWorkbookCharts.MaxLabel ? text.Value : null;

        private static string? ChartCellText(XElement cell, string?[] strings)
        {
            var s = SheetNamespace;
            var value = OnlyElement(cell, s + "v");
            return (string?)cell.Attribute("t") switch
            {
                "s" when value is { HasElements: false } && TryChartIndex(value.Value, out var index) && index < strings.Length
                    => strings[index],
                "inlineStr" when OnlyElement(cell, s + "is") is { } inline => ReadPlainCellText(inline),
                _ => null
            };
        }

        private static bool TryChartIndex(string? text, out int index) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out index);

        private static double? ChartNumber(string text) =>
            text.Length <= 32 && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
            double.IsFinite(number) && Math.Abs(number) <= MaxChartNumber ? number : null;

        private static string? FormatChartEditNumber(double number)
        {
            if (!double.IsFinite(number) || Math.Abs(number) > MaxChartNumber)
                return null;

            var text = number.ToString("G15", CultureInfo.InvariantCulture);
            return ExcelPlainValidation.TryExcelNumber(text, out var roundTrip) && roundTrip == number ? text : null;
        }

        private static EditableChartSeries[] ReadEditableChartSeries(XElement root, BrowserWorkbookChart projected,
            Dictionary<string, Dictionary<CellAddress, ChartSheetCell>> sheets, string?[] strings,
            Dictionary<ChartSheetCell, List<XElement>> labelCaches)
        {
            var c = SlideChartNamespace;
            var plot = OnlyElement(OnlyElement(root, c + "chart"), c + "plotArea") ?? throw InvalidChartData();
            var series = plot.Elements().Where(body => body.Name == c + "lineChart" || body.Name == c + "barChart" ||
                body.Name == c + "pieChart").SelectMany(body => body.Elements(c + "ser")).ToArray();
            if (series.Length != projected.Series.Length || root.Descendants(c + "ser").Count() != series.Length)
                throw InvalidChartData();

            var seriesIds = new HashSet<int>();
            var formulas = new HashSet<XElement>();
            var plotted = new HashSet<ChartSheetCell>();
            var labels = new HashSet<ChartSheetCell>();
            var result = new EditableChartSeries[series.Length];
            for (var index = 0; index < result.Length; index++)
            {
                var item = series[index];
                var values = projected.Series[index].Values;
                var count = values.Length;
                if (!TryChartIndex(ChartScalar(OnlyElement(item, c + "idx")), out var id) || !seriesIds.Add(id) ||
                    !TryChartIndex(ChartScalar(OnlyElement(item, c + "order")), out var order) || order != index ||
                    count != projected.Labels.Length || OnlyElement(item, c + "val") is not { } val ||
                    count == 0)
                    throw InvalidChartData();

                var plottedPoints = ReadReference(val, count, valuesOnly: true);
                var points = new ChartPointSource[count];
                for (var i = 0; i < count; i++)
                {
                    var (value, source, cellValue, number) = plottedPoints[i];
                    if (!plotted.Add(source) || cellValue is null || number != values[i])
                        throw InvalidChartData();
                    points[i] = new(value, source, cellValue, number);
                }

                ChartReferencePoint[]? categories = null;
                if (item.Element(c + "cat") is not null)
                {
                    categories = ReadReference(OnlyElement(item, c + "cat") ?? throw InvalidChartData(), count);
                    foreach (var point in categories)
                        TrackLabel(point);
                }

                ChartReferencePoint? name = null;
                if (item.Element(c + "tx") is not null)
                    name = ReadLabel(OnlyElement(item, c + "tx") ?? throw InvalidChartData(), "v");

                result[index] = new(id, points, name, categories);
            }

            foreach (var title in root.Descendants(c + "title"))
            {
                if (title.Element(c + "tx") is not null)
                    ReadLabel(OnlyElement(title, c + "tx") ?? throw InvalidChartData(), "rich");
            }
            if (plotted.Overlaps(labels) || !formulas.SetEquals(root.Descendants(c + "f")) ||
                root.Descendants().Count(element => element.Name.Namespace == c &&
                    element.Name.LocalName is "numRef" or "strRef" or "multiLvlStrRef") != formulas.Count)
                throw InvalidChartData();

            return result;

            ChartReferencePoint? ReadLabel(XElement label, string direct)
            {
                if (label.Elements().Take(2).ToArray() is [var content] && content.Name == c + direct)
                    return null;
                var point = ReadReference(label, 1)[0];
                TrackLabel(point);
                return point;
            }

            void TrackLabel(ChartReferencePoint point)
            {
                labels.Add(point.Source);
                if (point.CellValue is not null)
                    return;
                if (!labelCaches.TryGetValue(point.Source, out var caches))
                    labelCaches.Add(point.Source, caches = []);
                caches.Add(point.Value);
            }

            ChartReferencePoint[] ReadReference(XElement parent, int count, bool valuesOnly = false)
            {
                if (!OnlyAttributes(parent) || parent.Elements().Take(2).ToArray() is not [var reference] ||
                    reference.Name.Namespace != c || !OnlyAttributes(reference) ||
                    reference.Name.LocalName is not ("numRef" or "strRef" or "multiLvlStrRef") ||
                    valuesOnly && reference.Name != c + "numRef" ||
                    OnlyElement(reference, c + "f") is not { } formula || !OnlyAttributes(formula) || formula.HasElements ||
                    reference.Elements().Count() != 2 || !formulas.Add(formula))
                    throw InvalidChartData();

                var cacheName = reference.Name.LocalName switch
                {
                    "numRef" => "numCache",
                    "strRef" => "strCache",
                    _ => "multiLvlStrCache"
                };
                var cache = OnlyElement(reference, c + cacheName) ?? throw InvalidChartData();
                if (!OnlyAttributes(cache) || !TryChartIndex(ChartScalar(OnlyElement(cache, c + "ptCount")), out var savedCount) ||
                    savedCount != count || count is < 1 or > BrowserWorkbookCharts.MaxPoints)
                    throw InvalidChartData();

                var numeric = cacheName == "numCache";
                var points = cache;
                if (cacheName == "multiLvlStrCache")
                {
                    points = OnlyElement(cache, c + "lvl") ?? throw InvalidChartData();
                    if (!OnlyAttributes(points) || cache.Elements().Count() != 2 || !OnlyChildren(points, c, "pt"))
                        throw InvalidChartData();
                }
                else if (!OnlyChildren(cache, c, "ptCount", "pt", numeric ? "formatCode" : "pt") ||
                    cache.Elements(c + "formatCode").Count() > 1)
                    throw InvalidChartData();

                var indexed = new XElement?[count];
                foreach (var point in points.Elements(c + "pt"))
                {
                    if (!OnlyAttributes(point, "idx") || !TryChartIndex((string?)point.Attribute("idx"), out var i) ||
                        i >= count || indexed[i] is not null || point.Elements().Take(2).ToArray() is not [var value] ||
                        value.Name != c + "v" || !OnlyAttributes(value) || !value.Nodes().All(node => node is XText and not XCData) ||
                        value.Value.Length > BrowserWorkbookCharts.MaxLabel)
                        throw InvalidChartData();
                    indexed[i] = value;
                }

                var (sheetName, range) = ChartSourceRange(formula.Value);
                if (!sheets.TryGetValue(sheetName, out var cells) ||
                    range.End.Row - range.Start.Row + range.End.Column - range.Start.Column + 1 != count)
                    throw InvalidChartData();

                var result = new ChartReferencePoint[count];
                var position = 0;
                foreach (var address in range.Enumerate(count))
                {
                    if (indexed[position] is not { } cached || !cells.TryGetValue(address, out var source))
                        throw InvalidChartData();

                    if (numeric)
                    {
                        if ((string?)source.Cell.Attribute("t") is not (null or "n") ||
                            OnlyElement(source.Cell, SheetNamespace + "v") is not { } cellValue ||
                            !OnlyAttributes(cellValue) || !cellValue.Nodes().All(node => node is XText and not XCData) ||
                            ChartNumber(cached.Value) is not { } saved || ChartNumber(cellValue.Value) != saved)
                            throw InvalidChartData();
                        result[position++] = new(cached, source, cellValue, saved);
                    }
                    else
                    {
                        if (ChartCellText(source.Cell, strings) != cached.Value)
                            throw InvalidChartData();
                        result[position++] = new(cached, source, null, 0);
                    }
                }

                return result;
            }
        }

        private static string? ChartScalar(XElement? element) =>
            element is { HasElements: false } && OnlyAttributes(element, "val") ? (string?)element.Attribute("val") : null;

        private static (string Sheet, CellRange Range) ChartSourceRange(string formula)
        {
            var separator = formula.LastIndexOf('!');
            if (formula.Length > 96 || separator <= 0)
                throw InvalidChartData();

            var qualifier = formula[..separator];
            var sheet = qualifier;
            if (qualifier.Length >= 2 && qualifier[0] == '\'' && qualifier[^1] == '\'')
            {
                var escaped = qualifier[1..^1];
                sheet = escaped.Replace("''", "'", StringComparison.Ordinal);
                if (sheet.Replace("'", "''", StringComparison.Ordinal) != escaped)
                    throw InvalidChartData();
            }
            else if (!qualifier.All(character => char.IsLetterOrDigit(character) || character is '_' or '.'))
                throw InvalidChartData();

            var range = CellRange.Parse(formula[(separator + 1)..]);
            if (sheet.Length is 0 or > 31 || sheet.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 ||
                sheet.Any(char.IsControl) || range.Start.Row != range.End.Row && range.Start.Column != range.End.Column)
                throw InvalidChartData();

            return (sheet, range);
        }
    }
}
