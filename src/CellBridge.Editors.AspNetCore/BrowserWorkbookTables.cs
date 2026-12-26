using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookTables
{
    private static readonly Regex TableName = new(@"\A[\p{L}_\\][\p{L}\p{M}\p{Nd}_.]{0,254}\z", RegexOptions.NonBacktracking);
    private static readonly Regex R1C1Reference = new(@"\AR[0-9]*C[0-9]*\z",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);

    internal static void Apply(WorkbookPart book, WorksheetPart sheet, BrowserWorkbookEdit edit,
        IEnumerable<CellRange> validations, Func<CellAddress, bool>? canRenameHeader)
    {
        if (!ExcelPlainTable.TryRange(edit.Range, out var range) ||
            !BrowserWorkbook.Grid.Contains(range.Start) || !BrowserWorkbook.Grid.Contains(range.End))
            throw BrowserWorkbook.InputError("Choose a range inside the browser grid.");

        if (edit.Kind == "border")
        {
            BrowserWorkbook.RejectValidationOverlap(validations, range);
            RejectMerges(sheet, range);
            ApplyBorders(book, sheet, range, edit.Color);
            return;
        }

        var tables = ReadTableEntries(sheet);
        if (edit.Kind == "createTable")
        {
            BrowserWorkbook.RejectValidationOverlap(validations, range);
            RejectOverlap(sheet, tables, range);
            Create(book, sheet, range, edit, canRenameHeader);
            return;
        }

        var targets = tables.Where(table => table.Range.Contains(range.Start)).Take(2).ToArray();
        if (targets is not [var target])
            throw BrowserWorkbook.InputError("Choose a cell inside one Excel table.");
        switch (edit.Kind)
        {
            case "resizeTable":
                BrowserWorkbook.RejectValidationOverlap(validations, target.Range);
                BrowserWorkbook.RejectValidationOverlap(validations, range);
                if (range == target.Range)
                    return;
                RejectOverlap(sheet, tables.Where(table => table != target), range);
                CheckStructure(book, sheet, target);
                Resize(book, sheet, target, range);
                break;
            case "deleteTable":
                BrowserWorkbook.RejectValidationOverlap(validations, target.Range);
                CheckStructure(book, sheet, target);
                ConvertToRange(sheet, target.Part);
                break;
            case "renameTable":
                if (range.Start != range.End)
                    throw BrowserWorkbook.InputError("Choose one cell inside the Excel table to rename.");
                RenameTable(book, sheet, target, edit.Name);
                break;
            case "styleTable":
                var table = Definition(target.Part);
                var style = edit.Type is null && edit.BandedRows is not null ? null : ChooseStyle(edit.Type);
                table.TableStyleInfo ??= new TableStyleInfo { ShowRowStripes = true };
                if (style is not null)
                    table.TableStyleInfo.Name = style;
                if (edit.BandedRows is { } banded)
                    table.TableStyleInfo.ShowRowStripes = banded;
                break;
            default:
                throw new InvalidDataException("Choose a supported Excel table operation.");
        }
    }

    private static TableEntry[] ReadTableEntries(WorksheetPart sheet)
    {
        var links = WorksheetRoot(sheet).Elements<TableParts>().Take(2).ToArray();
        var parts = sheet.TableDefinitionParts.ToArray();
        if (links.Length == 0 && parts.Length == 0)
            return [];
        if (links.Length != 1 || parts.Length == 0 ||
            links[0].ChildElements.Count != parts.Length ||
            links[0].Count?.Value is { } count && count != parts.Length)
            throw new InvalidDataException("The worksheet has inconsistent table references.");

        var ids = new HashSet<string>(parts.Select(sheet.GetIdOfPart), StringComparer.Ordinal);
        foreach (var link in links[0].ChildElements)
            if (link is not TablePart { Id.Value: { } id } || !ids.Remove(id))
                throw new InvalidDataException("The worksheet has inconsistent table references.");

        return parts.Select(part => new TableEntry(part, ReadRange(Definition(part).Reference))).ToArray();
    }

    private static void Create(WorkbookPart book, WorksheetPart sheet, CellRange range, BrowserWorkbookEdit edit,
        Func<CellAddress, bool>? canRenameHeader)
    {
        var workbook = book.Workbook ?? throw new InvalidDataException("The workbook has no workbook data.");
        var worksheet = WorksheetRoot(sheet);
        var existing = book.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Select(Definition).ToArray();
        if (existing.Length >= 128 || existing.Any(table => table.Id?.Value == uint.MaxValue))
            throw BrowserWorkbook.InputError("This workbook has reached the table limit. Remove a table before adding another.");

        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var table in existing)
        {
            names.Add(table.DisplayName?.Value ?? "");
            names.Add(table.Name?.Value ?? "");
        }
        foreach (var name in workbook.DefinedNames?.Elements<DefinedName>() ?? [])
            names.Add(name.Name?.Value ?? "");

        var displayName = edit.Name;
        if (string.IsNullOrEmpty(displayName))
        {
            var number = 1;
            do
            {
                displayName = "Table" + number.ToString(CultureInfo.InvariantCulture);
                number++;
            } while (names.Contains(displayName));
        }
        else if (!IsValidTableName(displayName) || names.Contains(displayName))
            throw BrowserWorkbook.InputError("Choose a unique table name without spaces or cell references, or leave it blank for an automatic name.");

        var style = edit.Type is null ? "TableStyleMedium2" : ChooseStyle(edit.Type);
        var cells = new SheetCells(sheet);
        RejectCalculatedRange(cells, range);
        var headers = ReadHeaders(book, sheet, cells, range, edit.Header, canRenameHeader, edit.HeaderRenames);
        var columns = new TableColumns();
        foreach (var header in headers)
            columns.Append(new TableColumn { Id = (uint)columns.ChildElements.Count + 1, Name = ExcelPackage.EncodeString(header) });
        columns.Count = (uint)headers.Length;

        var tablePart = sheet.AddNewPart<TableDefinitionPart>();
        var id = existing.Select(table => table.Id?.Value ?? 0).DefaultIfEmpty().Max() + 1;
        var definition = new Table
        {
            Id = id, Name = displayName, DisplayName = displayName, Reference = range.ToString(),
            HeaderRowCount = edit.Header ? 1U : 0U, TotalsRowShown = false
        };
        if (edit.Header)
            definition.AutoFilter = new AutoFilter { Reference = range.ToString() };
        definition.TableColumns = columns;
        definition.TableStyleInfo = new TableStyleInfo { Name = style, ShowRowStripes = true };
        tablePart.Table = definition;
        var links = worksheet.GetFirstChild<TableParts>();
        if (links is null)
        {
            links = new TableParts();
            worksheet.AddChild(links);
        }
        links.Append(new TablePart { Id = sheet.GetIdOfPart(tablePart) });
        links.Count = (uint)links.ChildElements.Count;
        cells.SaveDimensions();
    }

    private static bool IsValidTableName(string name) =>
        name.Length <= 255 && TableName.IsMatch(name) &&
        !name.Equals("R", StringComparison.OrdinalIgnoreCase) && !name.Equals("C", StringComparison.OrdinalIgnoreCase) &&
        !R1C1Reference.IsMatch(name) && !ExcelPlainTable.TryRange(name, out _);

    private static void Resize(WorkbookPart book, WorksheetPart sheet, TableEntry target, CellRange range)
    {
        var table = Definition(target.Part);
        var columns = table.TableColumns!;
        var originalColumns = columns.Elements<TableColumn>().ToArray();
        var hasHeader = table.HeaderRowCount?.Value != 0;
        var cells = new SheetCells(sheet);
        RejectCalculatedRange(cells, range);

        var names = hasHeader ? ReadHeaders(book, sheet, cells, range, true) : new string[Width(range)];
        var retained = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!hasHeader)
        {
            for (var index = 0; index < names.Length; index++)
            {
                var oldIndex = range.Start.Column + index - target.Range.Start.Column;
                if (oldIndex < originalColumns.Length)
                    retained.Add(names[index] = ExcelPackage.DecodeString(originalColumns[oldIndex].Name!.Value!));
            }
        }

        var lastId = originalColumns.Max(column => column.Id!.Value);
        columns.RemoveAllChildren<TableColumn>();
        for (var index = 0; index < names.Length; index++)
        {
            var oldIndex = range.Start.Column + index - target.Range.Start.Column;
            var column = oldIndex < originalColumns.Length ? originalColumns[oldIndex] :
                new TableColumn { Id = ++lastId };
            column.Name = ExcelPackage.EncodeString(names[index] ?? GenerateHeader(retained, index));
            columns.Append(column);
        }
        columns.Count = (uint)names.Length;
        var reference = range.ToString();
        table.Reference = reference;
        if (table.AutoFilter is { } filter)
            filter.Reference = reference;
        cells.SaveDimensions();
    }

    private static void ConvertToRange(WorksheetPart sheet, TableDefinitionPart part)
    {
        var links = WorksheetRoot(sheet).GetFirstChild<TableParts>()
            ?? throw new InvalidDataException("The worksheet has a missing table reference.");
        var id = sheet.GetIdOfPart(part);
        var reference = links.Elements<TablePart>().SingleOrDefault(link => link.Id?.Value == id)
            ?? throw new InvalidDataException("The worksheet has a missing table reference.");
        reference.Remove();
        if (links.HasChildren)
            links.Count = (uint)links.ChildElements.Count;
        else
            links.Remove();
        sheet.DeletePart(part);
    }

    private static void CheckStructure(WorkbookPart book, WorksheetPart sheet, TableEntry target)
    {
        var table = Definition(target.Part);
        var markup = XElement.Parse(table.OuterXml);
        if (!BrowserWorkbook.Grid.Contains(target.Range.Start) || !BrowserWorkbook.Grid.Contains(target.Range.End) ||
            target.Part.Parts.Any() || target.Part.ExternalRelationships.Any() ||
            table.TotalsRowCount?.Value > 0 || table.TotalsRowShown?.Value == true ||
            ExcelPlainTable.Read(markup, int.MaxValue) is null ||
            table.TableColumns!.Elements<TableColumn>().Any(column =>
                column.HasChildren || column.Id?.Value > uint.MaxValue - Width(BrowserWorkbook.Grid)))
            throw BrowserWorkbook.InputError("Open this table in Excel to change its structure.");

        if (HasTableDependencies(book, sheet, target))
            throw BrowserWorkbook.InputError("Open this workbook in Excel to change a table with dependent formulas or objects.");
    }

    private static bool HasTableDependencies(WorkbookPart book, WorksheetPart sheet, TableEntry target,
        Func<XElement, bool>? keepWorksheetFormula = null)
    {
        var table = Definition(target.Part);
        var names = TableNames(table);
        return TableDependencyNodes(book, target.Part).Any(dependency =>
            UsesTable(dependency.Node, names, table.Id!.Value, dependency.Part == sheet, target.Range) &&
            !(dependency.Part == sheet && keepWorksheetFormula?.Invoke(dependency.Node) == true));
    }

    private static Regex TableNames(Table table)
    {
        var names = new[] { table.DisplayName!.Value, table.Name?.Value }.Where(name => !string.IsNullOrEmpty(name))
            .Distinct(StringComparer.OrdinalIgnoreCase).Select(name => Regex.Escape(name!));
        return new Regex(@"(?<![\w.\\])(?:" + string.Join("|", names) + @")(?![\w.\\])",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    private static IEnumerable<OpenXmlPart> TableDependencyParts(WorkbookPart book)
    {
        var visited = new HashSet<Uri>();
        var pending = new Stack<OpenXmlPart>();
        pending.Push(book);
        while (pending.TryPop(out var part))
        {
            if (!visited.Add(part.Uri))
                continue;
            foreach (var link in part.Parts)
                pending.Push(link.OpenXmlPart);
            yield return part;
        }
    }

    private static IEnumerable<(OpenXmlPart Part, XElement Node)> TableDependencyNodes(WorkbookPart book,
        TableDefinitionPart? excludedTable = null)
    {
        foreach (var part in TableDependencyParts(book))
        {
            if (part == excludedTable || part is SharedStringTablePart or WorkbookStylesPart ||
                !part.ContentType.EndsWith("+xml", StringComparison.Ordinal))
                continue;
            XDocument document;
            using (var reader = BrowserWorkbook.OpenPartReader(part, BrowserWorkbook.Limits.MaxPartBytes))
                document = XDocument.Load(reader);
            foreach (var node in document.Descendants())
                if (IsTableFormula(node) || node.Name.LocalName is "worksheetSource" or "hyperlink" ||
                    node.Attributes().Any(attribute => attribute.Name.LocalName == "tableId"))
                    yield return (part, node);
        }
    }

    private static bool IsTableFormula(XElement node) => node.Name.LocalName is
        "f" or "formula" or "formula1" or "formula2" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula";

    private static bool UsesTable(XElement node, Regex name, uint tableId, bool sameSheet, CellRange range)
    {
        if (IdentifiesTableId(node, tableId) || UsesTableNameLocation(node, name))
            return true;
        if (!IsTableFormula(node))
            return false;
        var text = node.Value;
        if (name.IsMatch(text) || text.Contains("INDIRECT(", StringComparison.OrdinalIgnoreCase))
            return true;
        if (!sameSheet || !text.Contains('['))
            return false;
        if (node.Parent is { } parent && node.Name.LocalName == "f" && parent.Name.LocalName == "c")
            return !ExcelPlainTable.TryRange((string?)parent.Attribute("r"), out var cell) || range.Contains(cell.Start);
        return true;
    }

    private static bool IdentifiesTableId(XElement node, uint tableId) =>
        node.Attributes().Any(attribute => attribute.Name.LocalName == "tableId" &&
            uint.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var id) && id == tableId);

    private static bool UsesTableNameLocation(XElement node, Regex name) =>
        node.Name.LocalName == "worksheetSource" && node.Attribute("name") is { } source && name.IsMatch(source.Value) ||
        node.Name.LocalName == "hyperlink" && node.Attribute("location") is { } link && name.IsMatch(link.Value);

    private static string[] ReadHeaders(WorkbookPart book, WorksheetPart sheet, SheetCells cells, CellRange range,
        bool hasHeader, Func<CellAddress, bool>? canRenameHeader = null, BrowserTableHeaderRename[]? reviewedRenames = null)
    {
        var names = new string[Width(range)];
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var duplicates = new List<int>();
        var row = range.Start.Row;
        CellAddress HeaderAddress(int index) => new(row, range.Start.Column + index);
        if (hasHeader)
        {
            SharedStringItem[]? shared = null;
            for (var index = 0; index < names.Length; index++)
            {
                var address = HeaderAddress(index);
                var cell = cells.Find(address);
                if (cell is null)
                    continue;
                if (cell.CellFormula is not null || cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null)
                    throw BrowserWorkbook.InputError("Choose header cells with plain text or no value.");
                var text = cell.CellValue?.Text;
                if (cell.DataType?.Value == CellValues.InlineString)
                    text = BrowserWorkbook.ReadRichText(cell.InlineString);
                else if (cell.DataType?.Value == CellValues.SharedString)
                {
                    shared ??= book.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ToArray() ?? [];
                    if (!int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var item) || item >= shared.Length)
                        throw new InvalidDataException("A table header has an invalid shared text value.");
                    text = BrowserWorkbook.ReadRichText(shared[item]);
                }
                else if (!string.IsNullOrEmpty(text) && cell.DataType?.Value != CellValues.String)
                    throw BrowserWorkbook.InputError("Choose header cells with plain text or no value.");
                if (string.IsNullOrEmpty(text))
                    continue;
                text = ExcelPackage.DecodeString(text);
                if (text.Length > 255)
                    throw BrowserWorkbook.InputError("Table headers must be at most 255 characters.");
                if (!used.Add(text))
                {
                    if (canRenameHeader is null)
                        throw BrowserWorkbook.InputError("Table headers must be unique.");
                    if (!canRenameHeader(address))
                        throw BrowserWorkbook.InputError($"{address} is read-only and its duplicate header cannot be renamed.");
                    duplicates.Add(index);
                }
                names[index] = text;
            }
        }

        var worksheet = WorksheetRoot(sheet);
        var writes = new List<int>();
        for (var index = 0; index < names.Length; index++)
        {
            if (names[index] is not null)
                continue;
            names[index] = GenerateHeader(used, index);
            if (!hasHeader)
                continue;
            var address = HeaderAddress(index);
            if (worksheet.GetFirstChild<Hyperlinks>()?.Elements<Hyperlink>().Any(link =>
                    ReadRange(link.Reference).Contains(address)) == true)
                throw BrowserWorkbook.InputError("Choose table headers without blank hyperlink cells.");
            if (worksheet.GetFirstChild<DataValidations>()?.Elements<DataValidation>().Any(rule =>
                    rule.SequenceOfReferences?.Items.Any(reference => ReadRange(reference.Value).Contains(address)) == true) == true)
                throw BrowserWorkbook.InputError("Choose table headers outside validated input cells.");
            writes.Add(index);
        }

        var renames = new List<BrowserTableHeaderRename>();
        foreach (var index in duplicates)
        {
            var oldName = names[index];
            var newName = GenerateDuplicateHeader(used, oldName);
            names[index] = newName;
            writes.Add(index);
            renames.Add(new(HeaderAddress(index).ToString(), oldName, newName));
        }
        if (!renames.SequenceEqual(reviewedRenames ?? []))
            throw BrowserWorkbook.InputError("The header changes differ from the preview. Give the duplicate headers unique names and try again.");

        foreach (var index in writes)
        {
            var cell = cells.GetOrCreate(HeaderAddress(index));
            cell.DataType = CellValues.InlineString;
            cell.CellValue = null;
            cell.InlineString = new InlineString(new Text(ExcelPackage.EncodeString(names[index]))
                { Space = SpaceProcessingModeValues.Preserve });
        }
        if (writes.Count > 0 && book.Workbook is { } workbook)
            BrowserWorkbook.RequestRecalculation(workbook);
        return names;
    }

    private static string GenerateHeader(HashSet<string> names, int index)
    {
        string name;
        do
        {
            name = "Column" + (++index).ToString(CultureInfo.InvariantCulture);
        } while (!names.Add(name));
        return name;
    }

    private static string GenerateDuplicateHeader(HashSet<string> names, string original)
    {
        var number = 2;
        string name;
        do
        {
            var suffix = (number++).ToString(CultureInfo.InvariantCulture);
            var length = Math.Min(original.Length, 255 - suffix.Length);
            if (length < original.Length && char.IsHighSurrogate(original[length - 1]))
                length--;
            name = original[..length] + suffix;
        } while (!names.Add(name));
        return name;
    }

    private static string ChooseStyle(string? style) => style switch
    {
        "TableStyleMedium2" or "TableStyleMedium4" or "TableStyleMedium9" or "TableStyleLight1" => style,
        _ => throw new InvalidDataException("Choose a supported Excel table style.")
    };

    private static void RejectOverlap(WorksheetPart sheet, IEnumerable<TableEntry> tables, CellRange range)
    {
        RejectMerges(sheet, range);
        var worksheet = WorksheetRoot(sheet);
        if (tables.Any(table => ExcelPlainTable.Intersects(range, table.Range)) ||
            worksheet.GetFirstChild<AutoFilter>() is { } filter &&
            ExcelPlainTable.Intersects(range, ReadRange(filter.Reference)) ||
            worksheet.GetFirstChild<SortState>() is { } sort &&
            ExcelPlainTable.Intersects(range, ReadRange(sort.Reference)))
            throw BrowserWorkbook.InputError("Choose a range outside existing tables, filters, and sort ranges.");
    }

    private static void RejectMerges(WorksheetPart sheet, CellRange range)
    {
        if (WorksheetRoot(sheet).GetFirstChild<MergeCells>()?.Elements<MergeCell>().Any(merge =>
                ExcelPlainTable.Intersects(range, ReadRange(merge.Reference))) == true)
            throw BrowserWorkbook.InputError("Choose a range without merged cells.");
    }

    private static void RejectCalculatedRange(SheetCells cells, CellRange range)
    {
        if (cells.Entries.Any(entry => entry.Value.CellFormula is { } formula &&
            (formula.Reference?.Value is { } reference && ExcelPlainTable.Intersects(range, ReadRange(reference)) ||
            range.Contains(entry.Key) && (formula.FormulaType?.Value is { } type && type != CellFormulaValues.Normal ||
                formula.Text.Contains('[')))))
            throw BrowserWorkbook.InputError("Open this workbook in Excel to change a table over a calculated range.");
    }

    private static CellRange ReadRange(string? reference) => ExcelPlainTable.TryRange(reference, out var range)
        ? range : throw new InvalidDataException("The worksheet contains an invalid range.");

    private static Worksheet WorksheetRoot(WorksheetPart sheet) => sheet.Worksheet
        ?? throw new InvalidDataException("The worksheet has no worksheet data.");

    private static Table Definition(TableDefinitionPart part) => part.Table
        ?? throw new InvalidDataException("The worksheet has a missing table definition.");

    private static int Width(CellRange range) => range.End.Column - range.Start.Column + 1;

    private sealed record TableEntry(TableDefinitionPart Part, CellRange Range);

    private static void ApplyBorders(WorkbookPart book, WorksheetPart sheet, CellRange range, string? color)
    {
        if (color is not { Length: 7 } || color[0] != '#' || !color[1..].All(Uri.IsHexDigit))
            throw new InvalidDataException("Use a border color in #RRGGBB format.");
        const int maxCells = 26_000;
        if ((long)Width(range) * (range.End.Row - range.Start.Row + 1) > maxCells)
            throw new InvalidDataException("Choose at most 26,000 cells for a border edit.");

        var argb = "FF" + color[1..].ToUpperInvariant();
        var styles = book.WorkbookStylesPart ?? book.AddNewPart<WorkbookStylesPart>();
        var root = styles.Stylesheet ??= BrowserWorkbook.CreateDefaultStylesheet();
        root.Borders ??= new Borders();
        if (!root.Borders.HasChildren)
            root.Borders.Append(new Border());
        root.CellFormats ??= new CellFormats();
        if (!root.CellFormats.HasChildren)
            root.CellFormats.Append(new CellFormat());
        var borders = new StyleRecords<Border>(root.Borders);
        var formats = new StyleRecords<CellFormat>(root.CellFormats);
        var bases = root.CellStyleFormats?.Elements<CellFormat>().ToArray() ?? [];
        var cells = new SheetCells(sheet);
        var patches = new Dictionary<uint, uint>();
        foreach (var address in range.Enumerate(maxCells))
        {
            var original = cells.Style(address);
            if (!patches.TryGetValue(original, out var updated))
            {
                var format = (CellFormat)formats.Get(original).CloneNode(true);
                var baseIndex = format.FormatId?.Value ?? 0;
                var baseBorder = baseIndex < bases.Length ? bases[baseIndex].BorderId?.Value : null;
                var borderId = (format.ApplyBorder?.Value == false ? null : format.BorderId?.Value) ?? baseBorder ?? 0;
                var border = (Border)borders.Get(borderId).CloneNode(true);
                if (border.StartBorder is not null || border.EndBorder is not null)
                    throw new InvalidDataException("Open cells with directional borders in Excel to format them.");
                border.LeftBorder = new LeftBorder(new Color { Rgb = argb }) { Style = BorderStyleValues.Thin };
                border.RightBorder = new RightBorder(new Color { Rgb = argb }) { Style = BorderStyleValues.Thin };
                border.TopBorder = new TopBorder(new Color { Rgb = argb }) { Style = BorderStyleValues.Thin };
                border.BottomBorder = new BottomBorder(new Color { Rgb = argb }) { Style = BorderStyleValues.Thin };
                format.BorderId = borders.GetOrAppend(border);
                format.ApplyBorder = true;
                patches.Add(original, updated = formats.GetOrAppend(format));
            }
            cells.GetOrCreate(address).StyleIndex = updated;
        }
        root.Borders.Count = (uint)root.Borders.ChildElements.Count;
        root.CellFormats.Count = (uint)root.CellFormats.ChildElements.Count;
        cells.SaveDimensions();
    }

    private sealed class StyleRecords<T> where T : OpenXmlElement
    {
        private readonly OpenXmlCompositeElement _container;
        private readonly T[] _original;
        private readonly Dictionary<string, uint> _indices = new(StringComparer.Ordinal);

        internal StyleRecords(OpenXmlCompositeElement container)
        {
            _container = container;
            _original = container.Elements<T>().ToArray();
            for (var index = 0; index < _original.Length; index++)
                _indices.TryAdd(_original[index].OuterXml, (uint)index);
        }

        internal T Get(uint index) => index < _original.Length ? _original[index] :
            throw new InvalidDataException("A cell has an invalid workbook style.");

        internal uint GetOrAppend(T record)
        {
            var markup = record.OuterXml;
            if (!_indices.TryGetValue(markup, out var index))
            {
                if (_container.ChildElements.Count >= 65_490)
                    throw new InvalidDataException("The workbook has reached its cell style limit.");
                index = (uint)_container.ChildElements.Count;
                _container.Append(record);
                _indices.Add(markup, index);
            }
            return index;
        }
    }

    private sealed class SheetCells
    {
        private readonly Worksheet _worksheet;
        private readonly SheetData _data;
        private readonly SortedList<int, Row> _rows = [];
        private readonly Dictionary<CellAddress, Cell> _cells = [];
        private readonly Dictionary<int, uint> _columnStyles = [];
        private readonly List<(OpenXmlElement Element, string Coordinate)> _implicitCoordinates = [];
        private bool _added;

        internal SheetCells(WorksheetPart sheet)
        {
            _worksheet = WorksheetRoot(sheet);
            _data = _worksheet.GetFirstChild<SheetData>()
                ?? throw new InvalidDataException("The worksheet has no cell data.");
            var rowIndex = 0;
            foreach (var row in _data.Elements<Row>())
            {
                rowIndex = row.RowIndex is { } number ? (int)number.Value : rowIndex + 1;
                _rows.Add(rowIndex, row);
                if (row.RowIndex is null)
                    _implicitCoordinates.Add((row, rowIndex.ToString(CultureInfo.InvariantCulture)));
                var column = 0;
                foreach (var cell in row.Elements<Cell>())
                {
                    var address = cell.CellReference?.Value is { } reference
                        ? ReadRange(reference).Start : new CellAddress(rowIndex, column + 1);
                    column = address.Column;
                    _cells.Add(address, cell);
                    if (cell.CellReference is null)
                        _implicitCoordinates.Add((cell, address.ToString()));
                }
            }

            foreach (var column in _worksheet.Elements<Columns>().SelectMany(group => group.Elements<Column>()))
                for (var index = (int)(column.Min?.Value ?? 0); index <= Math.Min(column.Max?.Value ?? 0, BrowserWorkbook.Grid.End.Column); index++)
                    _columnStyles[index] = column.Style?.Value ?? 0;
        }

        internal IEnumerable<KeyValuePair<CellAddress, Cell>> Entries => _cells;

        internal Cell? Find(CellAddress address) => _cells.GetValueOrDefault(address);

        internal uint Style(CellAddress address)
        {
            if (Find(address)?.StyleIndex?.Value is { } explicitStyle)
                return explicitStyle;
            return _rows.TryGetValue(address.Row, out var row) && row.CustomFormat?.Value == true && row.StyleIndex is { } styled
                ? styled.Value : _columnStyles.GetValueOrDefault(address.Column);
        }

        internal Cell GetOrCreate(CellAddress address)
        {
            if (Find(address) is { } original)
                return original;
            if (!_added)
            {
                foreach (var (element, coordinate) in _implicitCoordinates)
                    element.SetAttribute(new OpenXmlAttribute("r", "", coordinate));
                _added = true;
            }

            if (!_rows.TryGetValue(address.Row, out var row))
            {
                row = new Row { RowIndex = (uint)address.Row };
                _rows.Add(address.Row, row);
                var index = _rows.IndexOfKey(address.Row);
                if (index + 1 < _rows.Count)
                    _data.InsertBefore(row, _rows.Values[index + 1]);
                else
                    _data.Append(row);
            }
            var cell = new Cell { CellReference = address.ToString() };
            var next = row.ChildElements.FirstOrDefault(child => child is not Cell other ||
                ReadRange(other.CellReference).Start.Column > address.Column);
            if (next is null)
                row.Append(cell);
            else
                row.InsertBefore(cell, next);
            row.Spans = null;
            _cells.Add(address, cell);
            return cell;
        }

        internal void SaveDimensions()
        {
            if (!_added)
                return;
            var first = new CellAddress(_cells.Keys.Min(address => address.Row), _cells.Keys.Min(address => address.Column));
            var last = new CellAddress(_cells.Keys.Max(address => address.Row), _cells.Keys.Max(address => address.Column));
            var dimension = _worksheet.GetFirstChild<SheetDimension>();
            if (dimension is null)
            {
                dimension = new SheetDimension();
                _worksheet.AddChild(dimension);
            }
            dimension.Reference = new CellRange(first, last).ToString();
        }
    }
}
