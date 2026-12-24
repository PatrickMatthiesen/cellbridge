using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal sealed record WordTableLayout(WordTableWidth? Width, string? Align, bool FixedLayout, int?[] Columns,
    WordTableRow[] Rows, bool CanEditStructure = false, int TableIndex = 0, bool CanInsertNestedTable = false)
{
    internal IEnumerable<WordTableCell> Cells() => Rows.SelectMany(row => row.Cells);

    internal IEnumerable<WordTableLayout> SelfAndDescendants()
    {
        yield return this;
        foreach (var cell in Cells())
        foreach (var nested in cell.NestedTables ?? [])
        foreach (var table in nested.Table.SelfAndDescendants())
            yield return table;
    }
}
internal sealed record WordTableWidth(double Value, string Unit);
internal sealed record WordTableRow(bool Header, WordTableCell[] Cells,
    [property: JsonPropertyName("cantSplit")] bool CantSplit = false, int? HeightTwips = null);
internal sealed record WordTableCell(int ColSpan, int RowSpan, WordTableWidth? Width, string? Fill, string? VerticalAlign,
    WordTablePadding? Padding, WordTableBorders? Borders, WordTableParagraph[] Paragraphs,
    WordNestedTable[]? NestedTables = null);
internal sealed record WordNestedTable(int BeforeParagraph, WordTableLayout Table);
internal sealed record WordTablePadding(int? Top, int? Right, int? Bottom, int? Left)
{
    internal WordTablePadding WithFallback(WordTablePadding fallback) =>
        new(Top ?? fallback.Top, Right ?? fallback.Right, Bottom ?? fallback.Bottom, Left ?? fallback.Left);
}
internal sealed record WordTableBorders(WordTableBorder? Top, WordTableBorder? Right, WordTableBorder? Bottom,
    WordTableBorder? Left);
internal sealed record WordTableBorder(string Style, double Points, string? Color);
internal sealed record WordTableParagraph(int Offset, string Style, string Align, WordRunProjection[] Runs,
    WordParagraphLayout? Layout, WordPictureLayout? Picture, double? LineSpacing, int? LineTwips,
    int? TableParagraph = null, bool CanEditText = false, bool CanEditRuns = false);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const int MaxTableColumns = 128;
        private const int MaxTableRows = 512;
        private const int MaxTableElements = 16_000;
        private const int MaxTableElementsPerDocument = 100_000;
        private const int MaxTableText = 32_768;
        private const int MaxTableTextPerDocument = 262_144;
        private const int MaxTableTwips = 31_680;
        private const int MaxTableDepth = 6;
        private const int DefaultCellVerticalMargin = 60;
        private const int DefaultCellHorizontalMargin = 144;
        private static readonly WordTablePadding EmptyCellPadding = new(null, null, null, null);
        private readonly Dictionary<string, TableStyleCantSplit> _tableStyleCantSplit = new(StringComparer.Ordinal);

        [Flags]
        private enum TableLook
        {
            FirstRow = 0x0020,
            LastRow = 0x0040,
            FirstColumn = 0x0080,
            LastColumn = 0x0100,
            NoHorizontalBands = 0x0200,
            NoVerticalBands = 0x0400,
            WordDefault = FirstRow | FirstColumn | NoVerticalBands
        }

        private static readonly (string Attribute, TableLook Flag)[] TableLookAttributes =
        [
            ("firstRow", TableLook.FirstRow), ("lastRow", TableLook.LastRow),
            ("firstColumn", TableLook.FirstColumn), ("lastColumn", TableLook.LastColumn),
            ("noHBand", TableLook.NoHorizontalBands), ("noVBand", TableLook.NoVerticalBands)
        ];

        private sealed record TableStyleCantSplit(TableLook Look, bool Default, Dictionary<string, bool> Conditions,
            bool UnknownCondition)
        {
            public bool ForRow(TableLook look, bool first, bool last, bool header)
            {
                if (UnknownCondition || Conditions.Count == 0)
                    return UnknownCondition || Default;

                var firstRow = look.HasFlag(TableLook.FirstRow);
                var lastRow = last && look.HasFlag(TableLook.LastRow);
                var firstColumn = look.HasFlag(TableLook.FirstColumn);
                var lastColumn = look.HasFlag(TableLook.LastColumn);

                // Corner conditions can override a row condition. Their cell membership is approximate here.
                if (first && firstRow && (firstColumn && KeepsTogether("nwCell") || lastColumn && KeepsTogether("neCell")) ||
                    lastRow && (firstColumn && KeepsTogether("swCell") || lastColumn && KeepsTogether("seCell")))
                    return true;

                if (lastRow && Conditions.TryGetValue("lastRow", out var lastRowValue))
                    return lastRowValue;
                if (firstRow && (first || header) && Conditions.TryGetValue("firstRow", out var firstRowValue))
                    return firstRowValue;

                // A band or column can keep the row together if its exact membership is unknown.
                return Default || firstColumn && KeepsTogether("firstCol") || lastColumn && KeepsTogether("lastCol") ||
                    !look.HasFlag(TableLook.NoHorizontalBands) && (KeepsTogether("band1Horz") || KeepsTogether("band2Horz")) ||
                    !look.HasFlag(TableLook.NoVerticalBands) && (KeepsTogether("band1Vert") || KeepsTogether("band2Vert"));
            }

            private bool KeepsTogether(string condition) => Conditions.GetValueOrDefault(condition);
        }

        private struct TableLayoutBudget()
        {
            public int RemainingElements = MaxTableElementsPerDocument;
            public int RemainingText = MaxTableTextPerDocument;
        }

        private sealed class TableCell(int column, int span, XElement? properties, WordTableParagraph[] paragraphs,
            WordNestedTable[]? nestedTables)
        {
            public int Column { get; } = column;
            public int Span { get; } = span;
            public int RowSpan { get; set; } = 1;
            public XElement? Properties { get; } = properties;
            public XElement? LastProperties { get; set; } = properties;
            public WordTableParagraph[] Paragraphs { get; } = paragraphs;
            public WordNestedTable[]? NestedTables { get; } = nestedTables;
        }

        private sealed class TableProjectionCursor
        {
            // Offsets and indexes are relative to the body table, including the contents of its nested tables.
            public int Offset;
            public int ParagraphIndex;
            public int TableIndex;
        }

        private IEnumerable<XElement> TableCellBlocks(XElement cell) =>
            cell.Elements().Where(child => child.Name == W("p") || child.Name == W("tbl"));

        private IEnumerable<XElement> NestedTableBlocks(XElement table, int depth = 1)
        {
            foreach (var cell in table.Elements(W("tr")).Elements(W("tc")))
            foreach (var child in TableCellBlocks(cell))
            {
                if (child.Name == W("p"))
                    yield return child;
                else if (depth < MaxTableDepth)
                {
                    yield return child;
                    foreach (var descendant in NestedTableBlocks(child, depth + 1))
                        yield return descendant;
                }
            }
        }

        private bool TryChargeTableLayout(XElement block, string visible, ref TableLayoutBudget budget)
        {
            if (budget.RemainingElements == 0 || visible.Length > MaxTableText || visible.Length > budget.RemainingText)
                return false;

            // Charge failed projections too. The browser only needs the original text when a table exceeds the budget.
            budget.RemainingText -= visible.Length;
            var remaining = Math.Min(MaxTableElements, budget.RemainingElements);
            foreach (var node in block.Descendants())
            {
                if (remaining-- == 0)
                    return false;
                budget.RemainingElements--;
                if (PreventsTableLayout(node))
                    return false;
            }
            return true;
        }

        private WordTableLayout? ReadTableLayout(XElement block, string visible, ref TableLayoutBudget budget)
        {
            if (!TryChargeTableLayout(block, visible, ref budget))
                return null;
            var cursor = new TableProjectionCursor();
            var layout = ReadTableLayout(block, visible, cursor, depth: 1, ancestorsEditable: true);
            return cursor.Offset == visible.Length ? layout : null;
        }

        private WordTableLayout? ReadTableLayout(XElement block, string visible, TableProjectionCursor cursor,
            int depth, bool ancestorsEditable)
        {
            if (depth > MaxTableDepth ||
                block.Elements().Any(child => child.Name != W("tblPr") && child.Name != W("tblGrid") && child.Name != W("tr")))
                return null;

            var properties = block.Element(W("tblPr"));
            var rowElements = block.Elements(W("tr")).ToArray();
            var columns = block.Element(W("tblGrid"))?.Elements(W("gridCol"))
                .Select(column => ReadTableTwips(column, "w")).ToArray() ?? [];
            if (rowElements.Length is 0 or > MaxTableRows || columns.Length > MaxTableColumns ||
                !PropertiesAllowDisplay(block, "tblPr", "tblStyle", _defaultTableStyleId, "table"))
                return null;

            var columnCount = columns.Length;
            var tableIndex = cursor.TableIndex++;
            var canEditTable = ancestorsEditable && !_locked && !_trackChanges && !HasOtherNodes(block) &&
                !block.Elements(W("tblPr")).Skip(1).Any() && !block.Elements(W("tblGrid")).Skip(1).Any();
            var tableStyleId = AttributeValue(properties?.Element(W("tblStyle"))) ?? _defaultTableStyleId;
            var splitStyle = ReadTableStyleCantSplit(tableStyleId);
            var tableLook = ReadTableLook(properties?.Element(W("tblLook")), splitStyle?.Look ?? TableLook.WordDefault);
            var tableStyles = ReadStyleInheritance(tableStyleId)?.Styles ?? [];
            var tablePadding = ReadTablePadding(properties, tableStyles, nested: depth > 1);
            var styleBorders = tableStyles.Elements(W("tblPr")).Elements(W("tblBorders")).ToArray();
            var rows = new List<(bool Header, bool CantSplit, int? Height, WordTablePadding Padding, List<TableCell> Cells)>(
                rowElements.Length);
            var canEditStructure = canEditTable && CanEditTableProperties(block, properties);
            int? rowColumns = null;
            var activeMerges = new Dictionary<int, TableCell>();
            var inHeaderRows = true;
            foreach (var row in rowElements)
            {
                if (rows.Count != 0 && !Consume("\n"))
                    return null;

                var rowProperties = row.Element(W("trPr"));
                if (row.Elements().Any(child => child.Name != W("trPr") && child.Name != W("tc") && child.Name != W("tblPrEx")) ||
                    HasTableGridSkip(rowProperties?.Element(W("gridBefore"))) ||
                    HasTableGridSkip(rowProperties?.Element(W("gridAfter"))))
                    return null;
                var header = rowProperties?.Element(W("tblHeader")) is { } repeat && IsOn(AttributeValue(repeat));
                inHeaderRows &= header;
                var rowExceptions = row.Element(W("tblPrEx"));
                var cantSplit = rowProperties?.Element(W("cantSplit")) is { } direct
                    ? !IsOff(AttributeValue(direct))
                    : splitStyle?.ForRow(ReadTableLook(rowExceptions?.Element(W("tblLook")), tableLook),
                        rows.Count == 0, rows.Count == rowElements.Length - 1, inHeaderRows) ?? false;
                var cells = new List<TableCell>();
                var nextMerges = new Dictionary<int, TableCell>();
                var column = 0;
                var canEditRow = canEditTable && !HasOtherNodes(row) &&
                    !row.Elements(W("trPr")).Skip(1).Any() && !row.Elements(W("tblPrEx")).Skip(1).Any();
                canEditStructure &= canEditRow && UniqueTableProperties(rowProperties, "trHeight", "tblHeader", "cantSplit");
                foreach (var cell in row.Elements(W("tc")))
                {
                    if (column != 0 && !Consume("\t"))
                        return null;

                    var cellProperties = cell.Element(W("tcPr"));
                    var gridSpan = cellProperties?.Element(W("gridSpan"));
                    var span = gridSpan is null ? 1 : ReadTableInteger(gridSpan, "val", MaxTableColumns);
                    if (span is null or 0 || column + span.Value > MaxTableColumns ||
                        cell.Elements().Any(child => child.Name != W("tcPr") && child.Name != W("p") && child.Name != W("tbl")) ||
                        cellProperties?.Element(W("hMerge")) is not null)
                        return null;

                    var canEditCell = canEditRow && !HasOtherNodes(cell) && !cell.Elements(W("tcPr")).Skip(1).Any();
                    canEditStructure &= canEditCell &&
                        UniqueTableProperties(cellProperties, "tcW", "gridSpan", "vMerge", "tcBorders", "shd", "vAlign", "tcMar");
                    var paragraphs = new List<WordTableParagraph>();
                    List<WordNestedTable>? nestedTables = null;
                    foreach (var child in TableCellBlocks(cell))
                    {
                        if ((paragraphs.Count != 0 || nestedTables is not null) && !Consume("\n"))
                            return null;
                        if (child.Name == W("tbl"))
                        {
                            var nested = ReadTableLayout(child, visible, cursor, depth + 1, canEditCell);
                            if (nested is null)
                                return null;
                            (nestedTables ??= []).Add(new(paragraphs.Count, nested));
                            continue;
                        }
                        var ordinal = cursor.ParagraphIndex++;
                        var display = ReadTableParagraph(child, cursor.Offset, canEditCell ? ordinal : null);
                        if (display is null)
                            return null;
                        foreach (var run in display.Runs)
                            if (!Consume(run.Text))
                                return null;
                        paragraphs.Add(display);
                    }

                    var merge = cellProperties?.Element(W("vMerge"));
                    if (merge is not null && AttributeValue(merge) is null or "continue")
                    {
                        if (nestedTables is not null || !activeMerges.TryGetValue(column, out var start) || start.Span != span ||
                            paragraphs.Any(p => p.Picture is not null || p.Runs.Any(run => run.Text.Length != 0)))
                            return null;
                        start.RowSpan++;
                        start.LastProperties = cellProperties;
                        nextMerges.Add(column, start);
                    }
                    else
                    {
                        var projected = new TableCell(column, span.Value, cellProperties, paragraphs.ToArray(), nestedTables?.ToArray());
                        cells.Add(projected);
                        if (AttributeValue(merge) == "restart")
                            nextMerges.Add(column, projected);
                        else if (merge is not null)
                            return null;
                    }
                    column += span.Value;
                }

                if (column == 0)
                    return null;
                rowColumns ??= column;
                canEditStructure &= column == rowColumns;
                activeMerges = nextMerges;
                columnCount = Math.Max(columnCount, column);
                var height = rowProperties?.Element(W("trHeight"));
                var rowPadding = ReadCellPadding(rowExceptions?.Element(W("tblCellMar"))).WithFallback(tablePadding);
                rows.Add((inHeaderRows, cantSplit, (string?)height?.Attribute(W("hRule")) == "auto"
                    ? null : ReadTableTwips(height, "val"), rowPadding, cells));
            }

            canEditStructure &= columnCount == rowColumns;
            Array.Resize(ref columns, columnCount);
            return new WordTableLayout(ReadTableWidth(properties?.Element(W("tblW"))),
                ProjectionAlignment(AttributeValue(properties?.Element(W("jc")))),
                (string?)properties?.Element(W("tblLayout"))?.Attribute(W("type")) == "fixed", columns,
                rows.Select((row, index) => new WordTableRow(row.Header,
                    row.Cells.Select(cell => ProjectTableCell(cell, properties, styleBorders, row.Padding, index, rows.Count,
                        columnCount)).ToArray(),
                    row.CantSplit, row.Height)).ToArray(), canEditStructure, tableIndex, canEditStructure && depth < MaxTableDepth);

            bool Consume(string text)
            {
                if (!visible.AsSpan(cursor.Offset).StartsWith(text.AsSpan(), StringComparison.Ordinal))
                    return false;
                cursor.Offset += text.Length;
                return true;
            }
        }

        private TableStyleCantSplit? ReadTableStyleCantSplit(string? id)
        {
            if (id is null)
                return null;
            if (_tableStyleCantSplit.TryGetValue(id, out var cached))
                return cached;

            XElement? property = null;
            XElement? look = null;
            var conditions = new Dictionary<string, bool>(StringComparer.Ordinal);
            var unknownCondition = false;
            foreach (var style in ReadStyleInheritance(id)?.Styles ?? [])
            {
                property ??= style.Element(W("trPr"))?.Element(W("cantSplit"));
                look ??= style.Element(W("tblPr"))?.Element(W("tblLook"));
                foreach (var condition in style.Elements(W("tblStylePr")))
                {
                    if (condition.Element(W("trPr"))?.Element(W("cantSplit")) is not { } cantSplit)
                        continue;
                    var keepTogether = !IsOff(AttributeValue(cantSplit));
                    var type = (string?)condition.Attribute(W("type"));
                    switch (type)
                    {
                        case "wholeTable": // Word ignores this condition.
                            break;
                        case "firstRow" or "lastRow" or "firstCol" or "lastCol" or "band1Horz" or "band2Horz" or
                            "band1Vert" or "band2Vert" or "nwCell" or "neCell" or "swCell" or "seCell":
                            conditions.TryAdd(type, keepTogether);
                            break;
                        default:
                            unknownCondition |= keepTogether;
                            break;
                    }
                }
            }
            return _tableStyleCantSplit[id] = new(ReadTableLook(look, TableLook.WordDefault),
                property is not null && !IsOff(AttributeValue(property)), conditions, unknownCondition);
        }

        private TableLook ReadTableLook(XElement? look, TableLook inherited)
        {
            if (look is null)
                return inherited;

            // Word uses the named attributes as a set, with omitted attributes on in that form.
            var hasNamedAttributes = false;
            TableLook named = 0;
            foreach (var (attribute, flag) in TableLookAttributes)
            {
                var value = (string?)look.Attribute(W(attribute));
                hasNamedAttributes |= value is not null;
                if (flag is TableLook.NoHorizontalBands or TableLook.NoVerticalBands ? IsOn(value) : !IsOff(value))
                    named |= flag;
            }
            if (hasNamedAttributes)
                return named;
            if (AttributeValue(look) is not { } mask)
                return TableLook.WordDefault;
            return ushort.TryParse(mask, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var bits)
                ? (TableLook)bits
                : TableLook.FirstRow | TableLook.LastRow | TableLook.FirstColumn | TableLook.LastColumn;
        }

        private bool PreventsTableLayout(XElement node)
        {
            if (node.Name == MarkupCompatibility + "AlternateContent")
                return true;
            if (node.Name.Namespace != _word)
                return false;
            var name = node.Name.LocalName;
            return name is "fldChar" or "fldSimple" or "instrText" or "delInstrText" or "delText" or
                "del" or "ins" or "moveFrom" or "moveTo" or "cellDel" or "cellIns" or "cellMerge" or
                "permStart" or "permEnd" or "commentReference" ||
                name.EndsWith("PrChange", StringComparison.Ordinal) || name == "tblGridChange" ||
                name.EndsWith("Start", StringComparison.Ordinal) && RangeStarts.Contains(name[..^5]) ||
                name.EndsWith("End", StringComparison.Ordinal) && RangeStarts.Contains(name[..^3]) ||
                name is "vanish" or "webHidden" or "specVanish" && !IsOff(AttributeValue(node));
        }

        private WordTableParagraph? ReadTableParagraph(XElement paragraph, int offset, int? ordinal)
        {
            if (!ParagraphAllowsDisplay(paragraph) || HasOtherNodes(paragraph))
                return null;
            foreach (var child in paragraph.Elements())
            {
                if (child.Name == W("pPr") || child.Name == W("r") ||
                    child.Name == W("proofErr") && !child.Nodes().Any())
                    continue;
                if (child.Name != W("hyperlink") || HasOtherNodes(child) ||
                    child.Elements().Any(inline => inline.Name != W("r")))
                    return null;
            }

            WordPictureLayout? picture = null;
            if (paragraph.Descendants(W("drawing")).Any())
            {
                picture = ReadPictureLayout(paragraph);
                if (picture is null)
                    return null;
            }

            var properties = paragraph.Element(W("pPr"));
            var canEditText = ordinal is not null && picture is null &&
                paragraph.Element(W("hyperlink")) is null && TryReadParagraphMarkers(paragraph) &&
                HasPlainParagraphProperties(paragraph, properties);
            // The text edit path can retain cached page breaks when a run's text is deleted.
            var canEditRuns = canEditText && !paragraph.Elements(W("r")).Elements(W("lastRenderedPageBreak")).Any();
            var runs = new List<WordRunProjection>();
            var runIndex = 0;
            foreach (var run in DisplayRuns(paragraph))
            {
                var textRun = run;
                if (run.Element(W("drawing")) is not null)
                {
                    textRun = new XElement(run);
                    textRun.Elements(W("drawing")).Remove();
                }
                if (ReadRun(textRun, runIndex++) is not { } projection)
                    return null;
                if (projection.Text.Length > 0)
                    runs.Add(canEditRuns ? projection : projection with { SourceRun = null });
            }
            if (picture is not null && runs.Count != 0)
                return null;

            var style = AttributeValue(properties?.Element(W("pStyle"))) ?? _defaultStyleId;
            var spacing = ReadLineSpacing(properties);
            if (ordinal is null && picture is { CanEdit: true })
                picture = picture with { CanEdit = false };
            return new WordTableParagraph(offset, ReadStyleKind(style), ReadAlignment(properties, style) ?? "left",
                runs.ToArray(), ReadParagraphLayout(paragraph), picture, spacing.Multiple, spacing.Twips,
                canEditText || picture is { CanEdit: true } ? ordinal : null, canEditText, canEditRuns);
        }

        private WordTablePadding ReadTablePadding(XElement? tableProperties, XElement[] styles, bool nested)
        {
            var tablePadding = nested ? ReadNestedCellPaddingFallback(styles) : EmptyCellPadding;
            var styleCellPadding = EmptyCellPadding;
            foreach (var style in styles.Reverse())
            {
                tablePadding = ReadCellPadding(style.Element(W("tblPr"))?.Element(W("tblCellMar"))).WithFallback(tablePadding);
                styleCellPadding = ReadCellPadding(style.Element(W("tcPr"))?.Element(W("tcMar"))).WithFallback(styleCellPadding);
            }
            return ReadCellPadding(tableProperties?.Element(W("tblCellMar")))
                .WithFallback(styleCellPadding.WithFallback(tablePadding));
        }

        private WordTablePadding ReadNestedCellPaddingFallback(XElement[] styles)
        {
            // Conditional margins depend on the row and table look. Leave fallback unset on sides they declare.
            var conditionalMargins = styles.SelectMany(style => style.Elements(W("tblStylePr")))
                .Where(condition => (string?)condition.Attribute(W("type")) != "wholeTable")
                .SelectMany(condition => condition.Elements(W("tblPr")).Elements(W("tblCellMar"))
                    .Concat(condition.Elements(W("tcPr")).Elements(W("tcMar"))))
                .ToArray();
            return new WordTablePadding(
                Fallback("top", DefaultCellVerticalMargin), Fallback("right", DefaultCellHorizontalMargin, "end"),
                Fallback("bottom", DefaultCellVerticalMargin), Fallback("left", DefaultCellHorizontalMargin, "start"));

            int? Fallback(string side, int value, string? logical = null) =>
                conditionalMargins.Any(margins => TableSide(margins, side, logical) is not null) ? null : value;
        }

        private WordTablePadding ReadCellPadding(XElement? margins)
        {
            if (margins is null)
                return EmptyCellPadding;
            return new WordTablePadding(Padding("top"), Padding("right", "end"), Padding("bottom"), Padding("left", "start"));

            int? Padding(string side, string? logical = null)
            {
                var margin = TableSide(margins, side, logical);
                return ((string?)margin?.Attribute(W("type"))) switch
                {
                    "nil" => 0,
                    null or "dxa" => ReadTableTwips(margin, "w"),
                    _ => null
                };
            }
        }

        private XElement? TableSide(XElement? source, string side, string? logical) =>
            (logical is null ? null : source?.Element(W(logical))) ?? source?.Element(W(side));

        private WordTableCell ProjectTableCell(TableCell cell, XElement? table, XElement[] styleBorders, WordTablePadding rowPadding,
            int row, int rowCount, int columnCount)
        {
            var properties = cell.Properties;
            var firstBorders = properties?.Element(W("tcBorders"));
            var lastBorders = cell.LastProperties?.Element(W("tcBorders"));
            var tableBorders = table?.Element(W("tblBorders"));
            var margins = ReadCellPadding(properties?.Element(W("tcMar"))).WithFallback(rowPadding);
            var borders = new WordTableBorders(
                Border(firstBorders, "top", row == 0 ? "top" : "insideH"),
                Border(firstBorders, "right", cell.Column + cell.Span == columnCount ? "right" : "insideV", "end"),
                Border(lastBorders, "bottom", row + cell.RowSpan == rowCount ? "bottom" : "insideH"),
                Border(firstBorders, "left", cell.Column == 0 ? "left" : "insideV", "start"));
            var shade = properties?.Element(W("shd")) ?? table?.Element(W("shd"));
            var align = AttributeValue(properties?.Element(W("vAlign"))) switch
            {
                "center" => "middle",
                "top" => "top",
                "bottom" => "bottom",
                _ => null
            };
            return new WordTableCell(cell.Span, cell.RowSpan, ReadTableWidth(properties?.Element(W("tcW"))),
                AttributeValue(shade) == "nil" ? null : ReadTableRgb(shade, "fill"), align,
                margins == EmptyCellPadding ? null : margins,
                borders is { Top: null, Right: null, Bottom: null, Left: null } ? null : borders,
                cell.Paragraphs, cell.NestedTables);

            WordTableBorder? Border(XElement? source, string side, string outerOrInside, string? logical = null)
            {
                var tableLogical = side == outerOrInside ? logical : null;
                var direct = ReadTableBorder(TableSide(source, side, logical)) ??
                    ReadTableBorder(TableSide(tableBorders, outerOrInside, tableLogical));
                if (direct is not null)
                    return direct;
                foreach (var style in styleBorders)
                    if (ReadTableBorder(TableSide(style, outerOrInside, tableLogical)) is { } inherited)
                        return inherited;
                return null;
            }
        }

        private bool HasTableGridSkip(XElement? skip) => skip is not null && ReadTableInteger(skip, "val", MaxTableColumns) != 0;

        private WordTableWidth? ReadTableWidth(XElement? width)
        {
            var value = (string?)width?.Attribute(W("w"));
            if ((string?)width?.Attribute(W("type")) == "pct")
            {
                var explicitPercent = value?.EndsWith('%') == true;
                var number = explicitPercent ? value.AsSpan(0, value!.Length - 1) : value.AsSpan();
                if (double.TryParse(number, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var parsed))
                {
                    var percent = explicitPercent ? parsed : parsed / 50;
                    if (percent is > 0 and <= 100)
                        return new WordTableWidth(percent, "percent");
                }
            }
            else if ((string?)width?.Attribute(W("type")) is null or "dxa" && ReadTableTwips(width, "w") is > 0 and var twips)
                return new WordTableWidth(twips, "twips");
            return null;
        }

        private int? ReadTableTwips(XElement? node, string attribute) => ReadTableInteger(node, attribute, MaxTableTwips);

        private int? ReadTableInteger(XElement? node, string attribute, int max) =>
            int.TryParse((string?)node?.Attribute(W(attribute)), NumberStyles.None, CultureInfo.InvariantCulture, out var value) &&
            value <= max ? value : null;

        private string? ReadTableRgb(XElement? element, string attribute) =>
            (string?)element?.Attribute(W(attribute)) is { } color && IsRgb(color) ? "#" + color.ToLowerInvariant() : null;

        private WordTableBorder? ReadTableBorder(XElement? element)
        {
            var style = AttributeValue(element) switch
            {
                "nil" or "none" => "none",
                "single" or "thick" => "solid",
                "double" or "triple" or "doubleWave" => "double",
                "dotted" => "dotted",
                "dashed" or "dashSmallGap" or "dotDash" or "dotDotDash" => "dashed",
                _ => null
            };
            return style is null ? null : new WordTableBorder(style,
                style == "none" ? 0 : (ReadTableInteger(element, "sz", 96) ?? 4) / 8d, ReadTableRgb(element, "color"));
        }
    }
}
