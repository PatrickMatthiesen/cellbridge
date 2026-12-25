using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal sealed record WordTableEdit([property: JsonRequired] string Kind, [property: JsonRequired] int Source,
    int Row = 0, int Column = 0, int Rows = 1, int Columns = 1, double? Size = null, string? Color = null,
    int? TableIndex = null, int? Offset = null, bool? Enabled = null, string? Align = null,
    WordTableMarginsEdit? Margins = null);

internal static partial class WordEditingPackage
{
    internal static MemoryStream EditTable(Stream input, WordTableEdit edit) =>
        WithProjectionDocument(input, document => document.EditTable(edit), LayoutMode.ObjectEdit);

    private sealed partial class Document
    {
        private const string TableTargetError = "Choose a current Word table that can be edited.";
        private const string TableSizeError = "The edit exceeds the browser's Word table limits.";
        private const string TableMergeError = "The edit crosses a merged cell. Split that cell first.";
        private const int DefaultTableWidth = 9_360;

        private static readonly string[] CellPropertyOrder =
        [
            "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
            "textDirection", "tcFitText", "vAlign", "hideMark", "headers"
        ];

        private static readonly string[] TablePropertyOrder =
        [
            "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
            "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar",
            "tblLook", "tblCaption", "tblDescription"
        ];

        private static readonly string[] BorderOrder =
            ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl"];

        private sealed record TableEditGrid(XElement Table, XElement[] Rows, TableEditCell[][] Cells, int Columns)
        {
            public TableEditCell At(int row, int column) =>
                Cells[row].First(cell => column < cell.Column + cell.Span);
        }

        private sealed class TableEditCell(XElement element, int row, int column, int span, TableEditCell? owner)
        {
            public XElement Element { get; } = element;
            public int Row { get; } = row;
            public int Column { get; } = column;
            public int Span { get; } = span;
            public TableEditCell Owner => owner ?? this;
            public int Height { get; set; } = 1;
        }

        private bool CanEditTableProperties(XElement table, XElement? properties)
        {
            var grid = table.Element(W("tblGrid"));
            return UniqueTableProperties(properties, "tblW", "tblLayout", "bidiVisual", "jc", "tblCellMar") &&
                (properties?.Element(W("bidiVisual")) is not { } direction || IsOff(AttributeValue(direction))) &&
                (grid is null || !HasOtherNodes(grid) && grid.Elements().All(column =>
                    column.Name == W("gridCol") && !column.Nodes().Any()));
        }

        private bool UniqueTableProperties(XElement? properties, params string[] names) =>
            properties is null || !HasOtherNodes(properties) &&
            names.All(name => !properties.Elements(W(name)).Skip(1).Any());

        internal MemoryStream EditTable(WordTableEdit edit)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to edit it.");
            if (_trackChanges)
                throw new InvalidDataException("Use suggestions when Word Track Changes is on.");
            if (edit.Kind == "insert" && edit.TableIndex is null)
                return InsertTable(edit);
            if (edit.Kind == "insert" || edit.Offset is not null || edit.TableIndex < 0 ||
                (uint)edit.Source >= (uint)_blocks.Length || _blocks[edit.Source].Name != W("tbl") ||
                InTableEditRange(edit.Source) || InTableEditRange(edit.Source + 1))
                throw new InvalidDataException(TableTargetError);

            var (layout, budget, remainingText, originalText) = ProjectObjectLayout(edit.Source);
            var tableIndex = edit.TableIndex ?? 0;
            if (FindTable(layout.Table, tableIndex) is not { CanEditStructure: true } table)
                throw new InvalidDataException(TableTargetError);
            var block = _blocks[edit.Source];
            var target = tableIndex == 0 ? block : NestedTableBlocks(block).Where(child => child.Name == W("tbl"))
                .ElementAtOrDefault(tableIndex - 1) ?? throw new InvalidDataException(TableTargetError);
            var originalBudget = budget;
            TryChargeTableLayout(block, ReadDisplayText(block)!, ref originalBudget);
            if (edit.Kind == "deleteTable")
            {
                KeepNestedTables([target]);
                if (target != block)
                {
                    var cell = target.Parent!;
                    target.Remove();
                    if (cell.Elements().LastOrDefault()?.Name != W("p"))
                        cell.Add(new XElement(W("p")));
                    ValidateTableEdit(block, ref budget, remainingText + originalText, tableIndex: null);
                    KeepFollowingTableLayouts(edit.Source + 1, originalBudget, budget);
                }
                else if (_blocks.Length == 1)
                    block.ReplaceWith(new XElement(W("p")));
                else
                    block.Remove();
                return SaveDocumentForEditor();
            }

            var grid = ReadTableEditGrid(target, table.Columns.Length);
            switch (edit.Kind)
            {
                case "insertNested":
                    if (!table.CanInsertNestedTable)
                        throw new InvalidDataException(TableSizeError);
                    var cell = CellAt(grid, edit).Owner;
                    var cellWidth = ReadTableWidth(cell.Element.Element(W("tcPr"))?.Element(W("tcW")));
                    var width = cellWidth is { Unit: "twips" }
                        ? Math.Min(DefaultTableWidth, (int)cellWidth.Value)
                        : SpanWidth(table.Columns, cell.Column, cell.Span) ?? 2880;
                    cell.Element.Add(NewTable(edit, width), new XElement(W("p")));
                    break;
                case "insertRow":
                    InsertTableRow(grid, edit.Row, table);
                    break;
                case "insertColumn":
                    InsertTableColumn(grid, edit.Column, table);
                    break;
                case "deleteRow":
                    DeleteTableRow(grid, edit.Row);
                    break;
                case "deleteColumn":
                    DeleteTableColumn(grid, edit.Column, table);
                    break;
                case "merge":
                    MergeTableCells(grid, edit, table);
                    break;
                case "split":
                    SplitTableCell(grid, CellAt(grid, edit).Owner, table);
                    break;
                case "rowHeight":
                    CheckTableIndex(edit.Row, grid.Rows.Length);
                    var row = grid.Rows[edit.Row];
                    var height = new XElement(W("trHeight"), new XAttribute(W("val"), TableEditTwips(edit.Size)),
                        new XAttribute(W("hRule"), "atLeast"));
                    // Row properties use a choice group. Replacing in place keeps the original ordering.
                    var rowProperties = TableProperties(row, "trPr");
                    if (rowProperties.Element(W("trHeight")) is { } oldHeight)
                        oldHeight.ReplaceWith(height);
                    else
                        rowProperties.Add(height);
                    break;
                case "rowHeader" or "rowCantSplit":
                    SetTableRowFlag(grid, table, edit);
                    break;
                case "columnWidth":
                    ResizeTableColumn(grid, table, edit);
                    break;
                case "tableAlign":
                    SetTableAlignment(target, edit.Align);
                    break;
                case "cellPadding":
                    var padding = TableMarginTwips(edit.Size) ?? throw new InvalidDataException(TableMarginError);
                    SetTableMargins(TableProperties(target, "tblPr"), "tblCellMar", TablePropertyOrder,
                        new WordTablePadding(padding, padding, padding, padding));
                    break;
                case "cellVerticalAlign" or "cellMargins":
                    SetTableCellLayout(grid, CellAt(grid, edit).Owner, edit);
                    break;
                case "fill" or "border":
                    FormatTableCell(grid, CellAt(grid, edit).Owner, edit);
                    break;
                default:
                    throw new InvalidDataException("Choose a supported Word table edit.");
            }

            ValidateTableEdit(block, ref budget, remainingText + originalText, tableIndex);
            KeepFollowingTableLayouts(edit.Source + 1, originalBudget, budget);
            return SaveDocumentForEditor();
        }

        private bool InTableEditRange(int gap) =>
            gap > 0 && (BlockRanges[gap - 1].ContinuesRange || BlockRanges[gap - 1].ContinuesPermission);

        private MemoryStream InsertTable(WordTableEdit edit)
        {
            if (edit.Source < -1 || edit.Source >= _blocks.Length)
                throw new InvalidDataException(TableTargetError);
            if (_blocks.Length >= MaxParagraphs)
                throw new InvalidDataException(TableSizeError);
            var (gap, continuation) = edit.Offset is int offset ? LocateCaretInsertion(edit.Source, offset)
                : (edit.Source == -1 ? _blocks.Length : edit.Source + 1, null);
            if (InTableEditRange(gap))
                throw new InvalidDataException("Choose a position outside Word fields, annotations and permission ranges.");

            var table = NewTable(edit, DefaultTableWidth);
            var budget = new TableLayoutBudget();
            var remainingRuns = MaxRuns;
            var remainingText = MaxText;
            for (var index = 0; index < _blocks.Length; index++)
            {
                var range = BlockRanges[index];
                var paragraph = ProjectBlock(index, range, out var display);
                foreach (var run in paragraph.Runs)
                    CountRun(run, ref remainingRuns, ref remainingText);
                if (index < gap && range.Isolated && _blocks[index].Name == W("tbl") && display is not null)
                    TryChargeTableLayout(_blocks[index], display, ref budget);
            }
            if (continuation is not null)
            {
                var paragraph = ReadParagraph(gap + 1, continuation) ?? throw new InvalidDataException(CaretInsertionError);
                foreach (var run in paragraph.Runs)
                    CountRun(run, ref remainingRuns, ref remainingText);
            }
            if (remainingRuns == 0)
                throw new InvalidDataException(TableSizeError);
            var originalBudget = budget;
            ValidateTableEdit(table, ref budget, remainingText);
            KeepFollowingTableLayouts(gap, originalBudget, budget);
            PlaceInsertedBlock(gap, table, continuation);
            return SaveDocumentForEditor();
        }

        private XElement NewTable(WordTableEdit edit, int preferredWidth)
        {
            if (edit.Rows is < 1 or > MaxTableRows || edit.Columns is < 1 or > MaxTableColumns ||
                (long)edit.Rows * edit.Columns * 4 > MaxTableElements)
                throw new InvalidDataException(TableSizeError);
            var width = Math.Max(1, preferredWidth / edit.Columns);
            var properties = new XElement(W("tblPr"), TableWidthElement("tblW", width * edit.Columns),
                new XElement(W("tblBorders"), new[] { "top", "left", "bottom", "right", "insideH", "insideV" }
                    .Select(side => NewTableBorder(side, "808080"))),
                new XElement(W("tblLayout"), new XAttribute(W("type"), "fixed")),
                NewTableCellMargins(DefaultCellVerticalMargin, DefaultCellHorizontalMargin));
            return new XElement(W("tbl"), properties,
                new XElement(W("tblGrid"), Enumerable.Range(0, edit.Columns).Select(_ => NewGridColumn(width))),
                Enumerable.Range(0, edit.Rows).Select(_ =>
                    new XElement(W("tr"), Enumerable.Range(0, edit.Columns).Select(_ => NewTableCell(width)))));
        }

        private static WordTableLayout? FindTable(WordTableLayout? layout, int index) =>
            layout?.SelfAndDescendants().SingleOrDefault(table => table.TableIndex == index);

        private void ValidateTableEdit(XElement table, ref TableLayoutBudget budget, int remainingText, int? tableIndex = 0)
        {
            var text = ReadDisplayText(table);
            if (text is null || text.Length > remainingText || ReadTableLayout(table, text, ref budget) is not { } layout ||
                tableIndex is { } index && FindTable(layout, index) is not { CanEditStructure: true })
                throw new InvalidDataException(TableSizeError);
        }

        private void KeepFollowingTableLayouts(int index, TableLayoutBudget before, TableLayoutBudget after)
        {
            for (; index < _blocks.Length &&
                (after.RemainingElements < before.RemainingElements || after.RemainingText < before.RemainingText); index++)
            {
                var block = _blocks[index];
                if (block.Name != W("tbl") || !BlockRanges[index].Isolated || ReadDisplayText(block) is not { } text)
                    continue;
                var fitBefore = TryChargeTableLayout(block, text, ref before);
                var fitsAfter = TryChargeTableLayout(block, text, ref after);
                if (fitBefore && !fitsAfter)
                    throw new InvalidDataException(TableSizeError);
            }
        }

        private TableEditGrid ReadTableEditGrid(XElement table, int columns)
        {
            var rows = table.Elements(W("tr")).ToArray();
            var cells = new TableEditCell[rows.Length][];
            var active = new TableEditCell?[columns];
            for (var row = 0; row < rows.Length; row++)
            {
                var column = 0;
                var rowCells = new List<TableEditCell>();
                foreach (var element in rows[row].Elements(W("tc")))
                {
                    var properties = element.Element(W("tcPr"));
                    var span = ReadTableInteger(properties?.Element(W("gridSpan")), "val", MaxTableColumns) ?? 1;
                    var merge = properties?.Element(W("vMerge"));
                    var owner = merge is not null && AttributeValue(merge) != "restart" ? active[column] : null;
                    var cell = new TableEditCell(element, row, column, span, owner);
                    if (owner is not null)
                        owner.Height++;
                    active[column] = merge is null ? null : cell.Owner;
                    rowCells.Add(cell);
                    column += span;
                }
                cells[row] = rowCells.ToArray();
            }
            return new(table, rows, cells, columns);
        }

        private static void CheckTableIndex(int index, int limit)
        {
            if ((uint)index >= (uint)limit)
                throw new InvalidDataException("Choose a row or column within the Word table.");
        }

        private static TableEditCell CellAt(TableEditGrid grid, WordTableEdit edit)
        {
            CheckTableIndex(edit.Row, grid.Rows.Length);
            CheckTableIndex(edit.Column, grid.Columns);
            return grid.At(edit.Row, edit.Column);
        }

        private void InsertTableRow(TableEditGrid grid, int index, WordTableLayout table)
        {
            CheckTableIndex(index, grid.Rows.Length + 1);
            if (grid.Rows.Length == MaxTableRows)
                throw new InvalidDataException(TableSizeError);
            if (index < grid.Rows.Length && grid.Cells[index].Any(cell => cell.Owner.Row < index))
                throw new InvalidDataException(TableMergeError);

            var headerRows = table.Rows.TakeWhile(row => row.Header).Count();
            var header = index < headerRows;
            var bands = header ? null : ReadTableRowBands(grid, headerRows);
            var templateRow = Math.Min(index, (bands?.End ?? grid.Rows.Length) - 1);
            var row = new XElement(W("tr"), Enumerable.Range(0, grid.Columns).Select(column =>
                NewFormattedTableCell(grid.At(templateRow, column), table.Columns[column])));
            var properties = grid.Rows[templateRow].Element(W("trPr"));
            if (properties?.Element(W("cantSplit")) is { } cantSplit && !cantSplit.Nodes().Any() && IsToggleProperty(cantSplit))
                TableProperties(row, "trPr").Add(new XElement(cantSplit));
            // Inserting within the repeating group keeps its existing headers contiguous.
            if (header)
                TableProperties(row, "trPr").Add(new XElement(W("tblHeader")));
            if (properties?.Element(W("jc")) is { } alignment && IsSimpleValue(alignment))
                TableProperties(row, "trPr").Add(new XElement(alignment));
            if (bands is not null)
            {
                SetTableRowShading(row, bands.At(index));
                for (var following = index; following < bands.End; following++)
                    SetTableRowShading(grid.Rows[following], bands.At(following + 1));
            }
            if (index == grid.Rows.Length)
                grid.Rows[^1].AddAfterSelf(row);
            else
                grid.Rows[index].AddBeforeSelf(row);
        }

        private void DeleteTableRow(TableEditGrid grid, int index)
        {
            CheckTableIndex(index, grid.Rows.Length);
            if (grid.Rows.Length == 1)
                throw new InvalidDataException("Delete the Word table to remove its last row.");
            if (grid.Cells[index].Any(cell => cell.Owner.Height > 1))
                throw new InvalidDataException(TableMergeError);
            KeepNestedTables([grid.Rows[index]]);
            grid.Rows[index].Remove();
        }

        private void InsertTableColumn(TableEditGrid grid, int index, WordTableLayout table)
        {
            CheckTableIndex(index, grid.Columns + 1);
            if (grid.Columns == MaxTableColumns)
                throw new InvalidDataException(TableSizeError);
            if (index < grid.Columns && Enumerable.Range(0, grid.Rows.Length)
                .Any(row => grid.At(row, index).Column != index))
                throw new InvalidDataException(TableMergeError);

            var width = table.Columns[Math.Min(index, grid.Columns - 1)];
            var columns = EnsureTableGrid(grid.Table, table.Columns);
            if (index == grid.Columns)
                columns[^1].AddAfterSelf(NewGridColumn(width));
            else
                columns[index].AddBeforeSelf(NewGridColumn(width));

            for (var row = 0; row < grid.Rows.Length; row++)
            {
                var template = grid.At(row, Math.Min(index, grid.Columns - 1));
                var cell = NewFormattedTableCell(template, width);
                if (index == grid.Columns)
                    grid.Cells[row][^1].Element.AddAfterSelf(cell);
                else
                    grid.At(row, index).Element.AddBeforeSelf(cell);
            }
        }

        private void DeleteTableColumn(TableEditGrid grid, int index, WordTableLayout table)
        {
            CheckTableIndex(index, grid.Columns);
            if (grid.Columns == 1)
                throw new InvalidDataException("Delete the Word table to remove its last column.");
            var cells = Enumerable.Range(0, grid.Rows.Length).Select(row => grid.At(row, index)).ToArray();
            if (cells.Any(cell => cell.Span > 1 || cell.Owner.Height > 1))
                throw new InvalidDataException(TableMergeError);
            KeepNestedTables(cells.Select(cell => cell.Element));
            EnsureTableGrid(grid.Table, table.Columns)[index].Remove();
            foreach (var cell in cells)
                cell.Element.Remove();
        }

        private void MergeTableCells(TableEditGrid grid, WordTableEdit edit, WordTableLayout table)
        {
            var anchor = CellAt(grid, edit);
            if (edit.Rows < 1 || edit.Rows > grid.Rows.Length - edit.Row ||
                edit.Columns < 1 || edit.Columns > grid.Columns - edit.Column ||
                edit.Rows == 1 && edit.Columns == 1)
                throw new InvalidDataException("Choose a rectangle of at least two Word table cells to merge.");
            var endRow = edit.Row + edit.Rows;
            var endColumn = edit.Column + edit.Columns;
            var region = grid.Cells[edit.Row..endRow].Select(row =>
                row.Where(cell => cell.Column + cell.Span > edit.Column && cell.Column < endColumn).ToArray()).ToArray();
            if (region.SelectMany(row => row).Any(cell => cell.Column < edit.Column || cell.Column + cell.Span > endColumn ||
                cell.Owner.Row < edit.Row || cell.Owner.Row + cell.Owner.Height > endRow))
                throw new InvalidDataException(TableMergeError);
            KeepNestedTables(region.SelectMany(row => row).Select(cell => cell.Element));

            var width = SpanWidth(table.Columns, edit.Column, edit.Columns);
            ChangeCellSpan(anchor.Element, edit.Columns, width, edit.Rows == 1 ? null : "restart");
            var anchorParagraphs = anchor.Element.Elements(W("p")).Take(2).ToArray();
            var placeholder = anchorParagraphs is [var first] && !first.HasAttributes && !first.Nodes().Any() ? first : null;
            foreach (var row in region)
            {
                foreach (var cell in row.Where(cell => cell != anchor))
                {
                    if (cell.Owner == cell)
                    {
                        foreach (var paragraph in cell.Element.Elements(W("p")).Where(p => p.HasAttributes || p.Nodes().Any()).ToArray())
                        {
                            placeholder?.Remove();
                            placeholder = null;
                            paragraph.Remove();
                            anchor.Element.Add(paragraph);
                        }
                    }
                    if (cell == row[0] && cell.Row > edit.Row)
                    {
                        ChangeCellSpan(cell.Element, edit.Columns, width, "continue");
                        cell.Element.Elements(W("p")).Remove();
                        cell.Element.Add(new XElement(W("p")));
                    }
                    else
                        cell.Element.Remove();
                }
            }
        }

        private void KeepNestedTables(IEnumerable<XElement> elements)
        {
            if (elements.Any(element => element.Descendants(W("tbl")).Any()))
                throw new InvalidDataException("Delete nested Word tables individually before removing or merging cells that contain them.");
        }

        private void SplitTableCell(TableEditGrid grid, TableEditCell anchor, WordTableLayout table)
        {
            if (anchor.Span == 1 && anchor.Height == 1)
                throw new InvalidDataException("Choose a merged Word table cell to split.");
            for (var row = anchor.Row; row < anchor.Row + anchor.Height; row++)
            {
                var cell = grid.At(row, anchor.Column).Element;
                ChangeCellSpan(cell, 1, table.Columns[anchor.Column], null);
                XElement previous = cell;
                for (var column = anchor.Column + 1; column < anchor.Column + anchor.Span; column++)
                {
                    var newCell = NewTableCell(null);
                    if (cell.Element(W("tcPr")) is { } properties)
                        newCell.AddFirst(new XElement(properties));
                    ChangeCellSpan(newCell, 1, table.Columns[column], null);
                    previous.AddAfterSelf(newCell);
                    previous = newCell;
                }
            }
        }

        private void FormatTableCell(TableEditGrid grid, TableEditCell anchor, WordTableEdit edit)
        {
            if (edit.Color is not { Length: 7 } color || color[0] != '#' || !IsRgb(color.AsSpan(1)))
                throw new InvalidDataException("Use a Word table color in #RRGGBB format.");
            var hex = color[1..].ToUpperInvariant();
            for (var row = anchor.Row; row < anchor.Row + anchor.Height; row++)
            {
                var properties = TableProperties(grid.At(row, anchor.Column).Element, "tcPr");
                if (edit.Kind == "fill")
                {
                    SetTableProperty(properties,
                        new XElement(W("shd"), new XAttribute(W("val"), "clear"),
                            new XAttribute(W("color"), "auto"), new XAttribute(W("fill"), hex)), CellPropertyOrder);
                    continue;
                }

                var borders = properties.Element(W("tcBorders"));
                if (borders is null)
                {
                    borders = new XElement(W("tcBorders"));
                    SetTableProperty(properties, borders, CellPropertyOrder);
                }
                if (!UniqueTableProperties(borders, BorderOrder))
                    throw new InvalidDataException(TableTargetError);
                SetTableBorder(borders, "left", "start", hex);
                SetTableBorder(borders, "right", "end", hex);
                if (row == anchor.Row)
                    SetTableBorder(borders, "top", null, hex);
                if (row == anchor.Row + anchor.Height - 1)
                    SetTableBorder(borders, "bottom", null, hex);
            }
        }

        private void SetTableBorder(XElement borders, string side, string? logical, string hex)
        {
            var names = logical is not null && borders.Element(W(logical)) is not null ? new[] { logical, side } : [side];
            foreach (var name in names)
            {
                var edge = borders.Element(W(name));
                if (edge is null && name != names[0])
                    continue;
                if (ReadTableBorder(edge) is null or { Style: "none" })
                {
                    SetTableProperty(borders, NewTableBorder(name, hex), BorderOrder);
                    continue;
                }
                edge!.SetAttributeValue(W("color"), hex);
                edge.SetAttributeValue(W("themeColor"), null);
                edge.SetAttributeValue(W("themeTint"), null);
                edge.SetAttributeValue(W("themeShade"), null);
            }
        }

        private void ResizeTableColumn(TableEditGrid grid, WordTableLayout table, WordTableEdit edit)
        {
            CheckTableIndex(edit.Column, grid.Columns);
            var widths = (int?[])table.Columns.Clone();
            foreach (var cell in grid.Cells.SelectMany(row => row))
                if (cell.Span == 1 && widths[cell.Column] is not > 0 &&
                    ReadTableWidth(cell.Element.Element(W("tcPr"))?.Element(W("tcW"))) is { Unit: "twips" } width)
                    widths[cell.Column] = (int)width.Value;
            for (var column = 0; column < widths.Length; column++)
                if (widths[column] is not > 0)
                    widths[column] = DefaultTableWidth / grid.Columns;
            widths[edit.Column] = TableEditTwips(edit.Size);
            var total = widths.Sum(width => width.GetValueOrDefault());
            if (total > MaxTableTwips)
                throw new InvalidDataException(TableSizeError);
            var columns = EnsureTableGrid(grid.Table, widths);
            for (var index = 0; index < columns.Length; index++)
                columns[index].SetAttributeValue(W("w"), widths[index]);

            for (var row = 0; row < grid.Rows.Length; row++)
            {
                var cell = grid.At(row, edit.Column);
                SetTableProperty(TableProperties(cell.Element, "tcPr"),
                    TableWidthElement("tcW", SpanWidth(widths, cell.Column, cell.Span)), CellPropertyOrder);
            }
            var properties = TableProperties(grid.Table, "tblPr");
            SetTableProperty(properties, TableWidthElement("tblW", total), TablePropertyOrder);
            SetTableProperty(properties, new XElement(W("tblLayout"), new XAttribute(W("type"), "fixed")), TablePropertyOrder);
        }

        private static int TableEditTwips(double? size)
        {
            if (size is not (>= 1 and <= MaxTableTwips / 20d))
                throw new InvalidDataException("Use a Word table size between 1 and 1584 points.");
            return (int)Math.Round(size.Value * 20, MidpointRounding.AwayFromZero);
        }

        private static int? SpanWidth(int?[] widths, int from, int count)
        {
            var total = 0;
            foreach (var width in widths.AsSpan(from, count))
            {
                if (width is not > 0)
                    return null;
                total += width.Value;
            }
            return total <= MaxTableTwips ? total : null;
        }

        private XElement[] EnsureTableGrid(XElement table, int?[] widths)
        {
            var grid = table.Element(W("tblGrid"));
            if (grid is null)
            {
                grid = new XElement(W("tblGrid"));
                TableProperties(table, "tblPr").AddAfterSelf(grid);
            }
            grid.Add(widths.Skip(grid.Elements(W("gridCol")).Count()).Select(NewGridColumn));
            return grid.Elements(W("gridCol")).ToArray();
        }

        private XElement NewGridColumn(int? width) =>
            new(W("gridCol"), width is null ? null : new XAttribute(W("w"), width));

        private XElement NewTableCell(int? width) =>
            new(W("tc"), width is null ? null : new XElement(W("tcPr"), TableWidthElement("tcW", width)),
                new XElement(W("p")));

        private XElement TableWidthElement(string name, int? width) =>
            new(W(name), new XAttribute(W("type"), width is null ? "auto" : "dxa"), new XAttribute(W("w"), width ?? 0));

        private XElement NewTableCellMargins(int vertical, int horizontal) =>
            new(W("tblCellMar"), TableWidthElement("top", vertical),
                TableWidthElement(_word.NamespaceName == Strict ? "start" : "left", horizontal),
                TableWidthElement("bottom", vertical),
                TableWidthElement(_word.NamespaceName == Strict ? "end" : "right", horizontal));

        private XElement NewTableBorder(string side, string color) =>
            new(W(side), new XAttribute(W("val"), "single"), new XAttribute(W("sz"), 4), new XAttribute(W("color"), color));

        private void ChangeCellSpan(XElement cell, int span, int? width, string? merge)
        {
            var properties = TableProperties(cell, "tcPr");
            SetTableProperty(properties, TableWidthElement("tcW", width), CellPropertyOrder);
            if (span == 1)
                properties.Element(W("gridSpan"))?.Remove();
            else
                SetTableProperty(properties, new XElement(W("gridSpan"), new XAttribute(W("val"), span)), CellPropertyOrder);

            if (merge is null)
                properties.Element(W("vMerge"))?.Remove();
            else
                SetTableProperty(properties, new XElement(W("vMerge"), new XAttribute(W("val"), merge)), CellPropertyOrder);
        }

        private XElement TableProperties(XElement owner, string name)
        {
            if (owner.Element(W(name)) is { } existing)
                return existing;
            var properties = new XElement(W(name));
            if (name == "trPr" && owner.Element(W("tblPrEx")) is { } exceptions)
                exceptions.AddAfterSelf(properties);
            else
                owner.AddFirst(properties);
            return properties;
        }

        private static void SetTableProperty(XElement properties, XElement value, string[] order)
        {
            if (properties.Element(value.Name) is { } existing)
            {
                existing.ReplaceWith(value);
                return;
            }

            var rank = Array.IndexOf(order, value.Name.LocalName);
            var next = properties.Elements().FirstOrDefault(element =>
                element.Name.Namespace != value.Name.Namespace ||
                Array.IndexOf(order, element.Name.LocalName) is var position && (position < 0 || position > rank));
            if (next is null)
                properties.Add(value);
            else
                next.AddBeforeSelf(value);
        }
    }
}
