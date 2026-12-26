using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSlideTable(BrowserSlideTableRow[] Rows, double[] Columns, bool CanEdit,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool TextOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanSeparateObjects = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanCopy = false);
internal sealed record BrowserSlideTableRow(double Height, BrowserSlideTableCell[] Cells);
internal sealed record BrowserSlideTableCell(int Column, int RowSpan, int ColSpan, string Text, string? Fill, string? Border,
    string? TextColor = null, bool? Bold = null, BrowserSlideTableTextRun[]? TextRuns = null, string?[]? BorderColors = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideFormat? Format = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideTableParagraph[]? Paragraphs = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool FormatReadOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool FillReadOnly = false);
internal readonly record struct BrowserSlideTableTextRun(int Start, int Length, string? Color, bool? Bold,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideFormat? Format = null);
internal readonly record struct BrowserSlideTableParagraph(int Start, int Length, string Align);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int MaxTableAxis = 100;
        private const int MaxTableCells = 2_500;
        private const double MaxTableEditPoints = 4_096;
        private static readonly string[] TableEdges = ["lnL", "lnR", "lnT", "lnB"];
        private static readonly Guid MediumStyle2Accent1 = new("5C22544A-7EE6-4342-B048-85BDC9FD1C3A");
        private const string TransparentTablePaint = "#00000000";

        private readonly record struct TableRegion(int Row, int Column, int Rows, int Columns);

        private sealed record TableGrid(XElement ColumnGrid, XElement[] Rows, XElement[] Columns, XElement[][] Cells,
            TableRegion?[,] Merges);

        private sealed record TableStyle(string Accent, string Body, string Band, string Dark, string Light,
            bool FirstRow, bool LastRow, bool FirstColumn, bool LastColumn, bool BandRows, bool BandColumns)
        {
            public bool IsHeading(int row, int column, int rows, int columns) =>
                FirstRow && row == 0 || LastRow && row == rows - 1 ||
                FirstColumn && column == 0 || LastColumn && column == columns - 1;

            public bool IsBanded(int row, int column) =>
                BandRows && (row + (FirstRow ? 1 : 0)) % 2 == 0 ||
                BandColumns && (column + (FirstColumn ? 1 : 0)) % 2 == 0;
        }

        private string TableUri => A.NamespaceName[..A.NamespaceName.LastIndexOf('/')] + "/table";

        private XElement? NativeTable(XElement frame)
        {
            var data = OnlyElement(OnlyElement(frame, A + "graphic"), A + "graphicData");
            return (string?)data?.Attribute("uri") == TableUri && data!.Elements().Take(2).Count() == 1
                ? data.Element(A + "tbl") : null;
        }

        private void IndexTextOnlyTables(Slide slide)
        {
            // Count all identities, including ones in groups and unsupported content.
            var duplicateIdentities = slide.Tree.Descendants(P + "cNvPr").Where(identity => slide.AmbiguousIds.Contains(Id(identity)));
            foreach (var identities in duplicateIdentities.GroupBy(Id))
            {
                if (identities.Key > int.MaxValue ||
                    identities.Take(3).ToArray() is not [var first, var second] ||
                    TopLevelShape(first) is not { } left || TopLevelShape(second) is not { } right)
                    continue;

                if (right.Name == P + "graphicFrame")
                    (left, right) = (right, left);
                if (left.Name == P + "graphicFrame" && right.Name == P + "sp" && NativeTable(left) is not null)
                    slide.TextOnlyTables.Add(identities.Key, left);
            }

            XElement? TopLevelShape(XElement identity) =>
                identity.Parent?.Parent is { } shape && shape.Parent == slide.Tree && ShapeProperties(shape) == identity
                    ? shape : null;
        }

        private TableGrid? ReadTableGrid(XElement table)
        {
            if (OnlyElement(table, A + "tblGrid") is not { } columnGrid)
                return null;

            var rows = table.Elements(A + "tr").Take(MaxTableAxis + 1).ToArray();
            var columns = columnGrid.Elements(A + "gridCol").Take(MaxTableAxis + 1).ToArray();
            if (!ValidTableSize(rows.Length, columns.Length) ||
                rows.Any(row => Number(row, "h") is not > 0) || columns.Any(column => Number(column, "w") is not > 0))
                return null;

            var cells = rows.Select(row => row.Elements(A + "tc").Take(columns.Length + 1).ToArray()).ToArray();
            if (cells.Any(row => row.Length != columns.Length || row.Any(cell =>
                cell.Elements(A + "txBody").Skip(1).Any() || cell.Elements(A + "tcPr").Skip(1).Any())))
                return null;

            var merges = new TableRegion?[rows.Length, columns.Length];
            for (var row = 0; row < rows.Length; row++)
            {
                for (var column = 0; column < columns.Length; column++)
                {
                    var cell = cells[row][column];
                    var horizontal = (string?)cell.Attribute("hMerge");
                    var vertical = (string?)cell.Attribute("vMerge");
                    if (!IsValidFlip(horizontal) || !IsValidFlip(vertical))
                        return null;

                    if (merges[row, column] is { } covered)
                    {
                        if (IsOn(horizontal) != (column > covered.Column) || IsOn(vertical) != (row > covered.Row))
                            return null;
                        continue;
                    }

                    var rowSpan = cell.Attribute("rowSpan") is null ? 1 : Number(cell, "rowSpan") ?? 0;
                    var colSpan = cell.Attribute("gridSpan") is null ? 1 : Number(cell, "gridSpan") ?? 0;
                    if (IsOn(horizontal) || IsOn(vertical) || rowSpan < 1 || rowSpan > rows.Length - row ||
                        colSpan < 1 || colSpan > columns.Length - column)
                        return null;
                    if (rowSpan == 1 && colSpan == 1)
                        continue;

                    var region = new TableRegion(row, column, rowSpan, colSpan);
                    for (var r = row; r < row + rowSpan; r++)
                    {
                        for (var c = column; c < column + colSpan; c++)
                        {
                            if (merges[r, c] is not null)
                                return null;
                            merges[r, c] = region;
                        }
                    }
                }
            }
            return new(columnGrid, rows, columns, cells, merges);
        }

        private static bool ValidTableSize(int rows, int columns) =>
            rows is >= 1 and <= MaxTableAxis && columns is >= 1 and <= MaxTableAxis && rows * columns <= MaxTableCells;

        private bool CanEditTable(XElement frame, GroupFrame? parent) =>
            !_locked && parent is not { Locked: true } and not { ResizeLocked: true } &&
            TryReadObjectLocks(frame, out var locks) && !HasObjectLock(locks, "noDrilldown") &&
            !HasObjectLock(locks, "noResize") && !HasObjectLock(locks, "noChangeAspect");

        private BrowserShape? ReadTableShape(Slide slide, XElement frame, int id, bool project, GroupFrame? parent,
            ref int remainingText, ref int remainingParagraphs, out bool incomplete)
        {
            incomplete = true;
            var transform = OnlyElement(frame, P + "xfrm");
            if (NativeTable(frame) is not { } native || ReadTableGrid(native) is not { } grid ||
                !HasValidOrientation(transform) || ReadBounds(transform) is not { } bounds)
                return null;

            var x = bounds.X;
            var y = bounds.Y;
            BrowserSlideMatrix? matrix = null;
            BrowserSlideDrawing? drawing = null;
            if (parent is not null)
            {
                if (ReadGroupedShapeTransform(transform, bounds, parent) is not { } world)
                    return null;
                (x, y, matrix) = (world.X, world.Y, world.Matrix);
            }
            else
            {
                var rotation = (Number(transform, "rot") ?? 0) / 60_000d;
                var flipHorizontal = IsOn((string?)transform!.Attribute("flipH"));
                var flipVertical = IsOn((string?)transform.Attribute("flipV"));
                if (rotation != 0 || flipHorizontal || flipVertical)
                    drawing = new(null, null, null, 0, rotation, flipHorizontal, flipVertical,
                        null, null, null, null, null, null);
            }

            var tableProperties = native.Element(A + "tblPr");
            var style = project ? ReadTableStyle(slide, tableProperties, out incomplete) : null;
            var textOnly = slide.TextOnlyTables.GetValueOrDefault((uint)id) == frame;
            incomplete |= textOnly;
            var fontSize = double.PositiveInfinity;
            var rows = project ? new BrowserSlideTableRow[grid.Rows.Length] : null;
            for (var row = 0; row < grid.Rows.Length; row++)
            {
                var cells = project ? new List<BrowserSlideTableCell>() : null;
                for (var column = 0; column < grid.Columns.Length; column++)
                {
                    var cell = grid.Cells[row][column];
                    var region = grid.Merges[row, column] ?? new TableRegion(row, column, 1, 1);
                    var visible = region.Row == row && region.Column == column;
                    var text = project && visible ? new TableTextProjection() : null;
                    var heading = style?.IsHeading(row, column, grid.Rows.Length, grid.Columns.Length) == true;
                    var textColor = heading ? style!.Light : style?.Dark;
                    var body = cell.Element(A + "txBody");
                    var count = 0;
                    foreach (var paragraph in body?.Elements(A + "p") ?? [])
                    {
                        if (count++ != 0)
                        {
                            remainingText--;
                            text?.Text.Append('\n');
                        }
                        remainingText -= text is null ? ReadParagraphText(paragraph, null) :
                            ReadTableParagraph(slide, body!, paragraph, text, heading, textColor, ref incomplete,
                                ref fontSize);
                        if (--remainingParagraphs < 0 || remainingText < 0)
                            throw new InvalidDataException("The presentation exceeds the browser's text limit.");
                    }
                    if (count == 0 && --remainingParagraphs < 0)
                        throw new InvalidDataException("The presentation exceeds the browser's text limit.");
                    if (text is null)
                        continue;

                    var properties = cell.Element(A + "tcPr");
                    var styleFill = heading ? style!.Accent : style?.IsBanded(row, column) == true ? style.Band : style?.Body;
                    var fill = TablePaint(slide, FindFill(properties), styleFill, ref incomplete);
                    var border = style?.Light;
                    string?[]? borderColors = null;
                    if (properties?.HasElements == true)
                    {
                        var colors = new string?[TableEdges.Length];
                        for (var edge = 0; edge < colors.Length; edge++)
                            colors[edge] = TablePaint(slide, FindFill(properties.Element(A + TableEdges[edge])), border, ref incomplete);
                        border = colors.FirstOrDefault(color => color is not null);
                        if (colors.Any(color => color != border))
                            borderColors = colors;
                    }
                    cells!.Add(new(column, region.Rows, region.Columns, text.Text.ToString(), fill, border,
                        textColor, heading ? true : null, text.Runs?.ToArray(), borderColors, text.Format,
                        text.MixedAlignment ? text.Paragraphs!.ToArray() : null, !CanFormatTableText(body), !CanSetTableFill(properties)));
                }

                if (rows is not null)
                    rows[row] = new(Number(grid.Rows[row], "h")!.Value / EmuPerPoint, cells!.ToArray());
            }
            if (rows is null)
                return null;

            var columns = grid.Columns.Select(column => Number(column, "w")!.Value / EmuPerPoint).ToArray();
            var editable = CanEditTable(frame, parent);
            // Imported frames can have placeholder extents. Use the grid extent for top-level display.
            var width = parent is null ? DisplayTableExtent(grid.Columns, "w", bounds.Width) : bounds.Width;
            var height = parent is null ? DisplayTableExtent(grid.Rows, "h", bounds.Height) : bounds.Height;
            var canSeparate = textOnly && editable && SeparableShapeIdentity(slide, (uint)id) is not null;
            var canCopy = editable && !textOnly && id > 0 && IsUnlockedTopLevelObject(slide, frame) &&
                !ReferencesObject(slide, (uint)id) && CanCopyTableText(grid) && CanCopyMarkup(frame);
            return new(id, x, y, width, height, double.IsFinite(fontSize) ? fontSize : 18, false, null, [], null, drawing,
                GroupMatrix: matrix, GroupPath: parent?.Path, Table: new(rows, columns, editable, textOnly, canSeparate, canCopy),
                GroupTransform: editable && parent is not null && TryReadObjectLocks(frame, out var locks)
                    ? GroupObjectTransform(parent, locks, isTable: true) : null);
        }

        private static double DisplayTableExtent(XElement[] items, string attribute, double frameExtent)
        {
            var points = items.Sum(item => (long)Number(item, attribute)!.Value) / EmuPerPoint;
            return points is > 0 and <= MaxTableEditPoints ? points : frameExtent;
        }

        private TableStyle? ReadTableStyle(Slide slide, XElement? properties, out bool incomplete)
        {
            incomplete = true;
            if (properties?.Element(A + "tableStyle") is not null)
                return null;
            var value = (string?)properties?.Element(A + "tableStyleId");
            if (value is null)
            {
                incomplete = false;
                return null;
            }
            if (!Guid.TryParse(value, out var id))
                return null;
            if (id == Guid.Empty)
            {
                incomplete = false;
                return null;
            }

            // MS-OE376 defines the Medium Style 2 fills with 20% and 40% tints.
            if (id != MediumStyle2Accent1 ||
                Scheme("accent1") is not { } accent || Scheme("accent1", 20000) is not { } body ||
                Scheme("accent1", 40000) is not { } band || Scheme("dk1") is not { } dark || Scheme("lt1") is not { } light)
                return null;

            incomplete = false;
            return new(accent, body, band, dark, light, Flag("firstRow"), Flag("lastRow"),
                Flag("firstCol"), Flag("lastCol"), Flag("bandRow"), Flag("bandCol"));

            bool Flag(string name) => IsOn((string?)properties?.Attribute(name));
            string? Scheme(string name, int? tint = null) =>
                ResolveDrawingColor(slide, new XElement(A + "schemeClr", new XAttribute("val", name),
                    tint is { } amount ? new XElement(A + "tint", new XAttribute("val", amount)) : null), null);
        }

        private string? TablePaint(Slide slide, XElement? fill, string? inherited, ref bool incomplete)
        {
            if (fill is null)
                return inherited;
            if (fill.Name == A + "noFill")
                return TransparentTablePaint;
            var color = DrawingColor(slide, fill, null);
            incomplete |= color is null;
            return color;
        }

        internal void EditTable(BrowserSlideEdit edit)
        {
            var slide = _slides[edit.Slide];
            if (edit.Kind == "tableInsert")
            {
                InsertTable(slide, edit);
                MarkChanged(slide.Path);
                return;
            }

            var formatText = edit.Kind == "tableTextFormat";
            if (formatText)
                ValidateTableTextFormat(edit);

            // Some imported tables share an ID with a text shape. An explicit table target
            // lets us change just the frame without renumbering either object.
            XElement? frame;
            if (edit.SlideId is { } slideId)
            {
                if (slideId != slide.Id || edit.Shape is not (> 0 and { } tableId) ||
                    edit is not { Text: null, Data: null, Target: null, ExtraProperties: null or { Count: 0 } } ||
                    SeparableShapeIdentity(slide, (uint)tableId) is null)
                    throw new InvalidDataException("Select an editable table on this slide.");
                frame = slide.TextOnlyTables[(uint)tableId];
            }
            else
                frame = FindSlideObject(slide, edit.Shape);
            if (frame is null && edit.Shape is > 0 and { } id && (formatText || edit is
                {
                    Kind: "tableText", X: null, Y: null, Width: null, Height: null,
                    Type: null, Data: null, Color: null, Rows: 1, Columns: 1, Target: null, Positions: null,
                    ExtraProperties: null or { Count: 0 }
                }))
                frame = slide.TextOnlyTables.GetValueOrDefault((uint)id);
            if (frame?.Name != P + "graphicFrame" || !TryReadGroupParent(slide, frame, out var parent) ||
                !CanEditTable(frame, parent) || NativeTable(frame) is not { } table ||
                ReadTableGrid(table) is not { } grid || OnlyElement(frame, P + "xfrm") is not { } transform ||
                !HasValidOrientation(transform) || ReadBounds(transform) is not { } bounds ||
                parent is not null && ReadGroupedShapeTransform(transform, bounds, parent) is null)
                throw new InvalidDataException("Select an editable table.");

            switch (edit.Kind)
            {
                case "transform":
                    if (edit is not { Width: null, Height: null, Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1 } ||
                        !TryReadSlideObjectLocks(slide, frame, out var locks))
                        throw new InvalidDataException("Only a position can be set for this table.");
                    if (!TransformObject(frame, locks, isTable: true, parent, edit))
                        return;
                    break;
                case "tableDelete":
                    if (parent is not null)
                        throw new InvalidDataException("Open the presentation in PowerPoint to delete a table inside a group.");
                    DeleteTable(slide, frame);
                    break;
                case "tableInsertRow":
                case "tableDeleteRow":
                case "tableInsertColumn":
                case "tableDeleteColumn":
                    ChangeTableAxis(grid, transform, edit);
                    break;
                case "tableRowHeight":
                    ResizeTableAxis(grid.Rows, transform, edit.Row, edit.Height, "h", "cy");
                    break;
                case "tableColumnWidth":
                    ResizeTableAxis(grid.Columns, transform, edit.Column, edit.Width, "w", "cx");
                    break;
                case "tableTextFormat":
                    if (!EditTableCell(grid, edit))
                        return;
                    break;
                case "tableText":
                case "tableMerge":
                case "tableSplit":
                case "tableFill":
                case "tableBorder":
                    EditTableCell(grid, edit);
                    break;
                default:
                    throw new InvalidDataException("Choose a supported table edit.");
            }
            if (parent is not null && (ReadBounds(transform) is not { } updated ||
                ReadGroupedShapeTransform(transform, updated, parent) is null))
                throw new InvalidDataException("The resized table exceeds the presentation coordinate range.");
            MarkChanged(slide.Path);
        }

        private void DeleteTable(Slide slide, XElement frame)
        {
            var id = Id(ShapeProperties(frame));
            if (slide.Tree.Document!.Descendants().Any(element =>
                element.Name.Namespace == P && uint.TryParse((string?)element.Attribute("spid"), out var target) && target == id ||
                (element.Name == A + "stCxn" || element.Name == A + "endCxn") && Id(element) == id))
                throw new InvalidDataException("The table cannot be deleted here because the slide refers to it.");
            frame.Remove();
            slide.Ids.Remove(id);
        }

        private void InsertTable(Slide slide, BrowserSlideEdit edit)
        {
            if (!ValidTableSize(edit.Rows, edit.Columns))
                throw new InvalidDataException("Use up to 100 rows and columns and 2,500 cells per table.");
            var x = TablePosition(edit.X ?? _width * 0.1);
            var y = TablePosition(edit.Y ?? _height * 0.1);
            var width = TableSize(edit.Width ?? Math.Clamp(_width * 0.7, edit.Columns, MaxTableEditPoints), edit.Columns);
            var height = TableSize(edit.Height ?? Math.Clamp(edit.Rows * 32d, edit.Rows,
                Math.Clamp(_height * 0.75, edit.Rows, MaxTableEditPoints)), edit.Rows);

            var id = NextObjectId(slide);
            var frame = new XElement(P + "graphicFrame",
                new XElement(P + "nvGraphicFramePr",
                    NewObjectIdentity(id, "Table"),
                    new XElement(P + "cNvGraphicFramePr"), new XElement(P + "nvPr")),
                new XElement(P + "xfrm", new XElement(A + "off", new XAttribute("x", x), new XAttribute("y", y)),
                    new XElement(A + "ext", new XAttribute("cx", width), new XAttribute("cy", height))),
                new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", TableUri),
                    new XElement(A + "tbl", new XElement(A + "tblPr"),
                        new XElement(A + "tblGrid", Enumerable.Range(0, edit.Columns).Select(column =>
                            new XElement(A + "gridCol", new XAttribute("w", Share(width, edit.Columns, column))))),
                        Enumerable.Range(0, edit.Rows).Select(row =>
                            NewTableRow(Share(height, edit.Rows, row), edit.Columns))))));

            if (slide.Tree.Element(P + "extLst") is { } extension)
                extension.AddBeforeSelf(frame);
            else
                slide.Tree.Add(frame);
            slide.Ids.Add(id);
        }

        private static int Share(int total, int count, int index) => total / count + (index < total % count ? 1 : 0);

        private static int TablePosition(double points)
        {
            if (!ValidCoordinate(points, isExtent: false))
                throw new InvalidDataException("Use a table position within the presentation coordinate range.");
            return (int)Math.Round(points * EmuPerPoint);
        }

        private static int TableSize(double? points, int minimum = 1)
        {
            if (points is not { } size || !double.IsFinite(size) || size < minimum || size > MaxTableEditPoints)
                throw new InvalidDataException($"Use a table size between {minimum} and 4,096 points.");
            return (int)Math.Round(size * EmuPerPoint);
        }

        private XElement NewTableRow(int height, int columns) =>
            new(A + "tr", new XAttribute("h", height), Enumerable.Range(0, columns).Select(_ => NewTableCell()));

        private XElement NewTableCell() =>
            new(A + "tc", NewTableTextBody(), new XElement(A + "tcPr"));

        private XElement NewTableTextBody() =>
            new(A + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p"));

        private void ResizeTableAxis(XElement[] axis, XElement transform, int index, double? points,
            string measure, string extent)
        {
            if ((uint)index >= axis.Length)
                throw new InvalidDataException("Select an existing table row or column.");
            axis[index].SetAttributeValue(measure, TableSize(points));
            SetTableExtent(transform, axis, measure, extent);
        }

        private void SetTableExtent(XElement transform, IEnumerable<XElement> axis, string measure, string extent)
        {
            var size = axis.Sum(element => (long)Number(element, measure)!.Value);
            if (size > int.MaxValue)
                throw new InvalidDataException("The resized table exceeds the presentation coordinate range.");
            transform.Element(A + "ext")!.SetAttributeValue(extent, size);
        }

        private void ChangeTableAxis(TableGrid grid, XElement transform, BrowserSlideEdit edit)
        {
            var isRow = edit.Kind is "tableInsertRow" or "tableDeleteRow";
            var insert = edit.Kind is "tableInsertRow" or "tableInsertColumn";
            var index = isRow ? edit.Row : edit.Column;
            var axis = isRow ? grid.Rows : grid.Columns;
            var measure = isRow ? "h" : "w";
            if ((uint)index > axis.Length || !insert && (index == axis.Length || axis.Length == 1))
                throw new InvalidDataException("Select a valid table row or column. A table needs at least one of each.");

            var newLength = axis.Length + (insert ? 1 : -1);
            if (!ValidTableSize(isRow ? newLength : grid.Rows.Length, isRow ? grid.Columns.Length : newLength))
                throw new InvalidDataException("Use up to 100 rows and columns and 2,500 cells per table.");

            var affected = new List<TableRegion>();
            for (var row = 0; row < grid.Rows.Length; row++)
            {
                for (var column = 0; column < grid.Columns.Length; column++)
                {
                    if (grid.Merges[row, column] is not { } merge || merge.Row != row || merge.Column != column)
                        continue;
                    var start = isRow ? row : column;
                    var span = isRow ? merge.Rows : merge.Columns;
                    if (index >= start + span || index < start || insert && index == start)
                        continue;

                    if (!insert && index == start && span > 1)
                    {
                        // The merge survives this deletion. Move its anchor into the surviving grid.
                        var survivor = grid.Cells[isRow ? row + 1 : row][isRow ? column : column + 1];
                        survivor.ReplaceWith(new XElement(grid.Cells[row][column]));
                    }
                    if (span > 1 || insert)
                        affected.Add(isRow ? merge with { Rows = span + (insert ? 1 : -1) } :
                            merge with { Columns = span + (insert ? 1 : -1) });
                }
            }

            if (insert)
            {
                var size = Number(axis[Math.Min(index, axis.Length - 1)], measure)!.Value;
                if (isRow)
                    InsertTableItem(grid.Rows, index, NewTableRow(size, grid.Columns.Length));
                else
                {
                    InsertTableItem(grid.Columns, index,
                        new XElement(A + "gridCol", new XAttribute("w", size)));
                    for (var row = 0; row < grid.Rows.Length; row++)
                        InsertTableItem(grid.Cells[row], index, NewTableCell());
                }
            }
            else
            {
                axis[index].Remove();
                if (!isRow)
                    foreach (var cells in grid.Cells)
                        cells[index].Remove();
            }

            var rows = isRow ? grid.ColumnGrid.Parent!.Elements(A + "tr").ToArray() : grid.Rows;
            var updatedCells = rows.Select(row => row.Elements(A + "tc").ToArray()).ToArray();
            foreach (var merge in affected)
                WriteTableMerge(updatedCells, merge);
            SetTableExtent(transform, isRow ? rows : grid.ColumnGrid.Elements(A + "gridCol"), measure, isRow ? "cy" : "cx");
        }

        private static void InsertTableItem(XElement[] items, int index, XElement item)
        {
            if (index < items.Length)
                items[index].AddBeforeSelf(item);
            else
                items[^1].AddAfterSelf(item);
        }

        private bool EditTableCell(TableGrid grid, BrowserSlideEdit edit)
        {
            if ((uint)edit.Row >= grid.Rows.Length || (uint)edit.Column >= grid.Columns.Length)
                throw new InvalidDataException("Select a cell in the table.");
            var region = grid.Merges[edit.Row, edit.Column] ?? new TableRegion(edit.Row, edit.Column, 1, 1);
            if (region.Row != edit.Row || region.Column != edit.Column)
                throw new InvalidDataException("Select the first cell of the merged region.");

            var cell = grid.Cells[edit.Row][edit.Column];
            switch (edit.Kind)
            {
                case "tableTextFormat":
                    return FormatTableCells(grid, edit);
                case "tableText":
                    ReplaceTableText(cell, edit.Text);
                    break;
                case "tableFill":
                    FillTableCells(grid, edit, region);
                    break;
                case "tableBorder":
                    SetTableColor(cell, edit.Color, border: true);
                    break;
                case "tableMerge":
                    MergeTableCells(grid, edit);
                    break;
                case "tableSplit":
                    for (var row = region.Row; row < region.Row + region.Rows; row++)
                        for (var column = region.Column; column < region.Column + region.Columns; column++)
                            WriteTableMerge(grid.Cells, new TableRegion(row, column, 1, 1));
                    break;
            }
            return true;
        }

        private bool CanSetTableFill(XElement? properties)
        {
            var fills = properties?.Elements().Where(IsFill).Take(2).ToArray();
            return fills is null or [] || fills is [var fill] && (fill.Name == A + "solidFill" || fill.Name == A + "noFill");
        }

        private void FillTableCells(TableGrid grid, BrowserSlideEdit edit, TableRegion anchor)
        {
            if (edit.Rows < 1 || edit.Columns < 1 || edit.Rows > grid.Rows.Length - edit.Row ||
                edit.Columns > grid.Columns.Length - edit.Column)
                throw new InvalidDataException("Select a range within the table.");
            // A single-cell edit can still target the anchor of a merged cell.
            var endRow = edit.Row + (edit.Rows == 1 && edit.Columns == 1 ? anchor.Rows : edit.Rows);
            var endColumn = edit.Column + (edit.Rows == 1 && edit.Columns == 1 ? anchor.Columns : edit.Columns);
            var cells = new List<XElement>(edit.Rows * edit.Columns);
            for (var row = edit.Row; row < endRow; row++)
            {
                for (var column = edit.Column; column < endColumn; column++)
                {
                    if (grid.Merges[row, column] is { } merge)
                    {
                        if (merge.Row < edit.Row || merge.Column < edit.Column || merge.Row + merge.Rows > endRow ||
                            merge.Column + merge.Columns > endColumn)
                            throw new InvalidDataException("Include the entire merged cell when selecting a range to fill.");
                        if (merge.Row != row || merge.Column != column)
                            continue;
                    }
                    var cell = grid.Cells[row][column];
                    if (!CanSetTableFill(cell.Element(A + "tcPr")))
                        throw new InvalidDataException("Open the presentation in PowerPoint to change the unsupported cell fill.");
                    cells.Add(cell);
                }
            }
            foreach (var cell in cells)
                SetTableColor(cell, edit.Color, border: false);
        }

        private void MergeTableCells(TableGrid grid, BrowserSlideEdit edit)
        {
            if (edit.Rows < 1 || edit.Columns < 1 || edit.Rows > grid.Rows.Length - edit.Row ||
                edit.Columns > grid.Columns.Length - edit.Column || edit.Rows == 1 && edit.Columns == 1)
                throw new InvalidDataException("Select at least two cells within the table.");

            var region = new TableRegion(edit.Row, edit.Column, edit.Rows, edit.Columns);
            for (var row = region.Row; row < region.Row + region.Rows; row++)
                for (var column = region.Column; column < region.Column + region.Columns; column++)
                    if (grid.Merges[row, column] is not null)
                        throw new InvalidDataException("Split any existing merged cells before you merge this range.");

            var anchor = grid.Cells[region.Row][region.Column];
            var body = anchor.Element(A + "txBody");
            for (var row = region.Row; row < region.Row + region.Rows; row++)
            {
                for (var column = region.Column; column < region.Column + region.Columns; column++)
                {
                    var cell = grid.Cells[row][column];
                    if (cell == anchor || cell.Element(A + "txBody") is not { } coveredBody)
                        continue;
                    var paragraphs = coveredBody.Elements(A + "p").ToArray();
                    if (!paragraphs.Any(paragraph => ReadParagraphText(paragraph, null) != 0 || !CanEditParagraph(paragraph)))
                        continue;
                    if (body is null)
                    {
                        body = NewTableTextBody();
                        anchor.AddFirst(body);
                    }
                    if (body.Elements(A + "p").FirstOrDefault() is { } empty && !empty.ElementsAfterSelf(A + "p").Any() &&
                        CanEditParagraph(empty) && ReadParagraphText(empty, null) == 0)
                        empty.Remove();
                    foreach (var paragraph in paragraphs)
                    {
                        paragraph.Remove();
                        body.Add(paragraph);
                    }
                    coveredBody.Add(new XElement(A + "p"));
                }
            }
            WriteTableMerge(grid.Cells, region);
        }

        private static void WriteTableMerge(XElement[][] cells, TableRegion region)
        {
            for (var row = region.Row; row < region.Row + region.Rows; row++)
            {
                for (var column = region.Column; column < region.Column + region.Columns; column++)
                {
                    var cell = cells[row][column];
                    cell.SetAttributeValue("hMerge", column > region.Column ? "1" : null);
                    cell.SetAttributeValue("vMerge", row > region.Row ? "1" : null);
                    cell.SetAttributeValue("rowSpan", row == region.Row && region.Rows > 1 ? region.Rows : null);
                    cell.SetAttributeValue("gridSpan", column == region.Column && region.Columns > 1 ? region.Columns : null);
                }
            }
        }

        private void ReplaceTableText(XElement cell, string? text)
        {
            if (text is null || text.Length > MaxParagraphText)
                throw new InvalidDataException("Enter table text within the browser's text limit.");

            var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n', MaxParagraphs + 1);
            if (lines.Length > MaxParagraphs)
                throw new InvalidDataException("The table cell contains too many text paragraphs.");
            foreach (var line in lines)
                ValidateText(line);

            var body = cell.Element(A + "txBody");
            if (body is null)
            {
                body = NewTableTextBody();
                cell.AddFirst(body);
            }
            var paragraphs = body.Elements(A + "p").ToArray();
            if (paragraphs.Any(paragraph => !CanEditParagraph(paragraph)))
                throw new InvalidDataException("Open this table cell in PowerPoint to edit its formatted text.");
            for (var index = 0; index < lines.Length; index++)
            {
                if (index < paragraphs.Length)
                    ReplaceText(paragraphs[index], lines[index]);
                else
                {
                    var paragraph = new XElement(A + "p");
                    ReplaceText(paragraph, lines[index]);
                    body.Add(paragraph);
                }
            }
            foreach (var extra in paragraphs.Skip(lines.Length))
                extra.Remove();
        }

        private void SetTableColor(XElement cell, string? color, bool border)
        {
            if (color is not { Length: 7 } || color[0] != '#' || !IsRgb(color[1..]))
                throw new InvalidDataException("Use a color in #RRGGBB format.");

            var properties = cell.Element(A + "tcPr");
            if (properties is null)
            {
                properties = new XElement(A + "tcPr");
                if (cell.Element(A + "extLst") is { } extension)
                    extension.AddBeforeSelf(properties);
                else
                    cell.Add(properties);
            }

            XElement Fill() => new(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color[1..].ToUpperInvariant())));
            if (!border)
            {
                FindFill(properties)?.Remove();
                if (properties.Element(A + "extLst") is { } extension)
                    extension.AddBeforeSelf(Fill());
                else
                    properties.Add(Fill());
                return;
            }

            for (var index = 0; index < TableEdges.Length; index++)
            {
                var name = A + TableEdges[index];
                var edge = properties.Element(name);
                if (edge is null)
                {
                    edge = new XElement(name, new XAttribute("w", (int)EmuPerPoint));
                    var following = properties.Elements().FirstOrDefault(element =>
                        !TableEdges.Take(index).Contains(element.Name.LocalName, StringComparer.Ordinal));
                    if (following is null)
                        properties.Add(edge);
                    else
                        following.AddBeforeSelf(edge);
                }
                FindFill(edge)?.Remove();
                edge.AddFirst(Fill());
            }
        }
    }
}
