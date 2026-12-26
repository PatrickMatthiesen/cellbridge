using System.Xml.Linq;
using CellBridge.Client;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int MaxObjectImageBytes = 2 * 1024 * 1024;
        private const string ObjectTargetError = "Choose a visible shape, picture, or table that supports this edit.";
        private (string Path, ReadOnlyMemory<byte> Data)? _addedObjectMedia;

        internal void EditObject(BrowserSlideEdit edit)
        {
            var slide = _slides[edit.Slide];
            if (edit.Kind == "moveObjects")
            {
                MoveObjects(slide, edit);
                return;
            }

            if (edit.Kind == "copyObject")
            {
                CopyObject(slide, edit);
                return;
            }

            if (edit.Kind is "shapeFill" or "shapeOutline" or "background")
            {
                EditObjectPaint(slide, edit);
                return;
            }

            if (edit.Kind is "shapeGradient" or "flip")
            {
                EditDrawingAppearance(slide, edit);
                return;
            }

            if (edit.Kind == "lineStyle")
            {
                EditLineStyle(slide, edit);
                return;
            }

            if (edit.Kind == "lineEndpoint")
            {
                EditLineEndpoint(slide, edit);
                return;
            }

            if (edit.Kind is "setHyperlink" or "removeHyperlink")
            {
                EditObjectHyperlink(slide, edit);
                return;
            }

            if (edit.Kind == "cornerRadius")
            {
                EditCornerRadius(slide, edit);
                return;
            }

            if (edit.Kind == "rotate")
            {
                RotateObject(slide, edit);
                return;
            }

            if (edit.Kind is "insertShape" or "insertImage")
            {
                var id = NextObjectId(slide);
                var shape = edit.Kind == "insertShape" ? CreateObjectShape(id, edit) : CreateObjectPicture(slide, id, edit);
                AppendObject(slide, shape);
                return;
            }

            var target = FindSlideObject(slide, edit.Shape);
            if (target?.Name == P + "graphicFrame" && IsChartFrame(target))
            {
                switch (edit.Kind)
                {
                    case "transform":
                        TransformChart(slide, target, edit);
                        break;
                    case "deleteObject":
                        DeleteChart(slide, target, edit);
                        break;
                    default:
                        throw new InvalidDataException(ObjectTargetError);
                }
                return;
            }
            if (target is null || !TryReadGroupParent(slide, target, out var parent) ||
                parent is not null && edit.Kind != "transform" ||
                !TryReadSlideObjectLocks(slide, target, out var locks))
                throw new InvalidDataException(ObjectTargetError);
            var isTable = target.Name == P + "graphicFrame";
            if (isTable && (NativeTable(target) is not { } table ||
                parent is not null && (!CanEditTable(target, parent) || ReadTableGrid(table) is null)))
                throw new InvalidDataException(ObjectTargetError);
            var changed = edit.Kind switch
            {
                "transform" => TransformObject(target, locks, isTable, parent, edit),
                "deleteObject" => DeleteObject(slide, target, locks, isTable),
                "bringForward" or "sendBackward" or "bringToFront" or "sendToBack" =>
                    ReorderObject(slide, target, locks, edit.Kind),
                _ => throw new InvalidDataException("Choose a supported presentation object edit.")
            };
            if (changed)
                MarkChanged(slide.Path);
        }

        private void MoveObjects(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Positions: { Length: >= 2 and <= 64 } positions, Shape: null, X: null, Y: null,
                    Width: null, Height: null, Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0,
                    Rows: 1, Columns: 1, Target: null, ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send only a slide and 2 to 64 object positions for a multi-object move.");

            var ids = new HashSet<int>();
            var moves = new List<(XAttribute Current, XAttribute Updated)>();
            foreach (var position in positions)
            {
                if (position is null || !ids.Add(position.Shape))
                    throw new InvalidDataException("Send one position per object.");
                var target = FindSlideObject(slide, position.Shape);
                if (target is null || target.Parent != slide.Tree ||
                    !TryReadSlideObjectLocks(slide, target, out var locks))
                    throw new InvalidDataException(ObjectTargetError);
                var isTable = target.Name == P + "graphicFrame";
                if (isTable && NativeTable(target) is null)
                    throw new InvalidDataException(ObjectTargetError);
                if (HasObjectLock(locks, "noMove"))
                    throw new InvalidDataException("The object does not permit that move.");

                var (transform, before) = ReadObjectTransform(target, isTable);
                var after = ValidateObjectBounds(before with { X = position.X, Y = position.Y },
                    IsSupportedStraightLine(target));
                var offset = transform.Element(A + "off")!;
                var currentX = offset.Attribute("x")!;
                var currentY = offset.Attribute("y")!;
                var x = Emu("x", after.X);
                var y = Emu("y", after.Y);
                if ((int)currentX != (long)x)
                    moves.Add((currentX, x));
                if ((int)currentY != (long)y)
                    moves.Add((currentY, y));
            }

            foreach (var (current, updated) in moves)
                current.Value = updated.Value;
            if (moves.Count > 0)
                MarkChanged(slide.Path);
        }

        private void AppendObject(Slide slide, XElement shape)
        {
            if (slide.Tree.Element(P + "extLst") is { } extension)
                extension.AddBeforeSelf(shape);
            else
                slide.Tree.Add(shape);
            MarkChanged(slide.Path);
        }

        private static uint NextObjectId(Slide slide, uint excludedId = 0)
        {
            uint id = 2;
            while (id == excludedId || slide.Ids.Contains(id))
                id++;
            return id;
        }

        private XElement CreateObjectShape(uint id, BrowserSlideEdit edit)
        {
            if (IsLineInsertType(edit.Type))
                return CreateObjectConnector(id, edit);

            var isTextBox = edit.Type == "textBox";
            var preset = edit.Type switch
            {
                "textBox" => "rect",
                "rect" or "roundRect" or "ellipse" or "triangle" or "diamond" => edit.Type,
                "arrow" => "rightArrow",
                _ => throw new InvalidDataException("Choose a supported shape type.")
            };
            if (edit.Color is { } color && (color.Length != 7 || color[0] != '#' || !IsRgb(color[1..])))
                throw new InvalidDataException("Use a shape fill color in #RRGGBB format.");

            var bounds = ObjectBounds(edit, new Bounds(36, 36, isTextBox ? 240 : 144, isTextBox ? 60 : 96));
            var text = edit.Text ?? "";
            if (text.Length > MaxParagraphText)
                throw new InvalidDataException("Use at most 32,767 characters for shape text.");
            var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n')
                .Split('\n', MaxParagraphs + 1);
            if (lines.Length > MaxParagraphs)
                throw new InvalidDataException("The shape contains too many text paragraphs.");

            var fill = edit.Color?[1..] ?? (isTextBox ? null : "4472C4");
            var name = isTextBox ? "Text Box" : "Shape";
            return new XElement(P + "sp",
                new XElement(P + "nvSpPr", NewObjectIdentity(id, name),
                    new XElement(P + "cNvSpPr", isTextBox ? new XAttribute("txBox", "1") : null),
                    new XElement(P + "nvPr")),
                new XElement(P + "spPr", NewObjectTransform(bounds),
                    new XElement(A + "prstGeom", new XAttribute("prst", preset), new XElement(A + "avLst")),
                    fill is null ? new XElement(A + "noFill") :
                        new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", fill.ToUpperInvariant())))),
                new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
                    lines.Select(line => new XElement(A + "p", line.Length == 0 ? null :
                        new XElement(A + "r", new XElement(A + "t", ValidateText(line)))))));
        }

        private XElement CreateObjectPicture(Slide slide, uint id, BrowserSlideEdit edit)
        {
            var (bytes, extension, contentType, pixelWidth, pixelHeight) = BrowserImage.DecodeBase64(
                edit.Data, MaxObjectImageBytes, _budget, "Use a base64-encoded PNG or JPEG up to 2 MiB and 16,777,216 pixels.");
            CheckPictureBudget(bytes.Length);
            var scale = Math.Min(240d / pixelWidth, 160d / pixelHeight);
            var ratio = (double)pixelWidth / pixelHeight;
            var bounds = ObjectBounds(edit, new Bounds(36, 36,
                edit.Height is { } height ? height * ratio : pixelWidth * scale,
                edit.Width is { } width ? width / ratio : pixelHeight * scale));
            var path = NextObjectMediaPath(extension);
            var relationship = AddRelationship(slide.Path, path, "image");
            AddContentType(path, contentType);
            _addedObjectMedia = (path, bytes);

            return new XElement(P + "pic",
                new XElement(P + "nvPicPr", NewObjectIdentity(id, "Picture"),
                    new XElement(P + "cNvPicPr"), new XElement(P + "nvPr")),
                new XElement(P + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", relationship)),
                    new XElement(A + "stretch", new XElement(A + "fillRect"))),
                new XElement(P + "spPr", NewObjectTransform(bounds),
                    new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"))));
        }

        private XElement NewObjectIdentity(uint id, string name) =>
            new(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", FormattableString.Invariant($"{name} {id}")));

        private XElement NewObjectTransform(Bounds bounds) =>
            new(A + "xfrm", new XElement(A + "off", Emu("x", bounds.X), Emu("y", bounds.Y)),
                new XElement(A + "ext", Emu("cx", bounds.Width), Emu("cy", bounds.Height)));

        private Bounds ObjectBounds(BrowserSlideEdit edit, Bounds defaults, bool allowFlatLine = false) =>
            ValidateObjectBounds(new Bounds(edit.X ?? defaults.X, edit.Y ?? defaults.Y,
                edit.Width ?? defaults.Width, edit.Height ?? defaults.Height),
                allowFlatLine || edit.Kind == "insertShape" && IsLineInsertType(edit.Type));

        private Bounds ValidateObjectBounds(Bounds bounds, bool allowFlatLine = false)
        {
            if (!ValidCoordinate(bounds.X, isExtent: false) || !ValidCoordinate(bounds.Y, isExtent: false) ||
                !ValidObjectExtents(bounds.Width, bounds.Height, allowFlatLine) ||
                Math.Max(Math.Abs(bounds.X) + bounds.Width, Math.Abs(bounds.Y) + bounds.Height) >
                    Math.Max(_width, _height) * 64)
                throw new InvalidDataException(allowFlatLine
                    ? "Use finite coordinates and nonnegative line dimensions with at least one positive dimension within the browser's slide limits."
                    : "Use finite coordinates and positive object dimensions within the browser's slide limits.");
            return bounds;
        }

        private static bool ValidObjectExtents(double width, double height, bool allowFlatLine)
        {
            var minimum = allowFlatLine ? 0 : 1;
            var cx = Math.Round(width * EmuPerPoint);
            var cy = Math.Round(height * EmuPerPoint);
            return width >= 0 && height >= 0 && cx >= minimum && cx <= int.MaxValue &&
                cy >= minimum && cy <= int.MaxValue && (cx > 0 || cy > 0);
        }

        private static bool ValidCoordinate(double value, bool isExtent)
        {
            var emu = Math.Round(value * EmuPerPoint);
            return emu <= int.MaxValue && emu >= (isExtent ? 1 : int.MinValue);
        }

        private XElement? FindSlideObject(Slide slide, int? id)
        {
            if (id is not (> 0 and { } shapeId) || slide.AmbiguousIds.Contains((uint)shapeId))
                return null;

            var identity = slide.Tree.Descendants(P + "cNvPr").FirstOrDefault(element => Id(element) == (uint)shapeId);
            return identity?.Parent?.Parent is { } shape && ShapeProperties(shape) == identity ? shape : null;
        }

        private bool TryReadSlideObjectLocks(Slide slide, XElement shape, out XElement? locks)
        {
            var field = ReadGalleryField(slide, shape);
            if (!TryReadObjectLocks(shape, out locks, field))
                return false;
            if (field is null)
                return true;

            var formatting = ShapeLayout(slide, shape, grouped: false);
            var inherited = InheritedLocks(formatting.Layout).Concat(InheritedLocks(formatting.Master)).ToArray();
            if (inherited.Length > 0)
            {
                locks = locks is null ? new XElement(A + "spLocks") : new XElement(locks);
                foreach (var name in new[] { "noSelect", "noDelete", "noMove", "noResize", "noChangeAspect" })
                    if (inherited.Any(element => HasObjectLock(element, name)))
                        locks.SetAttributeValue(name, "1");
            }
            return !HasObjectLock(locks, "noSelect");

            IEnumerable<XElement> InheritedLocks(XElement? source) =>
                source?.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Elements(A + "spLocks") ?? [];
        }

        private bool TryReadObjectLocks(XElement shape, out XElement? locks, XElement? galleryField = null)
        {
            locks = null;
            if (shape.Name.Namespace != P || IsHidden(shape) ||
                !IsValidFlip((string?)ShapeProperties(shape)?.Attribute("hidden")))
                return false;
            var (propertiesName, drawingName, locksName) = shape.Name.LocalName switch
            {
                "sp" => ("nvSpPr", "cNvSpPr", "spLocks"),
                "pic" => ("nvPicPr", "cNvPicPr", "picLocks"),
                "cxnSp" => ("nvCxnSpPr", "cNvCxnSpPr", "cxnSpLocks"),
                "graphicFrame" => ("nvGraphicFramePr", "cNvGraphicFramePr", "graphicFrameLocks"),
                _ => ("", "", "")
            };
            if (propertiesName.Length == 0)
                return false;
            var properties = OnlyElement(shape, P + propertiesName);
            var isTable = shape.Name == P + "graphicFrame";
            if (OnlyElement(properties, P + "nvPr") is not { } nonVisual ||
                OnlyElement(properties, P + drawingName) is not { } drawing ||
                nonVisual.Elements().Any(element => element != galleryField && (!isTable || element.Name != P + "extLst")))
                return false;
            if (shape.Name == P + "cxnSp" && !IsEditableStraightConnector(shape, drawing))
                return false;
            if (shape.Name == P + "sp" && HasStraightLinePreset(shape) && !IsSupportedStraightLine(shape))
                return false;
            locks = OnlyElement(drawing, A + locksName);
            return (locks is not null || drawing.Element(A + locksName) is null) && !HasObjectLock(locks, "noSelect");
        }

        private static bool HasObjectLock(XElement? locks, string name) =>
            (string?)locks?.Attribute(name) is { } value && value is not ("0" or "false" or "off");

        private BrowserSlideTransform? GroupObjectTransform(GroupFrame parent, XElement? locks, bool isTable)
        {
            if (_locked || parent.Locked || Math.Abs(parent.Transform.Determinant) < 1e-8)
                return null;
            var move = !parent.MoveLocked && !HasObjectLock(locks, "noMove");
            var resize = move && !isTable && !parent.ResizeLocked && !HasObjectLock(locks, "noResize") &&
                !HasObjectLock(locks, "noChangeAspect");
            return move ? new(move, resize) : null;
        }

        private XElement? ObjectTransform(XElement shape, bool isTable) =>
            isTable ? OnlyElement(shape, P + "xfrm") : OnlyElement(OnlyElement(shape, P + "spPr"), A + "xfrm");

        private (XElement Transform, Bounds Bounds) ReadObjectTransform(XElement shape, bool isTable)
        {
            var transform = ObjectTransform(shape, isTable);
            if (!HasValidOrientation(transform) || ReadBounds(transform, IsSupportedStraightLine(shape)) is not { } bounds)
                throw new InvalidDataException(ObjectTargetError);
            return (transform!, bounds);
        }

        private bool TransformObject(XElement shape, XElement? locks, bool isTable, GroupFrame? parent, BrowserSlideEdit edit)
        {
            if (edit.X is null && edit.Y is null && edit.Width is null && edit.Height is null)
                throw new InvalidDataException(ObjectTargetError);

            var (transform, before) = ReadObjectTransform(shape, isTable);
            var allowFlatLine = IsSupportedStraightLine(shape);
            var after = parent is null ? ObjectBounds(edit, before, allowFlatLine) :
                GroupObjectBounds(edit, transform, before, parent, locks, isTable, allowFlatLine);
            return SetObjectBounds(transform, before, after, canMove: !HasObjectLock(locks, "noMove"),
                canResize: !isTable && !HasObjectLock(locks, "noResize"), canChangeAspect: !HasObjectLock(locks, "noChangeAspect"));
        }

        private bool SetObjectBounds(XElement transform, Bounds before, Bounds after, bool canMove, bool canResize,
            bool canChangeAspect = true)
        {
            var offset = transform.Element(A + "off")!;
            var extent = transform.Element(A + "ext")!;
            var x = Emu("x", after.X);
            var y = Emu("y", after.Y);
            var width = Emu("cx", after.Width);
            var height = Emu("cy", after.Height);
            var moves = (long)x != (int)offset.Attribute("x")! || (long)y != (int)offset.Attribute("y")!;
            var resizes = (long)width != (int)extent.Attribute("cx")! || (long)height != (int)extent.Attribute("cy")!;
            if (moves && !canMove || resizes && (!canResize || !canChangeAspect && ChangesObjectAspect(before, width, height)))
                throw new InvalidDataException("The object does not permit that move or resize.");
            if (moves)
            {
                offset.SetAttributeValue("x", x.Value);
                offset.SetAttributeValue("y", y.Value);
            }
            if (resizes)
            {
                extent.SetAttributeValue("cx", width.Value);
                extent.SetAttributeValue("cy", height.Value);
            }
            return moves || resizes;
        }

        private Bounds GroupObjectBounds(BrowserSlideEdit edit, XElement? transform, Bounds before, GroupFrame parent,
            XElement? locks, bool isTable, bool allowFlatLine)
        {
            if (GroupObjectTransform(parent, locks, isTable) is not { } allowed ||
                ReadGroupedShapeTransform(transform, before, parent) is not { } world)
                throw new InvalidDataException(ObjectTargetError);

            var width = edit.Width ?? before.Width;
            var height = edit.Height ?? before.Height;
            if (!ValidObjectExtents(width, height, allowFlatLine))
                throw new InvalidDataException(ObjectTargetError);
            width = Math.Round(width * EmuPerPoint) / EmuPerPoint;
            height = Math.Round(height * EmuPerPoint) / EmuPerPoint;
            if ((width != before.Width || height != before.Height) && !allowed.CanResize)
                throw new InvalidDataException("The object does not permit that resize.");

            // Browser positions are the projected top-left corner. Extents remain in the child's coordinates.
            var resized = before with { Width = width, Height = height };
            var projected = parent.Transform.Compose(Orient(transform, resized, 1, 1, width / 2, height / 2));
            var dx = (edit.X ?? world.X) - projected.X;
            var dy = (edit.Y ?? world.Y) - projected.Y;
            var (a, b, c, d) = parent.Transform.Matrix;
            var determinant = parent.Transform.Determinant;
            var after = resized with
            {
                X = before.X + (d * dx - c * dy) / determinant,
                Y = before.Y + (a * dy - b * dx) / determinant
            };
            if (!ValidCoordinate(after.X, isExtent: false) || !ValidCoordinate(after.Y, isExtent: false))
                throw new InvalidDataException(ObjectTargetError);
            after = after with
            {
                X = Math.Round(after.X * EmuPerPoint) / EmuPerPoint,
                Y = Math.Round(after.Y * EmuPerPoint) / EmuPerPoint
            };
            if (ReadGroupedShapeTransform(transform, after, parent) is null)
                throw new InvalidDataException(ObjectTargetError);
            return after;
        }

        private static bool ChangesObjectAspect(Bounds before, XAttribute width, XAttribute height)
        {
            var cx = (long)width;
            var cy = (long)height;
            if (before.Width == 0 || before.Height == 0 || cx == 0 || cy == 0)
                return (before.Width == 0) != (cx == 0) || (before.Height == 0) != (cy == 0);

            // Allow rounding to the nearest EMU on each requested dimension.
            var expectedWidth = cy * before.Width / before.Height;
            return Math.Abs(cx - expectedWidth) > 0.5 * (1 + before.Width / before.Height);
        }

        private bool DeleteObject(Slide slide, XElement shape, XElement? locks, bool isTable)
        {
            var id = Id(ShapeProperties(shape));
            if (isTable || HasObjectLock(locks, "noDelete") || HasObjectReferences(slide, id))
                throw new InvalidDataException("The object cannot be deleted here because of its type, locks, or slide references.");

            // Keep the relationship and its part because other markup may also reference them.
            shape.Remove();
            if (BrowserPlaceholderRole(shape) is { } role)
                slide.BrowserPlaceholders.Remove(role);
            slide.Ids.Remove(id);
            slide.Shapes.Remove(id);
            return true;
        }

        private bool HasObjectReferences(Slide slide, uint id) =>
            slide.Tree.Document!.Descendants().Any(element =>
                uint.TryParse((string?)element.Attribute("spid"), out var target) && target == id ||
                (element.Name == A + "stCxn" || element.Name == A + "endCxn") && Id(element) == id);

        private bool ReorderObject(Slide slide, XElement shape, XElement? locks, string kind)
        {
            if (HasObjectLock(locks, "noMove"))
                throw new InvalidDataException("The object does not permit a change in stacking order.");

            var siblings = ShapeElements(slide.Tree).ToArray();
            var index = Array.IndexOf(siblings, shape);
            var destination = kind switch
            {
                "bringForward" => Math.Min(siblings.Length - 1, index + 1),
                "sendBackward" => Math.Max(0, index - 1),
                "bringToFront" => siblings.Length - 1,
                _ => 0
            };
            if (destination == index)
                return false;
            shape.Remove();
            if (destination > index)
                siblings[destination].AddAfterSelf(shape);
            else
                siblings[destination].AddBeforeSelf(shape);
            return true;
        }

        private string NextObjectMediaPath(string extension)
        {
            var directory = _presentationPath[..(_presentationPath.LastIndexOf('/') + 1)];
            var overrides = _types.Elements(ContentTypes + "Override").Select(element => (string?)element.Attribute("PartName"))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            for (var index = 1; ; index++)
            {
                var path = FormattableString.Invariant($"{directory}media/image{index}.{extension}");
                if (!_zip.Contains(path) && !_zip.ContainsPathPrefix(path + "/") && !overrides.Contains("/" + path))
                    return path;
            }
        }
    }
}
