using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const double CopyOffset = 12;
        private const string CopyObjectError = "Choose an editable top-level text box, simple shape, embedded picture, straight connector, or table to copy.";
        private static readonly XName PictureLocalDpi =
            XName.Get("useLocalDpi", "http://schemas.microsoft.com/office/drawing/2010/main");

        private void CopyObject(Slide sourceSlide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0 and { } shapeId, Width: null, Height: null, Type: null, Text: null, Data: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Positions: null, ChartPoint: null,
                    ExtraProperties: null or { Count: 0 } } || (edit.X is null) != (edit.Y is null))
                throw new InvalidDataException("Send a source object, an optional destination slide, and both coordinates or neither.");
            var destinationIndex = edit.Target ?? edit.Slide;
            if ((uint)destinationIndex >= (uint)_slides.Count)
                throw new InvalidDataException("Choose a destination slide in this presentation.");
            var destination = _slides[destinationIndex];

            var source = FindUnlockedTopLevelObject(sourceSlide, shapeId);
            var sourceId = (uint)shapeId;
            if (source is null || ReferencesObject(sourceSlide, sourceId))
                throw new InvalidDataException(CopyObjectError);

            var isTable = source.Name == P + "graphicFrame";
            var (_, bounds) = ReadObjectTransform(source, isTable);
            TableGrid? grid = null;
            if (isTable && (NativeTable(source) is not { } table || (grid = ReadTableGrid(table)) is null))
                throw new InvalidDataException(CopyObjectError);

            var name = source.Name.LocalName switch
            {
                "sp" => ReadCopyShapeName(source, bounds),
                "pic" => "Picture",
                "cxnSp" => "Connector",
                "graphicFrame" => "Table",
                _ => throw new InvalidDataException(CopyObjectError)
            };
            if (grid is not null && !CanCopyTableText(grid))
                throw new InvalidDataException(CopyObjectError);

            var embed = source.Name == P + "pic" ? ReadCopyPictureEmbed(source) : null;
            if (!CanCopyMarkup(source, embed))
                throw new InvalidDataException("The object uses relationships or markup that cannot be copied safely.");
            var imagePath = embed is null ? null : ResolveCopyPicture(sourceSlide, embed.Value);

            var sameSlide = sourceSlide == destination;
            var displayWidth = grid is null ? bounds.Width : DisplayTableExtent(grid.Columns, "w", bounds.Width);
            var displayHeight = grid is null ? bounds.Height : DisplayTableExtent(grid.Rows, "h", bounds.Height);
            var x = edit.X ?? (sameSlide ? Math.Clamp(bounds.X + CopyOffset, 0, Math.Max(0, _width - displayWidth)) : bounds.X);
            var y = edit.Y ?? (sameSlide ? Math.Clamp(bounds.Y + CopyOffset, 0, Math.Max(0, _height - displayHeight)) : bounds.Y);
            var position = ValidateObjectBounds(bounds with { X = x, Y = y }, IsSupportedStraightLine(source));
            var id = NextObjectId(destination, sourceId);
            if (ReferencesObject(destination, id))
                throw new InvalidDataException("The destination slide already refers to the copy's object ID.");

            var copy = new XElement(source);
            var identity = ShapeProperties(copy)!;
            identity.SetAttributeValue("id", id);
            identity.SetAttributeValue("name", FormattableString.Invariant($"{name} {id}"));
            foreach (var element in copy.Descendants().Where(element =>
                element.Name == Drawing2014 + "creationId" || element.Name == A + "fld"))
                element.SetAttributeValue("id", Guid.NewGuid().ToString("B").ToUpperInvariant());

            var offset = ObjectTransform(copy, isTable)!.Element(A + "off")!;
            offset.SetAttributeValue("x", Emu("x", position.X).Value);
            offset.SetAttributeValue("y", Emu("y", position.Y).Value);
            if (!sameSlide && imagePath is not null)
            {
                var relationship = AddRelationship(destination.Path, imagePath, "image");
                if (destination.Tree.Document!.Descendants().Attributes().Any(attribute =>
                    attribute.Name.Namespace == R && attribute.Value == relationship))
                    throw new InvalidDataException("The destination slide already refers to the copy's image relationship.");
                ReadCopyPictureEmbed(copy).Value = relationship;
            }

            AppendObject(destination, copy);
        }

        private XElement? FindUnlockedTopLevelObject(Slide slide, int? id)
        {
            var shape = FindSlideObject(slide, id);
            return shape is not null && IsUnlockedTopLevelObject(slide, shape) ? shape : null;
        }

        private bool IsUnlockedTopLevelObject(Slide slide, XElement shape) =>
            shape.Parent == slide.Tree && TryReadObjectLocks(shape, out var locks) && !HasActiveObjectLocks(locks);

        private bool CanCopyTableText(TableGrid grid) =>
            !grid.Cells.SelectMany(row => row).Any(cell => cell.Element(A + "txBody")?.Elements(A + "p")
                .Any(paragraph => !CanEditParagraph(paragraph, allowBreaks: true)) == true);

        private static bool HasActiveObjectLocks(XElement? locks) => locks is not null &&
            (locks.HasElements || locks.Attributes().Any(attribute =>
                !attribute.IsNamespaceDeclaration && attribute.Value is not ("0" or "false" or "off")));

        private bool ReferencesObject(Slide slide, uint id) =>
            slide.Tree.Document!.Descendants().Any(element =>
                element.Attributes().Any(attribute => IsShapeReference(attribute) &&
                    uint.TryParse(attribute.Value, out var target) && target == id) ||
                (element.Name == A + "stCxn" || element.Name == A + "endCxn") && Id(element) == id);

        private static bool IsShapeReference(XAttribute attribute) =>
            attribute.Name.Namespace == XNamespace.None && attribute.Name.LocalName is "spid" or "spId";

        private string ReadCopyShapeName(XElement shape, Bounds bounds)
        {
            var properties = shape.Element(P + "spPr")!;
            var preset = OnlyElement(properties, A + "prstGeom");
            var body = OnlyElement(shape, P + "txBody");
            var textBox = IsOn((string?)shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Attribute("txBox"));
            if (properties.Element(A + "custGeom") is not null ||
                preset is null && properties.Element(A + "prstGeom") is not null ||
                (body is null ? textBox || shape.Element(P + "txBody") is not null :
                    HasTextContent(shape, body) && !CanEditBody(shape, body)))
                throw new InvalidDataException(CopyObjectError);

            if (IsSupportedStraightLine(shape))
                return "Line";

            _remainingArtwork = MaxArtwork;
            var incomplete = false;
            if (!TryReadPreset(preset, connector: false, bounds, out var geometry, out _, ref incomplete) || incomplete ||
                geometry == "line" || geometry.StartsWith("bentConnector", StringComparison.Ordinal) ||
                geometry.StartsWith("curvedConnector", StringComparison.Ordinal))
                throw new InvalidDataException(CopyObjectError);
            return textBox ? "Text Box" : "Shape";
        }

        private XAttribute ReadCopyPictureEmbed(XElement picture) =>
            ReadEmbeddedPictureReference(picture) ?? throw new InvalidDataException(CopyObjectError);

        private XAttribute? ReadEmbeddedPictureReference(XElement picture)
        {
            var fill = OnlyElement(picture, P + "blipFill");
            var blip = OnlyElement(fill, A + "blip");
            var crop = OnlyElement(fill, A + "srcRect");
            if (fill is null || blip is null || blip.Attribute(R + "embed") is not { Value.Length: > 0 } embed ||
                OnlyElement(fill, A + "stretch") is null || fill.Element(A + "tile") is not null ||
                blip.Elements().Any(element => element.Name != A + "extLst") ||
                crop is null && fill.Element(A + "srcRect") is not null ||
                Fraction(crop, "l") + Fraction(crop, "r") >= 1 ||
                Fraction(crop, "t") + Fraction(crop, "b") >= 1)
                return null;
            return embed;
        }

        private bool CanCopyMarkup(XElement source, XAttribute? embed = null)
        {
            var identity = ShapeProperties(source);
            foreach (var element in source.DescendantsAndSelf())
            {
                if (element.Name.Namespace != P && element.Name.Namespace != A &&
                    !IsCopyExtension(element, Drawing2014 + "creationId", identity) &&
                    !IsCopyExtension(element, PictureLocalDpi, embed?.Parent) ||
                    element.Name.Namespace == A && element.Name.LocalName is
                        "stCxn" or "endCxn" or "hlinkClick" or "hlinkHover" or "hlinkMouseOver" ||
                    element.Attributes().Any(attribute => attribute != embed && !attribute.IsNamespaceDeclaration &&
                        (attribute.Name.Namespace != XNamespace.None && attribute.Name.Namespace != XNamespace.Xml ||
                            IsShapeReference(attribute))))
                    return false;
            }
            return true;
        }

        private bool IsCopyExtension(XElement element, XName name, XElement? owner) =>
            owner is not null && element.Name == name && !element.HasElements &&
            element.Parent is { Parent: { } list } extension && extension.Name == A + "ext" &&
            list.Name == A + "extLst" && list.Parent == owner;

        private string ResolveCopyPicture(Slide slide, string id)
        {
            var path = RelationshipsPath(slide.Path);
            if (slide.Part is null || !slide.Part.TryGetPartById(id, out var part) || part is not ImagePart image ||
                image.ContentType is not ("image/png" or "image/jpeg" or "image/gif" or "image/webp" or "image/bmp") ||
                !_zip.Contains(path))
                throw new InvalidDataException(CopyObjectError);
            var matches = Root(path, Relationships + "Relationships").Elements(Relationships + "Relationship")
                .Where(element => (string?)element.Attribute("Id") == id).Take(2).ToArray();
            if (matches is not [var relationship] || (string?)relationship.Attribute("Type") != R.NamespaceName + "/image")
                throw new InvalidDataException(CopyObjectError);
            var target = ResolveSlideRelationship(slide.Path, relationship);
            var imagePath = PartPath(image);
            if (target.Fragment.Length != 0 ||
                !string.Equals(SlidePartPath(target), imagePath, StringComparison.OrdinalIgnoreCase) ||
                _zip.PartLength(imagePath) is <= 0 or > MaxProjectedImages)
                throw new InvalidDataException(CopyObjectError);
            return imagePath;
        }

        private void EditObjectPaint(Slide slide, BrowserSlideEdit edit)
        {
            var isBackground = edit.Kind == "background";
            if (edit is not { X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null, ChartPoint: null,
                    ExtraProperties: null or { Count: 0 } } || (edit.Shape is null) != isBackground)
                throw new InvalidDataException("Send a color and a shape for shape styling, or a color alone for the slide background.");
            var color = edit.Color;
            if (color != "none" && (color is not { Length: 7 } || color[0] != '#' || !IsRgb(color[1..])))
                throw new InvalidDataException("Use a color in #RRGGBB format or 'none'.");

            var fill = color == "none" ? new XElement(A + "noFill") :
                new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color![1..].ToUpperInvariant())));
            if (isBackground)
            {
                if (SetSlideBackground(slide, color == "none" ? null : fill))
                    MarkChanged(slide.Path);
                return;
            }

            var outline = edit.Kind == "shapeOutline";
            var shape = outline ? FindUnlockedTopLevelObject(slide, edit.Shape) : FindSlideObject(slide, edit.Shape);
            if (shape is null || shape.Name != P + "sp" && !(outline && IsSupportedStraightLine(shape)) ||
                OnlyElement(shape, P + "spPr") is not { } properties)
                throw new InvalidDataException("Choose an editable shape, text box, or straight line to style.");
            if (!outline)
            {
                var gradient = EffectiveShapeFill(slide, shape, properties, out _)?.Name == A + "gradFill";
                if (gradient ? ReadAppearanceDrawing(slide, shape)?.CanEditGradient != true : !IsUnlockedTopLevelObject(slide, shape))
                    throw new InvalidDataException("Choose a shape with an editable fill.");
            }
            ReadObjectTransform(shape, isTable: false);
            var changed = outline ? SetShapeOutline(slide, shape, properties, fill) :
                SetObjectFill(properties, fill, properties.Elements().FirstOrDefault(element => !IsShapeGeometry(element)));
            if (changed)
                MarkChanged(slide.Path);
        }

        private bool SetShapeOutline(Slide slide, XElement shape, XElement properties, XElement fill)
        {
            if (OnlyElement(properties, A + "ln") is { } line)
                return SetObjectFill(line, fill, line.Elements().FirstOrDefault());
            if (properties.Element(A + "ln") is not null)
                throw new InvalidDataException("The shape contains ambiguous outline properties.");

            var inherited = ThemeStyle(slide, shape.Element(P + "style")?.Element(A + "lnRef"), "lnStyleLst");
            line = new XElement(A + "ln", Number(inherited, "w") is null ? Emu("w", 1) : null, fill);
            InsertShapeOutline(properties, line);
            return true;
        }

        private void InsertShapeOutline(XElement properties, XElement line) =>
            InsertBeforeOrAppend(properties, line, properties.Elements()
                .FirstOrDefault(element => !IsShapeGeometry(element) && !IsFill(element)));

        private bool SetSlideBackground(Slide slide, XElement? fill)
        {
            var common = slide.Tree.Parent!;
            var background = OnlyElement(common, P + "bg");
            if (background is null)
            {
                if (common.Element(P + "bg") is not null)
                    throw new InvalidDataException("The slide contains ambiguous background properties.");
                if (fill is null)
                    return false;
                common.AddFirst(new XElement(P + "bg", new XElement(P + "bgPr", fill)));
                return true;
            }

            if (fill is null)
            {
                background.Remove();
                return true;
            }

            if (background.Elements().Take(2).ToArray() is not [var paint] ||
                (paint.Name != P + "bgPr" && paint.Name != P + "bgRef"))
                throw new InvalidDataException("The slide contains unsupported background properties.");
            if (paint.Name == P + "bgPr")
                return SetObjectFill(paint, fill, paint.Elements().FirstOrDefault());
            paint.ReplaceWith(new XElement(P + "bgPr", fill));
            return true;
        }

        private bool IsShapeGeometry(XElement element) =>
            element.Name.Namespace == A && element.Name.LocalName is "xfrm" or "prstGeom" or "custGeom";

        private bool SetObjectFill(XElement properties, XElement fill, XElement? following)
        {
            var fills = properties.Elements().Where(IsFill).Take(2).ToArray();
            if (fills.Length > 1)
                throw new InvalidDataException("The object contains ambiguous fill properties.");
            if (fills is [var existing])
            {
                if (XNode.DeepEquals(existing, fill))
                    return false;
                existing.ReplaceWith(fill);
            }
            else
                InsertBeforeOrAppend(properties, fill, following);
            return true;
        }

        private static void InsertBeforeOrAppend(XElement parent, XElement child, XElement? following)
        {
            if (following is null)
                parent.Add(child);
            else
                following.AddBeforeSelf(child);
        }
    }
}
