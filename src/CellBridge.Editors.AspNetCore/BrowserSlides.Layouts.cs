using System.Globalization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const string SlideLayoutName = "CellBridge Slide Layout";

        private XElement? SlideTreeIdentity(XElement tree) => OnlyElement(OnlyElement(tree, P + "nvGrpSpPr"), P + "cNvPr");

        private string? SlideLayoutMarker(XElement tree) => (string?)SlideTreeIdentity(tree)?.Attribute("name");

        private bool HasExplicitSlideLayout(XElement tree) => SlideLayoutMarker(tree) is { } marker &&
            (marker == SlideLayoutName || marker.StartsWith(SlideLayoutName + "|", StringComparison.Ordinal));

        private bool IsOwnedSlideLayoutField(XElement tree, XElement shape) =>
            shape.Name == P + "sp" && shape.Parent == tree &&
            (SlideLayoutMarker(tree) == SlideLayoutName || IsTrackedSlideLayoutField(tree, shape, former: false));

        private bool IsTrackedSlideLayoutField(XElement tree, XElement shape, bool former) =>
            SlideLayoutMarker(tree) is { } marker && marker.StartsWith(SlideLayoutName + "|", StringComparison.Ordinal) &&
            marker.Contains(FormattableString.Invariant($"|{(former ? "~" : "")}{Id(ShapeProperties(shape))}|"),
                StringComparison.Ordinal);

        private string? ReadSlideLayoutPlaceholder(XElement tree, XElement shape)
        {
            if (!IsOwnedSlideLayoutField(tree, shape))
                return null;

            return (string?)ShapeProperties(shape)?.Attribute("name") switch
            {
                "Title" => "Title",
                "Subtitle" => "Subtitle",
                "Content" or "Left Content" or "Right Content" => "Content",
                "Left Heading" or "Right Heading" => "Heading",
                "Caption" => "Caption",
                _ => null
            };
        }

        private readonly record struct GalleryBox(string Name, double X, double Y, double Width, double Height,
            double PointSize, bool Bold = false, bool Center = false, string Anchor = "t");

        private static string NativeGalleryType(string? type) => type switch
        {
            "titleContent" => "obj",
            "section" => "secHead",
            "twoContent" => "twoObj",
            "comparison" => "twoTxTwoObj",
            "contentCaption" => "objTx",
            "title" or "titleOnly" or "blank" => type,
            _ => throw new InvalidDataException("Choose a supported slide layout.")
        };

        private static GalleryBox[]? GalleryBoxes(string? nativeType)
        {
            return nativeType switch
            {
                "title" =>
                [
                    new("Title", .075, .27, .85, .24, 52, Bold: true, Center: true, Anchor: "b"),
                    new("Subtitle", .15, .55, .70, .16, 28, Center: true)
                ],
                "obj" =>
                [
                    TopTitle(),
                    new("Content", .075, .31, .85, .55, 26)
                ],
                "secHead" =>
                [
                    new("Title", .075, .40, .85, .23, 48, Bold: true, Anchor: "b"),
                    new("Subtitle", .075, .67, .85, .16, 26)
                ],
                "twoObj" =>
                [
                    TopTitle(),
                    new("Left Content", .075, .31, .40, .55, 26),
                    new("Right Content", .525, .31, .40, .55, 26)
                ],
                "twoTxTwoObj" =>
                [
                    TopTitle(),
                    new("Left Heading", .075, .31, .40, .10, 26, Bold: true),
                    new("Left Content", .075, .43, .40, .43, 24),
                    new("Right Heading", .525, .31, .40, .10, 26, Bold: true),
                    new("Right Content", .525, .43, .40, .43, 24)
                ],
                "titleOnly" => [TopTitle()],
                "blank" => [],
                "objTx" =>
                [
                    new("Title", .075, .16, .32, .20, 40, Bold: true),
                    new("Caption", .075, .40, .32, .46, 22),
                    new("Content", .45, .16, .475, .70, 26)
                ],
                _ => null
            };

            static GalleryBox TopTitle() => new("Title", .075, .10, .85, .18, 44, Bold: true);
        }

        private LayoutReference? AddSlideLayoutShapes(XElement tree, string layoutType, LayoutReference? anchor)
        {
            var nativeType = NativeGalleryType(layoutType);
            var boxes = GalleryBoxes(nativeType)!;
            // The empty template reserves object ID 1 for the shape tree itself.
            var shapes = boxes.Select((box, index) => CreateGalleryBox(box, (uint)index + 2)).ToArray();
            // Keep the marker when the slide has no editable fields left.
            SlideTreeIdentity(tree)!.SetAttributeValue("name", SlideLayoutName);
            tree.Add(shapes);
            return LinkSlideLayout(nativeType, anchor, boxes, shapes);
        }

        private Bounds GalleryBounds(GalleryBox box) =>
            ValidateObjectBounds(new Bounds(_width * box.X, _height * box.Y, _width * box.Width, _height * box.Height));

        private XElement CreateGalleryBox(GalleryBox box, uint id)
        {
            var fontScale = Math.Min(_width / 960, _height / 540);
            var size = Math.Clamp((int)Math.Round(box.PointSize * fontScale * 100), 100, MaxFormatFontSize * 100);
            var paragraph = new XElement(A + "p",
                new XElement(A + "pPr", new XAttribute("algn", box.Center ? "ctr" : "l"),
                    new XAttribute("marL", 0), new XAttribute("indent", 0), new XElement(A + "buNone"),
                    new XElement(A + "defRPr", new XAttribute("sz", size), new XAttribute("b", box.Bold ? "1" : "0"),
                        new XAttribute("i", "0"),
                        new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "tx1"))),
                        new XElement(A + "latin", new XAttribute("typeface", box.Name == "Title" ? "+mj-lt" : "+mn-lt")))),
                new XElement(A + "endParaRPr"));

            return new XElement(P + "sp",
                new XElement(P + "nvSpPr",
                    new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", box.Name)),
                    new XElement(P + "cNvSpPr", new XAttribute("txBox", "1")), new XElement(P + "nvPr")),
                new XElement(P + "spPr", NewObjectTransform(GalleryBounds(box)),
                    new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")),
                    new XElement(A + "noFill"), new XElement(A + "ln", new XElement(A + "noFill"))),
                new XElement(P + "txBody",
                    new XElement(A + "bodyPr", new XAttribute("anchor", box.Anchor),
                        new XAttribute("lIns", 0), new XAttribute("tIns", 0), new XAttribute("rIns", 0),
                        new XAttribute("bIns", 0), new XElement(A + "noAutofit")),
                    new XElement(A + "lstStyle"), paragraph));
        }

        private LayoutReference? LinkSlideLayout(string nativeType, LayoutReference? anchor, GalleryBox[] boxes, XElement[] shapes)
        {
            var candidates = ListedSlideLayouts(anchor?.MasterPath)
                .Select(layout => (Layout: layout, Root: ReadXml(layout.Path).Root))
                .Where(candidate => candidate.Root?.Name == P + "sldLayout").ToArray();
            var matches = candidates.Where(candidate => (string?)candidate.Root!.Attribute("type") == nativeType)
                .Select(candidate => (candidate.Layout, Fields: MatchLayoutFields(candidate.Root!, boxes)))
                .Where(candidate => candidate.Fields is not null).ToArray();
            var match = matches.Length == 1 ? matches[0] : matches.FirstOrDefault(candidate => candidate.Layout == anchor);
            if (match.Fields is { } fields)
            {
                for (var index = 0; index < shapes.Length; index++)
                {
                    var nonVisual = shapes[index].Element(P + "nvSpPr")!;
                    nonVisual.Element(P + "cNvSpPr")!.Attribute("txBox")!.Remove();
                    nonVisual.Element(P + "nvPr")!.Add(NewLayoutField(fields[boxes[index].Name]));
                }
                return match.Layout;
            }

            return anchor?.MasterPath is null ? null :
                candidates.FirstOrDefault(candidate => (string?)candidate.Root!.Attribute("type") == "blank").Layout ??
                candidates.FirstOrDefault(candidate => candidate.Layout == anchor).Layout ?? candidates.FirstOrDefault().Layout;
        }

        private IEnumerable<LayoutReference> ListedSlideLayouts(string? masterPath)
        {
            // A relationship alone does not register a layout in the master's gallery.
            foreach (var group in _registeredLayouts.Where(layout => masterPath is null ||
                         string.Equals(layout.MasterPath, masterPath, StringComparison.OrdinalIgnoreCase))
                         .GroupBy(layout => layout.MasterPath!, StringComparer.OrdinalIgnoreCase))
            {
                var ids = OnlyElement(Root(group.Key, P + "sldMaster"), P + "sldLayoutIdLst")?
                    .Elements(P + "sldLayoutId").Select(entry => (string?)entry.Attribute(R + "id"))
                    .ToHashSet(StringComparer.Ordinal);
                if (ids is null || ids.Count == 0)
                    continue;

                var paths = Root(RelationshipsPath(group.Key), Relationships + "Relationships")
                    .Elements(Relationships + "Relationship").Where(relationship =>
                        (string?)relationship.Attribute("Type") == R.NamespaceName + "/slideLayout" &&
                        (string?)relationship.Attribute("Id") is { } id && ids.Contains(id))
                    .Select(relationship => SlidePartPath(ResolveSlideRelationship(group.Key, relationship)))
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);
                foreach (var layout in group)
                    if (paths.Contains(layout.Path))
                        yield return layout;
            }
        }

        private XElement NewLayoutField(XElement source) => new(P + "ph",
            // Leave custom prompts and extension markup in the layout.
            new[] { "type", "idx", "sz", "orient" }.Select(name => source.Attribute(name)));

        private XElement? ReadGalleryField(Slide slide, XElement shape)
        {
            if (!IsOwnedSlideLayoutField(slide.Tree, shape) || Placeholder(shape) is not { } field ||
                slide.Layout is not { MasterPath: { } master } layout ||
                (string?)ShapeProperties(shape)?.Attribute("name") is not { } name ||
                LayoutFieldIndex(field) is not { } index ||
                ObjectTransform(shape, isTable: false) is not { } transform ||
                !HasValidOrientation(transform) || ReadBounds(transform) is null)
                return null;

            var root = Root(layout.Path, P + "sldLayout");
            if (GalleryBoxes((string?)root.Attribute("type")) is not { } boxes ||
                MatchLayoutFields(root, boxes)?.GetValueOrDefault(name) is not { } source ||
                !XNode.DeepEquals(NewLayoutField(source), field) ||
                !ListedSlideLayouts(master).Contains(layout) ||
                slide.Tree.Elements(P + "sp").Any(other => other != shape && IsOwnedSlideLayoutField(slide.Tree, other) &&
                    (string?)ShapeProperties(other)?.Attribute("name") == name) ||
                slide.Tree.Descendants(P + "ph").Any(other => other != field && LayoutFieldIndex(other) == index))
                return null;

            return field;
        }

        private static uint? LayoutFieldIndex(XElement field) =>
            uint.TryParse((string?)field.Attribute("idx") ?? "0", NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) &&
            index < uint.MaxValue ? index : null;

        private Dictionary<string, XElement>? MatchLayoutFields(XElement layout, GalleryBox[] boxes)
        {
            var section = (string?)layout.Attribute("type") == "secHead";
            var tree = OnlyElement(OnlyElement(layout, P + "cSld"), P + "spTree");
            if (tree is null)
                return null;

            var indices = new HashSet<uint>();
            var placeholders = new List<(string Role, XElement Element, int? X)>();
            foreach (var field in tree.Descendants(P + "ph"))
            {
                // OOXML defaults to index 0 and object type when these attributes are absent.
                if (LayoutFieldIndex(field) is not { } index || !indices.Add(index))
                    return null;
                var type = (string?)field.Attribute("type") ?? "obj";
                if (type is "dt" or "ftr" or "hdr" or "sldNum")
                    continue;

                var shape = field.Parent?.Parent?.Parent;
                if (shape is null || shape.Parent != tree || shape.Name != P + "sp" ||
                    OnlyElement(OnlyElement(OnlyElement(shape, P + "nvSpPr"), P + "nvPr"), P + "ph") != field ||
                    OnlyElement(shape, P + "txBody") is not { } body || IsHidden(shape) || !CanEditBody(shape, body) ||
                    (string?)field.Attribute("orient") is not (null or "horz") ||
                    (string?)field.Attribute("sz") is not (null or "full" or "half" or "quarter"))
                    return null;

                var role = type switch
                {
                    "ctrTitle" => "title",
                    "subTitle" when section => "body",
                    _ => type
                };
                placeholders.Add((role, field, Number(Transform(shape)?.Element(A + "off"), "x")));
            }
            if (placeholders.Count != boxes.Length)
                return null;

            var matches = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (var group in boxes.GroupBy(box => FieldRole(box.Name)))
            {
                var fields = placeholders.Where(field => field.Role == group.Key).OrderBy(field => field.X).ToArray();
                if (fields.Length != group.Count() || fields.Length == 2 &&
                    (fields[0].X is null || fields[0].X == fields[1].X))
                    return null;
                var index = 0;
                // Identify the columns by the gallery and layout coordinates, which slide edits never change.
                foreach (var box in group.OrderBy(box => box.X))
                    matches.Add(box.Name, fields[index++].Element);
            }
            return matches;

            string FieldRole(string name) => name switch
            {
                "Title" => "title",
                "Subtitle" when !section => "subTitle",
                "Subtitle" or "Caption" or "Left Heading" or "Right Heading" => "body",
                _ => "obj"
            };
        }
    }
}
