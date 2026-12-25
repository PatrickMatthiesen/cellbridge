using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private sealed record ChangeableLayout(string Type, XElement Root, Dictionary<string, XElement> Fields,
            bool KeepRelationship = false);
        private sealed record LayoutShape(string Name, uint Id, XElement Shape, bool Former);
        private sealed record LayoutChange(ChangeableLayout Layout, XElement Relationship, LayoutShape[] Shapes,
            HashSet<uint> ReferencedIds);
        private readonly Dictionary<LayoutReference, ChangeableLayout?> _changeableLayouts = [];
        private const string LayoutChangeError = "Open this slide in PowerPoint to change its layout.";

        private void ChangeSlideLayout(BrowserSlideEdit edit)
        {
            if (edit is not { Shape: null, X: null, Y: null, Width: null, Height: null, Text: null, Data: null,
                    Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null,
                    ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send only a slide and layout type for a slide layout change.");
            var nativeType = NativeGalleryType(edit.Type);
            if ((uint)edit.Slide >= (uint)_slides.Count)
                throw new InvalidDataException("Choose a slide in this presentation.");
            var slide = _slides[edit.Slide];
            var change = ReadLayoutChange(slide) ?? throw new InvalidDataException(LayoutChangeError);

            var current = slide.Layout!;
            var candidates = ListedSlideLayouts(current.MasterPath)
                .Select(reference => (Reference: reference, Layout: ReadChangeableLayout(reference)))
                .Where(candidate => candidate.Layout is { } layout && CanRetargetLayout(change.Layout, layout)).ToArray();
            var matches = candidates.Where(candidate => candidate.Layout!.Type == nativeType).ToArray();
            var native = matches.Length == 1 ? matches[0] : matches.FirstOrDefault(candidate => candidate.Reference == current);
            var blanks = candidates.Where(candidate => candidate.Layout!.Type == "blank").ToArray();
            var targetLayout = native.Reference ?? (change.Layout.Type != "blank" && blanks.Length == 1 ? blanks[0].Reference : current);
            var boxes = GalleryBoxes(nativeType)!;
            var pristine = change.Shapes.Where(IsPristineGalleryBox).ToHashSet();
            var remaining = change.Shapes.Where(shape => !pristine.Contains(shape)).OrderBy(shape => shape.Former)
                .ThenBy(shape => shape.Name.StartsWith("Right ", StringComparison.Ordinal)).ToList();
            var assigned = new Dictionary<string, LayoutShape>(StringComparer.Ordinal);
            Assign((box, shape) => box.Name == shape.Name);
            Assign((box, shape) => GalleryFieldRole(box.Name) == GalleryFieldRole(shape.Name));
            Assign((box, shape) => box.Name != "Title" && shape.Name != "Title");

            var activeIds = new List<uint>(boxes.Length);
            var ids = new HashSet<uint>(slide.Ids);
            ids.UnionWith(change.ReferencedIds);
            foreach (var box in boxes)
            {
                var nativeField = native.Layout?.Fields.GetValueOrDefault(box.Name);
                if (assigned.TryGetValue(box.Name, out var reused))
                {
                    activeIds.Add(reused.Id);
                    ShapeProperties(reused.Shape)!.SetAttributeValue("name", box.Name);
                    SetLayoutField(reused.Shape, nativeField);
                    var transform = ObjectTransform(reused.Shape, isTable: false)!;
                    var updated = NewObjectTransform(GalleryBounds(box));
                    foreach (var coordinate in updated.Elements())
                        foreach (var attribute in coordinate.Attributes())
                            transform.Element(coordinate.Name)!.SetAttributeValue(attribute.Name, attribute.Value);
                    continue;
                }

                var empty = pristine.FirstOrDefault(shape => shape.Name == box.Name);
                uint id = empty?.Id ?? 2;
                if (empty is null)
                    while (!ids.Add(id))
                        id++;
                var created = CreateGalleryBox(box, id);
                SetLayoutField(created, nativeField);
                activeIds.Add(id);
                if (empty is null)
                    slide.Tree.Add(created);
                else
                {
                    empty.Shape.ReplaceWith(created);
                    pristine.Remove(empty);
                }
            }

            foreach (var shape in pristine)
                shape.Shape.Remove();
            foreach (var retained in remaining)
                SetLayoutField(retained.Shape, null);
            // Track ownership by ID, including former fields that can be reused after switching layouts again.
            var markers = activeIds.Select(id => FormattableString.Invariant($"{id}")).Concat(
                remaining.Select(shape => FormattableString.Invariant($"~{shape.Id}")));
            SlideTreeIdentity(slide.Tree)!.SetAttributeValue("name", SlideLayoutName + "|" + string.Join("|", markers) + "|");

            if (targetLayout != current)
            {
                change.Relationship.SetAttributeValue("Target",
                    SlidePartUri(slide.Path).MakeRelativeUri(SlidePartUri(targetLayout.Path)).OriginalString);
                MarkChanged(RelationshipsPath(slide.Path));
            }
            _slides[edit.Slide] = IndexSlide(slide.Id, slide.Path, slide.Tree, targetLayout, slide.Part);
            MarkChanged(slide.Path);

            void Assign(Func<GalleryBox, LayoutShape, bool> matchesSlot)
            {
                foreach (var box in boxes)
                {
                    if (assigned.ContainsKey(box.Name))
                        continue;
                    var index = remaining.FindIndex(shape => matchesSlot(box, shape));
                    if (index >= 0)
                    {
                        assigned.Add(box.Name, remaining[index]);
                        remaining.RemoveAt(index);
                    }
                }
            }
        }

        private static string GalleryFieldRole(string name) => name switch
        {
            "Title" => "title",
            "Content" or "Left Content" or "Right Content" => "content",
            "Subtitle" or "Caption" or "Left Heading" or "Right Heading" => "secondary",
            _ => ""
        };

        private LayoutChange? ReadLayoutChange(Slide slide)
        {
            var tree = slide.Tree;
            var content = tree.Parent!;
            var root = content.Parent!;
            var explicitLayout = HasExplicitSlideLayout(tree);
            if (_locked || slide.Layout is not { MasterPath: not null } current ||
                ReadChangeableLayout(current) is not { } layout || !explicitLayout && layout.Type != "blank" ||
                Id(SlideTreeIdentity(tree)) == 0 || !explicitLayout && !string.IsNullOrEmpty(SlideLayoutMarker(tree)) ||
                slide.AmbiguousIds.Count != 0 ||
                root.Elements().Any(element => element != content && element.Name != P + "clrMapOvr") ||
                content.Elements().Any(element => element != tree && element.Name != P + "bg" && !IsSlideCreationId(element)) ||
                tree.Elements().Any(element => element.Name.Namespace != P || element.Name.LocalName is not
                    ("nvGrpSpPr" or "grpSpPr" or "sp" or "pic" or "graphicFrame" or "cxnSp" or "grpSp")))
                return null;

            var relationshipPath = RelationshipsPath(slide.Path);
            if (!_zip.Contains(relationshipPath))
                return null;
            var relationships = Root(relationshipPath, Relationships + "Relationships").Elements().ToArray();
            if (relationships.Any(relationship => relationship.Name != Relationships + "Relationship" ||
                !IsLayoutChangeRelationship((string?)relationship.Attribute("Type"))))
                return null;
            var layoutRelationships = relationships.Where(relationship =>
                (string?)relationship.Attribute("Type") == R.NamespaceName + "/slideLayout").ToArray();
            if (layoutRelationships is not [var layoutRelationship] || IsExternalSlideRelationship(layoutRelationship))
                return null;
            try
            {
                var target = ResolveSlideRelationship(slide.Path, layoutRelationship);
                if (target.Fragment.Length != 0 || !string.Equals(SlidePartPath(target), current.Path, StringComparison.OrdinalIgnoreCase))
                    return null;
            }
            catch (InvalidDataException)
            {
                return null;
            }

            var shapes = new List<LayoutShape>();
            var nativeFields = new HashSet<XElement>();
            var activeNames = new HashSet<string>(StringComparer.Ordinal);
            foreach (var shape in tree.Elements(P + "sp"))
            {
                var former = IsTrackedSlideLayoutField(tree, shape, former: true);
                var name = explicitLayout ? ReadOwnedName(shape, former)
                    : BrowserPlaceholderRole(shape) switch { Title => "Title", Body => "Content", _ => null };
                if (name is null || GalleryFieldRole(name).Length == 0)
                    continue;
                var id = Id(ShapeProperties(shape));
                var field = Placeholder(shape);
                var source = layout.Fields.GetValueOrDefault(name);
                if (id is 0 or > int.MaxValue || !former && !activeNames.Add(name) ||
                    !TryReadObjectLocks(shape, out var locks, field) ||
                    locks is not null && (locks.HasElements || locks.Attributes().Any(attribute =>
                        !attribute.IsNamespaceDeclaration && HasObjectLock(locks, attribute.Name.LocalName))) ||
                    OnlyElement(shape, P + "txBody") is not { } body || !CanEditBody(shape, body) ||
                    ObjectTransform(shape, isTable: false) is not { } transform ||
                    !HasValidOrientation(transform) || ReadBounds(transform) is null)
                    return null;
                if (field is not null)
                {
                    if (former || source is null || !XNode.DeepEquals(NewLayoutField(source), field))
                        return null;
                    nativeFields.Add(field);
                }
                else if (!IsOn((string?)shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Attribute("txBox")))
                    return null;
                shapes.Add(new(name, id, shape, former));
            }

            // A layout change may detach a field or change its geometry. Check dependencies before any write.
            var referencedIds = LayoutShapeReferences(root).ToHashSet();
            if (tree.Descendants(P + "ph").Any(field => !nativeFields.Contains(field)) ||
                shapes.Any(shape => referencedIds.Contains(shape.Id)))
                return null;

            return new(layout, layoutRelationship, shapes.ToArray(), referencedIds);

            string? ReadOwnedName(XElement shape, bool former) => IsOwnedSlideLayoutField(tree, shape) || former
                ? (string?)ShapeProperties(shape)?.Attribute("name") : null;
        }

        private IEnumerable<uint> LayoutShapeReferences(XElement root)
        {
            foreach (var element in root.Descendants())
            {
                if ((element.Name == A + "stCxn" || element.Name == A + "endCxn") && Id(element) is > 0 and var connectorId)
                    yield return connectorId;
                foreach (var attribute in element.Attributes())
                    if (IsShapeReference(attribute) && uint.TryParse(attribute.Value, out var target))
                        yield return target;
            }
        }

        private bool IsSlideCreationId(XElement element) => element.Name == P + "extLst" &&
            element.Elements().All(extension => extension.Name == P + "ext" &&
                extension.Elements().Any() && extension.Elements().All(value => value.Name == Presentation2010 + "creationId" &&
                    !value.HasElements));

        private bool IsLayoutChangeRelationship(string? type) => type?.StartsWith(R.NamespaceName + "/", StringComparison.Ordinal) == true &&
            type[(R.NamespaceName.Length + 1)..] is "slideLayout" or "notesSlide" or "image" or "chart" or "hyperlink" or "slide";

        private ChangeableLayout? ReadChangeableLayout(LayoutReference reference)
        {
            if (_changeableLayouts.TryGetValue(reference, out var cached))
                return cached;
            ChangeableLayout? layout;
            try
            {
                layout = Read();
            }
            catch (InvalidDataException)
            {
                layout = null;
            }
            _changeableLayouts.Add(reference, layout);
            return layout;

            ChangeableLayout? Read()
            {
                if (reference.MasterPath is not { } master || !ListedSlideLayouts(master).Contains(reference))
                    return null;
                var root = Root(reference.Path, P + "sldLayout");
                var untyped = root.Attribute("type") is null;
                var type = (string?)root.Attribute("type") ?? "blank";
                var content = OnlyElement(root, P + "cSld");
                var background = untyped ? OnlyElement(content, P + "bg") : null;
                if (GalleryBoxes(type) is not { } boxes ||
                    !IsValidFlip((string?)root.Attribute("showMasterSp")) ||
                    root.Elements().Any(element => element != content && (element.Name != P + "clrMapOvr" ||
                        element.Elements().Any(mapping => mapping.Name != A + "masterClrMapping"))) ||
                    OnlyElement(content, P + "spTree") is not { } tree ||
                    content!.Elements().Any(element => element != tree && element != background) ||
                    root.DescendantsAndSelf().Attributes().Any(attribute => attribute.Name.Namespace == R) ||
                    ShapeElements(tree).Any(shape => shape.Name != P + "sp" || Placeholder(shape) is null) ||
                    tree.Element(P + "extLst") is not null || MatchLayoutFields(root, boxes) is not { } fields)
                    return null;

                var masterRoot = Root(master, P + "sldMaster");
                if (masterRoot.Element(P + "timing") is not null)
                    return null;
                if (untyped)
                    return IsEmptyUntypedLayout(tree, reference.Path, master) ? new(type, root, fields, KeepRelationship: true) : null;
                if (fields.Count == 0)
                    return new(type, root, fields);

                var masterFields = Placeholders(master, P + "sldMaster").ByType;
                var styles = masterRoot.Element(P + "txStyles");
                foreach (var field in fields.Values)
                {
                    var role = PlaceholderType((string?)field.Attribute("type") ?? "obj");
                    var inheritedStyle = styles?.Element(P + (role == "title" ? "titleStyle" : "bodyStyle"));
                    var otherStyle = styles?.Element(P + "otherStyle");
                    if (!NeutralPlaceholderStyle(field.Parent!.Parent!.Parent!) ||
                        masterFields.TryGetValue(role, out var masterField) && !NeutralPlaceholderStyle(masterField) ||
                        !XNode.DeepEquals(inheritedStyle is { HasElements: true } ? new XElement(P + "otherStyle", inheritedStyle.Nodes()) : null,
                            otherStyle is { HasElements: true } ? new XElement(P + "otherStyle", otherStyle.Nodes()) : null))
                        return null;
                }
                return new(type, root, fields);
            }
        }

        private bool IsEmptyUntypedLayout(XElement tree, string layoutPath, string masterPath)
        {
            if (!tree.Elements().Select(element => element.Name).SequenceEqual([P + "nvGrpSpPr", P + "grpSpPr"]) ||
                tree.Descendants(P + "ph").Any() || RelationshipRoot(RelationshipsPath(layoutPath)) is not { } relationships ||
                relationships.Elements().ToArray() is not [var master] || master.Name != Relationships + "Relationship" ||
                (string?)master.Attribute("Type") != R.NamespaceName + "/slideMaster")
                return false;

            var target = ResolveSlideRelationship(layoutPath, master);
            return target.Fragment.Length == 0 && string.Equals(SlidePartPath(target), masterPath, StringComparison.OrdinalIgnoreCase);
        }

        private bool NeutralPlaceholderStyle(XElement shape)
        {
            // Direct formatting on a moved slide shape survives. Layout-specific inherited formatting cannot be detached safely.
            var properties = OnlyElement(shape, P + "spPr");
            var drawing = OnlyElement(OnlyElement(shape, P + "nvSpPr"), P + "cNvSpPr");
            var body = OnlyElement(shape, P + "txBody");
            return shape.Elements().All(element => element.Name == P + "nvSpPr" || element == properties || element == body) &&
                properties is not null && properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
                properties.Elements().All(element => element.Name == A + "xfrm" &&
                    !element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration)) &&
                drawing is not null && !drawing.HasElements &&
                body is not null && body.Elements().All(element => element.Name == A + "p"
                    ? element.Elements().All(child => child.Name == A + "r" && child.Elements().All(text => text.Name == A + "t") ||
                        child.Name == A + "endParaRPr" && IsEmpty(child))
                    : (element.Name == A + "bodyPr" || element.Name == A + "lstStyle") && IsEmpty(element));

            static bool IsEmpty(XElement element) => !element.HasElements &&
                element.Attributes().All(attribute => attribute.IsNamespaceDeclaration);
        }

        private bool CanRetargetLayout(ChangeableLayout before, ChangeableLayout after)
        {
            // An untyped layout can have its own background. Keep its exact relationship and use local text boxes.
            if (before.KeepRelationship || after.KeepRelationship || IsMasterArtworkHidden(before) != IsMasterArtworkHidden(after))
                return false;
            var previous = FooterFields(before);
            var next = FooterFields(after);
            return previous.Length == next.Length && previous.Zip(next, XNode.DeepEquals).All(equal => equal);

            XElement[] FooterFields(ChangeableLayout layout) => ShapeTree(layout.Root).Elements(P + "sp").Where(shape =>
                (string?)Placeholder(shape)?.Attribute("type") is "dt" or "ftr" or "hdr" or "sldNum").ToArray();
        }

        private static bool IsMasterArtworkHidden(ChangeableLayout layout) =>
            (string?)layout.Root.Attribute("showMasterSp") is "0" or "false";

        private bool IsPristineGalleryBox(LayoutShape shape)
        {
            if (shape.Former)
                return false;
            var copy = new XElement(shape.Shape);
            SetLayoutField(copy, null);
            foreach (var type in new[] { "title", "obj", "secHead", "twoObj", "twoTxTwoObj", "titleOnly", "objTx" })
                foreach (var box in GalleryBoxes(type)!)
                    if (box.Name == shape.Name && PristineMarkupMatches(copy, CreateGalleryBox(box, shape.Id)))
                        return true;
            return false;
        }

        private static bool PristineMarkupMatches(XElement current, XElement expected)
        {
            if (current.Name != expected.Name ||
                current.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) != expected.Attributes().Count() ||
                expected.Attributes().Any(attribute => (string?)current.Attribute(attribute.Name) != attribute.Value) ||
                current.Nodes().Any(node => node is not XElement && (node is not XText text || !string.IsNullOrWhiteSpace(text.Value))))
                return false;

            var actualChildren = current.Elements().ToArray();
            var expectedChildren = expected.Elements().ToArray();
            return actualChildren.Length == expectedChildren.Length &&
                actualChildren.Zip(expectedChildren, PristineMarkupMatches).All(matches => matches);
        }

        private void SetLayoutField(XElement shape, XElement? field)
        {
            var properties = shape.Element(P + "nvSpPr")!;
            properties.Element(P + "cNvSpPr")!.SetAttributeValue("txBox", field is null ? "1" : null);
            Placeholder(shape)?.Remove();
            if (field is not null)
                properties.Element(P + "nvPr")!.Add(NewLayoutField(field));
        }
    }
}
