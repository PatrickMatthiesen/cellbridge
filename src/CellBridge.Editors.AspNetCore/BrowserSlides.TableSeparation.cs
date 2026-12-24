using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const string TableModificationExtension = "{D42A27DB-BD31-4B8C-83A1-F6EECF244321}";
        private sealed record SeparationRelationship(string Source, string Type, string? Target, bool HasFragment);
        private SeparationRelationship[]? _separationRelationships;
        private bool _checkedSeparationRelationships;

        private void SeparateTableObjects(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not
                {
                    Shape: > 0 and { } id, SlideId: { } slideId,
                    X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null, ChartPoint: null,
                    CornerRadius: null, Rotation: null, TableFormat: null, ChartLabel: null, LineStyle: null,
                    TextBox: null, ExtraProperties: null or { Count: 0 }
                } || slide.Id != slideId || SeparableShapeIdentity(slide, (uint)id) is not { } identity)
                throw new InvalidDataException("Choose a table and shape that can be separated on this slide.");

            identity.SetAttributeValue("id", NextObjectId(slide));
            MarkChanged(slide.Path);
        }

        private XElement? SeparableShapeIdentity(Slide slide, uint id)
        {
            if (_locked || slide.TextOnlyTables.GetValueOrDefault(id) is not { } frame ||
                slide.Tree.Document?.Root is not { } root || (string?)root.Attribute("show") is not (null or "1" or "true") ||
                !CanEditTable(frame, parent: null) || !SeparationLocksAllow(frame, isTable: true) ||
                NativeTable(frame) is not { } table || ReadTableGrid(table) is null ||
                !HasSeparationBounds(frame, isTable: true))
                return null;

            // TextOnlyTables already proves that exactly two native identities use this ID.
            var shape = slide.Tree.Elements(P + "sp").FirstOrDefault(candidate => Id(ShapeProperties(candidate)) == id);
            if (shape is null || BrowserPlaceholderRole(shape) is not null || !SeparationLocksAllow(shape, isTable: false) ||
                !HasSeparationBounds(shape, isTable: false) ||
                (string?)OnlyElement(OnlyElement(shape, P + "spPr"), A + "prstGeom")?.Attribute("prst") != "rect" ||
                !HasSimpleSeparationMarkup(root, slide.Tree, frame) || !HasSimpleSeparationRelationships(slide))
                return null;

            return ShapeProperties(shape);
        }

        private bool HasSeparationBounds(XElement shape, bool isTable)
        {
            var transform = ObjectTransform(shape, isTable);
            return HasValidOrientation(transform) && ReadBounds(transform) is not null;
        }

        private bool SeparationLocksAllow(XElement shape, bool isTable) =>
            TryReadObjectLocks(shape, out var locks) && (locks is null || !locks.HasElements &&
                locks.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
                    attribute.Name.Namespace == XNamespace.None && (attribute.Value is "0" or "false" ||
                        // PowerPoint tables can disallow grouping while allowing ordinary edits.
                        isTable && attribute.Name.LocalName == "noGrp" && attribute.Value is "1" or "true")));

        private bool HasSimpleSeparationMarkup(XElement root, XElement tree, XElement frame)
        {
            if (!OnlyChildren(root, P, "cSld", "clrMapOvr") ||
                !OnlyChildren(tree.Parent!, P, "bg", "spTree") ||
                !OnlyChildren(tree, P, "nvGrpSpPr", "grpSpPr", "sp", "graphicFrame", "pic"))
                return false;

            var tableProperties = OnlyElement(OnlyElement(frame, P + "nvGraphicFramePr"), P + "nvPr");
            var list = OnlyElement(tableProperties, P + "extLst");
            var extension = OnlyElement(list, P + "ext");
            var marker = OnlyElement(extension, Presentation2010 + "modId");
            if (list is not null && (extension is null || marker is null ||
                list.Elements().Count() != 1 || extension.Elements().Count() != 1 ||
                !OnlyAttributes(list) || !OnlyAttributes(extension, "uri") || !OnlyAttributes(marker, "val") ||
                (string?)extension.Attribute("uri") != TableModificationExtension || marker.HasElements ||
                !uint.TryParse((string?)marker.Attribute("val"), out _) || !string.IsNullOrWhiteSpace(list.Value)))
                return false;

            foreach (var element in root.DescendantsAndSelf())
            {
                if (element == list || element == extension || element == marker)
                    continue;

                var name = element.Name.LocalName;
                var supported = element.Name.Namespace == P ? name is
                    "sld" or "cSld" or "spTree" or "bg" or "bgPr" or "clrMapOvr" or "nvGrpSpPr" or "grpSpPr" or
                    "cNvGrpSpPr" or "sp" or "nvSpPr" or "cNvPr" or "cNvSpPr" or "nvPr" or "spPr" or "txBody" or
                    "graphicFrame" or "nvGraphicFramePr" or "cNvGraphicFramePr" or "xfrm" or
                    "pic" or "nvPicPr" or "cNvPicPr" or "blipFill" or "style"
                    : element.Name.Namespace == A && name is
                        "xfrm" or "off" or "ext" or "chOff" or "chExt" or "masterClrMapping" or "overrideClrMapping" or
                        "prstGeom" or "avLst" or "gd" or "solidFill" or "noFill" or "srgbClr" or "schemeClr" or
                        "sysClr" or "alpha" or "tint" or "shade" or "ln" or "lnL" or "lnR" or "lnT" or "lnB" or
                        "prstDash" or "round" or "headEnd" or "tailEnd" or "bodyPr" or "lstStyle" or "p" or "pPr" or
                        "r" or "rPr" or "endParaRPr" or "defRPr" or "br" or "t" or "fld" or "latin" or "ea" or "cs" or
                        "buNone" or "buChar" or "spLocks" or "picLocks" or "graphicFrameLocks" or "graphic" or
                        "graphicData" or "tbl" or "tblPr" or "tableStyleId" or "tblGrid" or "gridCol" or "tr" or "tc" or
                        "tcPr" or "txBody" or "blip" or "srcRect" or "stretch" or "fillRect" or "lnRef" or "fillRef" or
                        "effectRef" or "fontRef";

                if (!supported || element.Name == P + "cNvPr" && (Id(element) == 0 || !element.Ancestors().Contains(tree)) ||
                    element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    (attribute.Name.Namespace == XNamespace.None
                        ? IsShapeReference(attribute) || attribute.Name.LocalName == "id" &&
                            element.Name != P + "cNvPr" && element.Name != A + "fld"
                        : attribute.Name != XNamespace.Xml + "space" &&
                            !(element.Name == A + "blip" && attribute.Name == R + "embed"))))
                    return false;
            }
            return true;
        }

        private bool HasSimpleSeparationRelationships(Slide slide)
        {
            if (slide.Layout?.Path is not { } layout || slide.Part is not { } part)
                return false;
            try
            {
                if (!_checkedSeparationRelationships)
                {
                    _checkedSeparationRelationships = true;
                    _separationRelationships = ReadSeparationRelationships();
                }
                if (_separationRelationships is null)
                    return false;

                var notes = part.NotesSlidePart is { } notesPart ? PartPath(notesPart) : null;
                var layoutLinks = 0;
                var notesLinks = 0;
                var notesBacklinks = 0;
                var presentationLinks = 0;
                foreach (var link in _separationRelationships)
                {
                    if (SamePart(link.Source, slide.Path))
                    {
                        if (link.Target is null || link.HasFragment)
                            return false;
                        if (link.Type == R.NamespaceName + "/slideLayout" && SamePart(link.Target, layout))
                            layoutLinks++;
                        else if (link.Type == R.NamespaceName + "/notesSlide" && SamePart(link.Target, notes))
                            notesLinks++;
                        else if (link.Type != R.NamespaceName + "/image" || !_zip.Contains(link.Target))
                            return false;
                    }
                    if (!SamePart(link.Target, slide.Path))
                        continue;
                    if (link.HasFragment || link.Type != R.NamespaceName + "/slide")
                        return false;
                    if (SamePart(link.Source, _presentationPath))
                        presentationLinks++;
                    else if (SamePart(link.Source, notes))
                        notesBacklinks++;
                    else
                        return false;
                }
                var expectedNotesLinks = notes is null ? 0 : 1;
                return layoutLinks == 1 && presentationLinks == 1 &&
                    notesLinks == expectedNotesLinks && notesBacklinks == expectedNotesLinks;
            }
            catch (Exception error) when (error is InvalidDataException or XmlException or OpenXmlPackageException)
            {
                // Keep the table projected with its existing text-only capability.
                return false;
            }

            static bool SamePart(string? left, string? right) =>
                left is not null && right is not null &&
                string.Equals(left, Uri.UnescapeDataString(right), StringComparison.OrdinalIgnoreCase);
        }

        private SeparationRelationship[] ReadSeparationRelationships()
        {
            // Bound optional dependency checks independently of the canvas projection.
            var budget = new PackageMemoryBudget(4 * 1024 * 1024);
            var links = new List<SeparationRelationship>();
            foreach (var path in _zip.PartPaths.Where(path => path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            {
                var marker = path.LastIndexOf("_rels/", StringComparison.Ordinal);
                if (marker < 0 || marker > 0 && path[marker - 1] != '/')
                    throw new InvalidDataException("The presentation contains an invalid relationship part.");
                var source = path[..marker] + path[(marker + "_rels/".Length)..^".rels".Length];
                var root = _zip.ReadXml(path, budget, Limits.MaxXmlDepth).Root;
                if (root?.Name != Relationships + "Relationships" || !OnlyAttributes(root))
                    throw new InvalidDataException("The presentation contains an invalid relationship part.");
                var ids = new HashSet<string>(StringComparer.Ordinal);
                foreach (var relationship in root.Elements())
                {
                    if (relationship.Name != Relationships + "Relationship" || relationship.HasElements ||
                        !OnlyAttributes(relationship, "Id", "Type", "Target", "TargetMode") ||
                        (string?)relationship.Attribute("Id") is not { Length: > 0 } id || !ids.Add(id) ||
                        (string?)relationship.Attribute("Type") is not { Length: > 0 } type)
                        throw new InvalidDataException("The presentation contains an invalid relationship.");
                    var target = IsExternalSlideRelationship(relationship) ? null : ResolveSlideRelationship(source, relationship);
                    links.Add(new(Uri.UnescapeDataString(source), type,
                        target is null ? null : Uri.UnescapeDataString(SlidePartPath(target)), target is { Fragment.Length: > 0 }));
                }
            }
            return links.ToArray();
        }
    }
}
