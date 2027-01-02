using System.Xml.Linq;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private const string ContentTypesPath = OfficePackageView.ContentTypesPath;
    private const string RootRelationshipsPath = "_rels/.rels";
    private const string PowerPointContentType = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string Transitional = "http://schemas.openxmlformats.org/";
    private const string Strict = "http://purl.oclc.org/ooxml/";
    private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private sealed record LayoutReference(string Path, string? MasterPath, string? ThemePath);

    private sealed class Slide(uint id, string path, XElement tree, LayoutReference? layout, SlidePart? part)
    {
        internal uint Id { get; } = id;
        internal string Path { get; } = path;
        internal XElement Tree { get; } = tree;
        internal LayoutReference? Layout { get; } = layout;
        internal SlidePart? Part { get; } = part;
        internal HashSet<uint> Ids { get; } = [];
        internal HashSet<uint> AmbiguousIds { get; } = [];
        internal Dictionary<uint, XElement> TextOnlyTables { get; } = [];
        internal Dictionary<uint, XElement> Shapes { get; } = [];
        internal HashSet<int> BrowserPlaceholders { get; } = [];
    }

    private sealed partial class Deck
    {
        private readonly RawOfficeZip _zip;
        private readonly PackageMemoryBudget _budget;
        private readonly XNamespace P;
        private readonly XNamespace A;
        private readonly XNamespace R;
        private readonly string _presentationPath;
        private readonly XElement _presentation;
        private readonly XElement _types;
        private readonly HashSet<uint> _slideIds = [];
        private readonly LayoutReference[] _registeredLayouts;
        private readonly Dictionary<string, XDocument> _documents = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, XDocument> _changes = new(StringComparer.OrdinalIgnoreCase);
        private LayoutReference? _appendLayout;
        private XElement? _blankSlide;
        private int _nextSlideNumber = 1;

        internal Deck(PresentationPart main, RawOfficeZip zip, PackageMemoryBudget budget, XDocument manifest, bool macroReadOnly)
        {
            _zip = zip;
            _budget = budget;
            _documents.Add(ContentTypesPath, manifest);
            _types = Root(ContentTypesPath, ContentTypes + "Types");
            var rootRelationships = Root(RootRelationshipsPath, Relationships + "Relationships");
            _presentationPath = PartPath(main);
            _presentation = ReadXml(_presentationPath).Root ?? throw new InvalidDataException("The presentation is empty.");
            var prefix = _presentation.Name.NamespaceName switch
            {
                Transitional + "presentationml/2006/main" => Transitional,
                Strict + "presentationml/main" => Strict,
                _ => throw new InvalidDataException("The presentation XML has an unknown namespace.")
            };
            P = _presentation.Name.Namespace;
            A = prefix == Strict ? Strict + "drawingml/main" : Transitional + "drawingml/2006/main";
            R = prefix == Strict ? Strict + "officeDocument/relationships" : Transitional + "officeDocument/2006/relationships";
            if (_presentation.Name != P + "presentation")
                throw new InvalidDataException("The presentation XML has an unexpected root.");

            var size = _presentation.Elements(P + "sldSz").SingleOrDefault();
            if (Number(size, "cx") is not (> 0 and { } width) || Number(size, "cy") is not (> 0 and { } height))
                throw new InvalidDataException("The presentation has no valid slide size.");
            _width = width / EmuPerPoint;
            _height = height / EmuPerPoint;

            _locked = macroReadOnly || _zip.ContainsPathPrefix("_xmlsignatures/") ||
                rootRelationships.Elements(Relationships + "Relationship").Any(element =>
                    ((string?)element.Attribute("Type"))?.Contains("/digital-signature/", StringComparison.OrdinalIgnoreCase) == true) ||
                _types.Elements().Any(element =>
                    ((string?)element.Attribute("ContentType"))?.Contains("digital-signature", StringComparison.OrdinalIgnoreCase) == true) ||
                HasProtection(_presentation);
            if (main.PresentationPropertiesPart is { } properties)
                _locked |= HasProtection(Root(PartPath(properties), P + "presentationPr"));

            var slideList = _presentation.Elements(P + "sldIdLst").SingleOrDefault();
            var usedParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var reference in slideList?.Elements(P + "sldId") ?? [])
            {
                var id = Id(reference);
                var part = Referenced<SlidePart>(main, reference);
                var path = PartPath(part);
                if (_slides.Count >= MaxSlides || id is < 256 or >= 2147483648 || !_slideIds.Add(id) || !usedParts.Add(path))
                    throw new InvalidDataException("The presentation has too many slides or contains invalid slide references.");
                var slide = Root(path, P + "sld");
                _slides.Add(IndexSlide(id, path, ShapeTree(slide), part.SlideLayoutPart is { } layout ? Layout(layout) : null, part));
            }

            _registeredLayouts = (_presentation.Element(P + "sldMasterIdLst")?.Elements(P + "sldMasterId") ?? [])
                .Select(reference => Referenced<SlideMasterPart>(main, reference))
                .SelectMany(master => master.SlideLayoutParts.Select(Layout)
                    .Where(layout => string.Equals(layout.MasterPath, PartPath(master), StringComparison.OrdinalIgnoreCase)))
                .DistinctBy(layout => layout.Path, StringComparer.OrdinalIgnoreCase).ToArray();
        }

        internal void AppendMergeScope(BrowserMergeScope scope)
        {
            scope.Append(_presentationPath);
            foreach (var slide in _slides)
            {
                scope.Append(slide.Id);
                scope.Append(slide.Path);
            }
        }

        private static bool HasProtection(XElement root) =>
            root.DescendantsAndSelf().Any(element => element.Name.LocalName is
                "modifyVerifier" or "writeProtection" or "presentationProtection");

        private T Referenced<T>(OpenXmlPartContainer source, XElement reference) where T : OpenXmlPart =>
            (string?)reference.Attribute(R + "id") is { } id && source.TryGetPartById(id, out var part) && part is T typed
                ? typed : throw new InvalidDataException("The presentation contains an invalid part relationship.");

        private XDocument PresentationDocumentForNotes(bool forEdit)
        {
            var document = _documents[_presentationPath];
            if (!forEdit)
                return document;

            _budget.Charge(96L + document.DescendantNodes().Sum(node =>
                node is XElement element ? 96L + element.Attributes().LongCount() * 96L : 96L));
            return new XDocument(document);
        }

        private static string PartPath(OpenXmlPart part) => part.Uri.OriginalString.TrimStart('/');

        private static LayoutReference Layout(SlideLayoutPart part) =>
            part.SlideMasterPart is { } master
                ? new(PartPath(part), PartPath(master), master.ThemePart is { } theme ? PartPath(theme) : null)
                : new(PartPath(part), null, null);

        private XElement ShapeTree(XElement root) =>
            root.Elements(P + "cSld").SingleOrDefault()?.Elements(P + "spTree").SingleOrDefault()
            ?? throw new InvalidDataException("The slide has no shape tree.");

        private IEnumerable<XElement> ShapeElements(XElement tree) => tree.Elements().Where(element =>
            element.Name != P + "nvGrpSpPr" && element.Name != P + "grpSpPr" && element.Name != P + "extLst");

        private XElement? ShapeProperties(XElement element)
        {
            var name = element.Name.LocalName switch
            {
                "sp" => "nvSpPr",
                "pic" => "nvPicPr",
                "cxnSp" => "nvCxnSpPr",
                "grpSp" => "nvGrpSpPr",
                "graphicFrame" => "nvGraphicFramePr",
                _ => null
            };
            return name is null ? null : OnlyElement(OnlyElement(element, P + name), P + "cNvPr");
        }

        private static XElement? OnlyElement(XElement? parent, XName name)
        {
            var first = parent?.Element(name);
            return first is not null && !first.ElementsAfterSelf(name).Any() ? first : null;
        }

        private int? BrowserPlaceholderRole(XElement shape)
        {
            if (!IsOn((string?)shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Attribute("txBox")))
                return null;

            return (string?)ShapeProperties(shape)?.Attribute("name") switch
            {
                TitleName => Title,
                BodyName => Body,
                _ => null
            };
        }

        private Slide IndexSlide(uint slideId, string path, XElement tree, LayoutReference? layout, SlidePart? part = null)
        {
            var slide = new Slide(slideId, path, tree, layout, part);
            foreach (var properties in tree.Descendants(P + "cNvPr"))
            {
                var id = Id(properties);
                if (id > 0 && !slide.Ids.Add(id))
                    slide.AmbiguousIds.Add(id);
            }
            if (slide.AmbiguousIds.Count != 0)
                IndexTextOnlyTables(slide);
            IndexShapes(tree, 0);
            return slide;

            void IndexShapes(XElement container, int depth)
            {
                foreach (var shape in ShapeElements(container))
                {
                    if (shape.Name == P + "grpSp" && depth < MaxGroupDepth)
                        IndexShapes(shape, depth + 1);
                    if (shape.Name != P + "sp")
                        continue;
                    var id = Id(ShapeProperties(shape));
                    if (id is 0 or > int.MaxValue || slide.AmbiguousIds.Contains(id))
                        continue;
                    slide.Shapes.Add(id, shape);
                    if (depth == 0 && BrowserPlaceholderRole(shape) is { } role)
                        slide.BrowserPlaceholders.Add(role);
                }
            }
        }

        private XDocument ReadXml(string path)
        {
            if (!_documents.TryGetValue(path, out var document))
            {
                document = _zip.ReadXml(path, _budget, Limits.MaxXmlDepth);
                _documents.Add(path, document);
            }
            return document;
        }

        private XElement Root(string path, XName expected) =>
            ReadXml(path).Root is { } root && root.Name == expected
                ? root : throw new InvalidDataException("The presentation part has an unexpected XML root.");

        private void MarkChanged(string path) => _changes[path] = ReadXml(path);

        private void AddPart(string path, XElement root)
        {
            var document = new XDocument(root);
            _documents.Add(path, document);
            _changes.Add(path, document);
        }

        private void AppendSlide(string? layoutType, LayoutReference? anchor = null)
        {
            if (_slides.Count >= MaxSlides)
                throw new InvalidDataException("The presentation has reached the browser's slide limit.");

            if (_blankSlide is null)
            {
                using var template = new RawOfficeZip(OfficeDocumentTemplates.CreatePowerPointPresentation(),
                    Limits.MaxExpandedBytes, _budget, Limits.MaxPartBytes, Limits.MaxEntries);
                _appendLayout = SelectAppendLayout(template);
                _blankSlide = TemplateRoot(template, "ppt/slides/slide1.xml");
                _blankSlide.SetAttributeValue("showMasterSp", "0");
            }
            var root = new XElement(_blankSlide);
            var layout = (layoutType is null ? null : AddSlideLayoutShapes(ShapeTree(root), layoutType, anchor)) ?? _appendLayout!;
            var path = NextPart("slides/slide", ref _nextSlideNumber);
            AddPart(path, root);
            AddContentType(path, PowerPointContentType + "slide+xml");
            AddRelationship(path, layout.Path, "slideLayout");
            RegisterSlide(path, root, layout);
        }

        private LayoutReference SelectAppendLayout(RawOfficeZip template)
        {
            foreach (var layout in _registeredLayouts)
                if ((string?)Root(layout.Path, P + "sldLayout").Attribute("type") == "blank")
                    return layout;
            if (_registeredLayouts.Length > 0)
                return _registeredLayouts[0];

            int masterIndex = 1, layoutIndex = 1, themeIndex = 1;
            var masterPath = NextPart("slideMasters/slideMaster", ref masterIndex);
            var layoutPath = NextPart("slideLayouts/slideLayout", ref layoutIndex);
            var themePath = NextPart("theme/theme", ref themeIndex);
            var master = TemplateRoot(template, "ppt/slideMasters/slideMaster1.xml");
            AddPart(masterPath, master);
            AddPart(layoutPath, TemplateRoot(template, "ppt/slideLayouts/slideLayout1.xml"));
            AddPart(themePath, TemplateRoot(template, "ppt/theme/theme1.xml"));
            AddContentType(masterPath, PowerPointContentType + "slideMaster+xml");
            AddContentType(layoutPath, PowerPointContentType + "slideLayout+xml");
            AddContentType(themePath, "application/vnd.openxmlformats-officedocument.theme+xml");
            var layoutRelationship = AddRelationship(masterPath, layoutPath, "slideLayout");
            AddRelationship(layoutPath, masterPath, "slideMaster");
            AddRelationship(masterPath, themePath, "theme");
            var masterRelationship = AddRelationship(_presentationPath, masterPath, "slideMaster");
            var masterList = PresentationList("sldMasterIdLst");
            var masterId = 2147483648u;
            var masterIds = masterList.Elements(P + "sldMasterId").Select(Id).ToHashSet();
            while (masterIds.Contains(masterId))
                masterId++;
            var layoutId = masterId + 1;
            while (masterIds.Contains(layoutId))
                layoutId++;
            var layoutEntry = master.Element(P + "sldLayoutIdLst")!.Element(P + "sldLayoutId")!;
            layoutEntry.SetAttributeValue("id", layoutId);
            layoutEntry.SetAttributeValue(R + "id", layoutRelationship);
            masterList.Add(new XElement(P + "sldMasterId", new XAttribute("id", masterId),
                new XAttribute(R + "id", masterRelationship)));
            return new LayoutReference(layoutPath, masterPath, themePath);
        }

        private XElement TemplateRoot(RawOfficeZip template, string path)
        {
            var root = template.ReadXml(path, _budget, Limits.MaxXmlDepth).Root!;
            root.Remove();
            if (P.NamespaceName.StartsWith(Strict, StringComparison.Ordinal))
            {
                foreach (var element in root.DescendantsAndSelf())
                {
                    element.Name = TemplateNamespace(element.Name.NamespaceName) + element.Name.LocalName;
                    foreach (var attribute in element.Attributes().ToArray())
                    {
                        if (attribute.IsNamespaceDeclaration)
                        {
                            attribute.Value = TemplateNamespace(attribute.Value).NamespaceName;
                        }
                        else if (TemplateNamespace(attribute.Name.NamespaceName) is var mapped && mapped != attribute.Name.Namespace)
                        {
                            element.Add(new XAttribute(mapped + attribute.Name.LocalName, attribute.Value));
                            attribute.Remove();
                        }
                    }
                }
            }
            return root;
        }

        private XNamespace TemplateNamespace(string name) => name switch
        {
            Transitional + "presentationml/2006/main" => P,
            Transitional + "drawingml/2006/main" => A,
            Transitional + "officeDocument/2006/relationships" => R,
            _ => name
        };

        private XElement PresentationList(string name, params string[] previousNames)
        {
            if (_presentation.Element(P + name) is { } list)
                return list;
            list = new XElement(P + name);
            var previous = _presentation.Elements().LastOrDefault(element =>
                element.Name.Namespace == P && previousNames.Contains(element.Name.LocalName, StringComparer.Ordinal));
            if (previous is null)
                _presentation.AddFirst(list);
            else
                previous.AddAfterSelf(list);
            return list;
        }

        private string NextPart(string relativePrefix, ref int index, string extension = "xml")
        {
            var directory = _presentationPath[..(_presentationPath.LastIndexOf('/') + 1)];
            while (true)
            {
                var path = FormattableString.Invariant($"{directory}{relativePrefix}{index++}.{extension}");
                var relationships = RelationshipsPath(path);
                if (!_zip.Contains(path) && !_documents.ContainsKey(path) && !_zip.Contains(relationships) &&
                    !_documents.ContainsKey(relationships) && !_zip.ContainsPathPrefix(path + "/") &&
                    !_zip.ContainsPathPrefix(relationships + "/") && !_types.Elements(ContentTypes + "Override").Any(element =>
                        string.Equals((string?)element.Attribute("PartName"), "/" + path, StringComparison.OrdinalIgnoreCase)))
                    return path;
            }
        }

        private static string RelationshipsPath(string source)
        {
            var index = source.LastIndexOf('/') + 1;
            return source[..index] + "_rels/" + source[index..] + ".rels";
        }

        private XElement? RelationshipRoot(string path, bool create = false)
        {
            if (!_zip.Contains(path) && !_documents.ContainsKey(path))
            {
                if (!create)
                    return null;
                AddPart(path, new XElement(Relationships + "Relationships"));
            }
            return Root(path, Relationships + "Relationships");
        }

        private string AddRelationship(string source, string destination, string kind)
        {
            var path = RelationshipsPath(source);
            var root = RelationshipRoot(path, create: true)!;
            var ids = root.Elements(Relationships + "Relationship").Select(element => (string?)element.Attribute("Id"))
                .ToHashSet(StringComparer.Ordinal);
            var index = 1;
            string id;
            do
                id = FormattableString.Invariant($"rId{index++}");
            while (ids.Contains(id));
            var origin = new Uri("https://package.invalid/" + source);
            var target = new Uri("https://package.invalid/" + destination);
            root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", R.NamespaceName + "/" + kind),
                new XAttribute("Target", origin.MakeRelativeUri(target).OriginalString)));
            MarkChanged(path);
            return id;
        }

        private void AddContentType(string path, string contentType)
        {
            _types.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + path),
                new XAttribute("ContentType", contentType)));
            MarkChanged(ContentTypesPath);
        }
    }
}
