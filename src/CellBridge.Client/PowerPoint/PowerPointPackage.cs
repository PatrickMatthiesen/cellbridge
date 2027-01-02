using System.Collections.Immutable;
using System.Globalization;
using System.Xml.Linq;
using CellBridge.Storage.Abstractions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.PowerPoint;

internal sealed partial class PowerPointPackage : IDisposable
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string ContentTypes = "[Content_Types].xml";
    private const string PowerPointContentType = "application/vnd.openxmlformats-officedocument.presentationml.";
    internal const int MaxTextCharacters = 1_000_000;

    private static readonly OfficePackageLimits Limits = new();
    private readonly PackageMemoryBudget _budget;
    private readonly RawOfficeZip _zip;
    private readonly int _maxXmlDepth;
    private readonly bool _ownsZip;
    private readonly bool _usePackageView;
    private readonly Dictionary<string, XDocument> _loaded = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, XDocument> _changed = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _removed = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<uint, Slide> _slides = [];
    private readonly XElement _presentation;
    private readonly string _presentationRelationships;

    private sealed record Slide(uint Id, int Position, string Part, XElement? PresentationEntry = null)
    {
        internal XElement Entry => PresentationEntry
            ?? throw new InvalidOperationException("Slide structure cannot be edited through the notes package.");
    }

    private sealed record RelationshipIndex(XElement[] All, Dictionary<string, XElement> ById,
        Dictionary<string, XElement?> ByType)
    {
        internal static readonly RelationshipIndex Empty = new([], new(StringComparer.Ordinal), new(StringComparer.Ordinal));
    }

    private sealed record Shape(uint Id, XElement Element, XElement Properties);
    internal sealed record TextTarget(string SlideIdentity, string? Identity, string? Text, string? Markup);

    internal PowerPointPackage(RawOfficeZip.Snapshot snapshot, bool macroReadOnly = false)
        : this(snapshot, new PackageMemoryBudget(Limits.MaxSessionBytes))
    {
        MacroReadOnly = macroReadOnly;
    }

    private PowerPointPackage(RawOfficeZip.Snapshot snapshot, PackageMemoryBudget budget)
        : this(OpenZip(snapshot, budget), budget, Limits.MaxXmlDepth, ownsZip: true)
    {
        _usePackageView = snapshot.Stream is not null;
    }

    private PowerPointPackage(RawOfficeZip.EditorInput input, PackageMemoryBudget budget)
        : this(new RawOfficeZip(input, Limits, budget), budget, Limits.MaxXmlDepth, ownsZip: true)
    {
        _usePackageView = true;
    }

    internal PowerPointPackage(RawOfficeZip zip, PackageMemoryBudget budget, int maxXmlDepth, bool ownsZip = false)
    {
        _zip = zip;
        _budget = budget;
        _maxXmlDepth = maxXmlDepth;
        _ownsZip = ownsZip;
        try
        {
            PresentationPart = FindRelatedPart("", "officeDocument")
                ?? throw new InvalidDataException("The package has no presentation relationship.");
            _presentationRelationships = RelationshipsPath(PresentationPart);
            _presentation = Root(PresentationPart, P + "presentation");
            var presentationRelationships = ReadRelationshipIndex(PresentationPart);
            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in _presentation.Elements(P + "sldIdLst").SingleOrDefault()?.Elements(P + "sldId") ?? [])
            {
                var id = ReadId(entry, "id");
                var part = FindReferencedPart(PresentationPart, presentationRelationships, entry, "slide");
                if (id is < 256 or >= 2147483648 || !paths.Add(part) ||
                    !_slides.TryAdd(id, new Slide(id, _slides.Count, part, entry)))
                    throw new InvalidDataException("The presentation contains a duplicate or invalid slide ID or part.");
            }
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    private PowerPointPackage(RawOfficeZip zip, PackageMemoryBudget budget, int maxXmlDepth, string presentationPath,
        XDocument presentationDocument, IReadOnlyList<(uint Id, string Part)> slides)
    {
        _zip = zip;
        _budget = budget;
        _maxXmlDepth = maxXmlDepth;
        PresentationPart = presentationPath;
        _presentationRelationships = RelationshipsPath(presentationPath);
        _loaded.Add(presentationPath, presentationDocument);
        _presentation = Root(presentationPath, P + "presentation");
        _slides.EnsureCapacity(slides.Count);
        foreach (var (id, part) in slides)
            _slides.Add(id, new Slide(id, _slides.Count, part));
    }

    // The editor has already validated the slide references. Pass a private document when editing notes.
    internal static PowerPointPackage OpenForEditorNotes(RawOfficeZip zip, PackageMemoryBudget budget, int maxXmlDepth,
        string presentationPath, XDocument presentationDocument, IReadOnlyList<(uint Id, string Part)> slides) =>
        new(zip, budget, maxXmlDepth, presentationPath, presentationDocument, slides);

    private static RawOfficeZip OpenZip(RawOfficeZip.Snapshot snapshot, PackageMemoryBudget budget)
    {
        CheckSize(snapshot.Length);
        return snapshot.Open(Limits, budget);
    }

    internal string PresentationPart { get; }
    internal bool MacroReadOnly { get; private set; }
    internal bool HasChanges => _changed.Count != 0 || _removed.Count != 0;

    private const string SizeError = "The presentation exceeds the package size limit.";

    internal static PowerPointPackage OpenForEditor(ChunkMapStream input)
    {
        var editorInput = RawOfficeZip.EditorInput.Read(input, Limits.MaxPackageBytes, SizeError);
        var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
        budget.Charge(editorInput.AllocatedBytes + editorInput.BufferCapacity);
        return new PowerPointPackage(editorInput, budget);
    }

    internal static byte[] ReadBytes(Stream input, CancellationToken cancellationToken) =>
        BrowserPackageInput.Read(input, Limits.MaxPackageBytes, SizeError, cancellationToken).Bytes;

    internal static void CheckSize(long length)
    {
        if (length > Limits.MaxPackageBytes)
            throw new InvalidDataException(SizeError);
    }

    internal void ValidatePresentation()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2007),
        };
        if (_usePackageView)
        {
            var manifest = OfficePackageView.ReadManifest(_zip, _budget, _maxXmlDepth);
            using var view = OfficePackageView.Open(_zip, _budget, manifest);
            using var document = PresentationDocument.Open(view, settings);
            ValidatePresentationPart(document, manifest);
            _loaded.Add(ContentTypes, manifest);
            return;
        }

        using var stream = _zip.OpenPackageStream();
        using var snapshot = PresentationDocument.Open(stream, false, settings);
        ValidatePresentationPart(snapshot);
    }

    private void ValidatePresentationPart(PresentationDocument document, XDocument? manifest = null)
    {
        if (document.DocumentType is not (PresentationDocumentType.Presentation or PresentationDocumentType.MacroEnabledPresentation) ||
            document.PresentationPart is not { } main || main.Uri.OriginalString != "/" + PresentationPart)
            throw new InvalidDataException("The package must be a .pptx or .pptm presentation.");
        MacroReadOnly = document.DocumentType == PresentationDocumentType.MacroEnabledPresentation &&
            OfficeMacroPackage.RequiresReadOnly(main, _zip, _budget, _maxXmlDepth, manifest);
    }

    private void RequireMacroEditsAllowed()
    {
        if (MacroReadOnly)
            throw new InvalidOperationException(OfficeMacroPackage.ReadOnlyMessage);
    }

    internal bool IsReadOnly()
    {
        if (MacroReadOnly || _zip.ContainsPathPrefix("_xmlsignatures/") || Relationships("").Any(relationship =>
                ((string?)relationship.Attribute("Type"))?.Contains("/digital-signature/", StringComparison.OrdinalIgnoreCase) == true) ||
            Root(ContentTypes, Ct + "Types").Elements().Any(element =>
                ((string?)element.Attribute("ContentType"))?.Contains("digital-signature", StringComparison.OrdinalIgnoreCase) == true) ||
            HasProtection(_presentation))
            return true;

        return FindRelatedPart(PresentationPart, "presProps") is { } properties &&
            HasProtection(Root(properties, P + "presentationPr"));
    }

    private static bool HasProtection(XElement root) => root.DescendantsAndSelf().Any(element =>
        element.Name.LocalName is "modifyVerifier" or "writeProtection" or "presentationProtection");

    internal IReadOnlyList<PowerPointSlide> ListSlides() =>
        _slides.Values.Select(ReadSlide).ToImmutableList();

    internal PowerPointSlide ReadSlide(uint id) => ReadSlide(GetSlide(id));

    private PowerPointSlide ReadSlide(Slide slide)
    {
        var shapes = ReadShapes(ShapeTree(slide.Part, "sld"))
            .Select(shape => new PowerPointShape(shape.Id, Required(shape.Properties, "name"),
                ReadText(shape.Element.Element(P + "txBody")))).ToImmutableList();
        return new PowerPointSlide(slide.Id, shapes, NotesTarget(slide.Id).Text)
        {
            Position = slide.Position,
        };
    }

    internal TextTarget ShapeTarget(uint slideId, uint shapeId)
    {
        var slide = GetSlide(slideId);
        var shape = EditableShape(slide, shapeId);
        var identity = string.Join("/", shape.Element.AncestorsAndSelf()
            .Where(element => element.Name == P + "grpSp" || element == shape.Element)
            .Select(element => ShapeProperties(element)?.ToString(SaveOptions.DisableFormatting)));
        var body = shape.Element.Element(P + "txBody")!;
        return new(SlideIdentity(slideId), identity, ReadText(body), body.ToString(SaveOptions.DisableFormatting));
    }

    internal string SlideIdentity(uint slideId)
    {
        var slide = GetSlide(slideId);
        var data = Root(slide.Part, P + "sld").Elements(P + "cSld").SingleOrDefault();
        var creationId = data?.Element(P + "extLst")?.Elements(P + "ext")
            .SelectMany(extension => extension.Elements(P14 + "creationId")).SingleOrDefault();
        return slide.Part + ":" + (creationId is null ? null : ReadId(creationId, "val"));
    }

    internal void SetShapeText(uint slideId, uint shapeId, string text)
    {
        RequireMacroEditsAllowed();
        var slide = GetSlide(slideId);
        var shape = EditableShape(slide, shapeId);
        var body = shape.Element.Element(P + "txBody")!;
        if (SetText(body, text))
            Change(slide.Part);
    }

    private Shape EditableShape(Slide slide, uint id)
    {
        var tree = ShapeTree(slide.Part, "sld");
        var shape = ReadShapes(tree).SingleOrDefault(shape => shape.Id == id)
            ?? throw new KeyNotFoundException($"Slide {slide.Id} has no shape {id}.");
        if (tree.Descendants(P + "cNvPr").Count(properties => (uint?)properties.Attribute("id") == id) != 1)
            throw new InvalidOperationException($"Slide {slide.Id} has an ambiguous shape ID {id}.");
        if (shape.Element.Name != P + "sp" || shape.Element.Elements(P + "txBody").Count() != 1)
            throw new InvalidOperationException($"Shape {id} on slide {slide.Id} has no editable text body.");
        return shape;
    }

    private static IReadOnlyList<Shape> ReadShapes(XElement tree)
    {
        var shapes = new List<Shape>();
        var ids = new HashSet<uint>();
        foreach (var element in tree.Descendants())
        {
            if (element.Parent != tree && element.Parent!.Name != P + "grpSp")
                continue;
            if (element.Ancestors().TakeWhile(parent => parent != tree).Any(parent => parent.Name != P + "grpSp"))
                continue;
            if (ShapeProperties(element) is not { } properties)
                continue;
            var id = ReadId(properties, "id");
            if (id == 0 || !ids.Add(id))
                throw new InvalidOperationException("The slide contains an invalid or duplicate shape ID.");
            shapes.Add(new(id, element, properties));
        }

        return shapes;
    }

    private static XElement? ShapeProperties(XElement element)
    {
        var properties = element.Name == P + "sp" ? "nvSpPr"
            : element.Name == P + "grpSp" ? "nvGrpSpPr"
            : element.Name == P + "pic" ? "nvPicPr"
            : element.Name == P + "graphicFrame" ? "nvGraphicFramePr"
            : element.Name == P + "cxnSp" ? "nvCxnSpPr"
            : element.Name == P + "contentPart" ? "nvContentPartPr"
            : null;
        return properties is null ? null : element.Element(P + properties)?.Element(P + "cNvPr");
    }

    private XElement ShapeTree(string part, string root) =>
        Root(part, P + root).Elements(P + "cSld").SingleOrDefault()?.Elements(P + "spTree").SingleOrDefault()
        ?? throw new InvalidDataException($"'{part}' has no slide shape tree.");

    private static string? ReadText(XElement? body) => body is null ? null : string.Join("\n",
        body.Elements(A + "p").Select(paragraph => string.Concat(paragraph.Elements().Select(element =>
            element.Name == A + "br" ? "\n"
            : element.Name == A + "r" || element.Name == A + "fld"
                ? (string?)element.Element(A + "t") : null))));

    private static bool SetText(XElement body, string text)
    {
        if (ReadText(body) == text)
            return false;
        var paragraphs = body.Elements(A + "p").ToArray();
        if (paragraphs.Any(paragraph => paragraph.Element(A + "br") is not null))
            throw new InvalidOperationException("The text body contains soft line breaks and cannot be rewritten.");
        if (!CanRewriteText(body))
            throw new InvalidOperationException("The text body contains fields or unsupported markup.");

        var lines = text.Split('\n');
        for (var index = 0; index < lines.Length; index++)
        {
            var paragraph = index < paragraphs.Length ? paragraphs[index] : new XElement(A + "p",
                paragraphs.LastOrDefault()?.Element(A + "pPr"), paragraphs.LastOrDefault()?.Element(A + "endParaRPr"));
            if (paragraph.Parent is null)
                body.Add(paragraph);
            if (string.Concat(paragraph.Elements(A + "r").Select(run => run.Element(A + "t")!.Value)) == lines[index])
                continue;
            var runs = paragraph.Elements(A + "r").ToArray();
            if (runs.Length == 0)
            {
                var run = new XElement(A + "r", new XElement(A + "t", ""));
                if (paragraph.Element(A + "endParaRPr") is { } end)
                    end.AddBeforeSelf(run);
                else
                    paragraph.Add(run);
                runs = [run];
            }
            var offset = 0;
            for (var runIndex = 0; runIndex < runs.Length; runIndex++)
            {
                var value = runs[runIndex].Element(A + "t")!;
                var remaining = lines[index].Length - offset;
                var count = runIndex == runs.Length - 1 ? remaining : Math.Min(remaining, value.Value.Length);
                if (count > 0 && count < remaining && char.IsHighSurrogate(lines[index][offset + count - 1]))
                    count--;
                value.Value = lines[index].Substring(offset, count);
                offset += count;
            }
        }

        foreach (var paragraph in paragraphs.Skip(lines.Length))
            paragraph.Remove();
        return true;
    }

    private static bool CanRewriteText(XElement body) => body.Elements().All(element =>
        element.Name == A + "bodyPr" || element.Name == A + "lstStyle" || element.Name == A + "p" &&
        element.Elements().All(child => child.Name == A + "pPr" || child.Name == A + "endParaRPr" ||
            child.Name == A + "r" && child.Elements(A + "t").Count() == 1 && !child.Element(A + "t")!.HasElements &&
            child.Elements().All(property => property.Name == A + "rPr" || property.Name == A + "t")));

    private Slide GetSlide(uint id) => _slides.TryGetValue(id, out var slide)
        ? slide : throw new KeyNotFoundException($"The presentation has no slide {id}.");

    private XDocument Read(string part)
    {
        if (!_loaded.TryGetValue(part, out var document))
        {
            document = _zip.ReadXml(part, _budget, _maxXmlDepth);
            _loaded.Add(part, document);
        }

        return document;
    }

    private XElement Root(string part, XName name) => Read(part).Root is { } root && root.Name == name ? root
        : throw new InvalidDataException($"'{part}' has an unexpected XML root.");

    private void Change(string part) => _changed[part] = Read(part);

    private void AddPart(string part, XElement root)
    {
        var document = new XDocument(root);
        _loaded.Add(part, document);
        _changed.Add(part, document);
    }

    internal byte[] Save() => _zip.Rewrite(_changed, _removed, Limits, _budget);

    internal OfficePackageUpdate SaveForSession() => _zip.RewriteForSession(_changed, _removed, Limits, _budget);

    internal MemoryStream SaveForEditor() => _zip.RewriteForEditor(_changed, _removed, Limits, _budget);

    private static string RelationshipsPath(string source)
    {
        var separator = source.LastIndexOf('/');
        return source[..(separator + 1)] + "_rels/" + source[(separator + 1)..] + ".rels";
    }

    private XElement[] Relationships(string part) => ReadRelationshipIndex(part).All;

    private RelationshipIndex ReadRelationshipIndex(string source)
    {
        var path = RelationshipsPath(source);
        if (_removed.Contains(path) || (!_loaded.ContainsKey(path) && !_zip.Contains(path)))
            return RelationshipIndex.Empty;
        var relationships = Root(path, Rel + "Relationships").Elements(Rel + "Relationship").ToArray();
        var byId = new Dictionary<string, XElement>(relationships.Length, StringComparer.Ordinal);
        var byType = new Dictionary<string, XElement?>(StringComparer.Ordinal);
        foreach (var relationship in relationships)
        {
            if (!byId.TryAdd(Required(relationship, "Id"), relationship))
                throw new InvalidDataException($"'{path}' contains duplicate relationship IDs.");
            // A null value marks a type that cannot be resolved to a single relationship.
            if ((string?)relationship.Attribute("Type") is { } type && !byType.TryAdd(type, relationship))
                byType[type] = null;
        }
        return new RelationshipIndex(relationships, byId, byType);
    }

    private string? FindRelatedPart(string source, string type)
    {
        if (!ReadRelationshipIndex(source).ByType.TryGetValue(R.NamespaceName + "/" + type, out var relationship))
            return null;
        return relationship is not null ? ExistingTarget(source, relationship)
            : throw new InvalidOperationException($"'{source}' has more than one '{type}' relationship.");
    }

    private string FindReferencedPart(string source, XElement reference, string type) =>
        FindReferencedPart(source, ReadRelationshipIndex(source), reference, type);

    private string FindReferencedPart(string source, RelationshipIndex index, XElement reference, string type)
    {
        var id = Required(reference, R + "id");
        if (index.ById.TryGetValue(id, out var relationship) && HasType(relationship, type))
            return ExistingTarget(source, relationship);
        throw new InvalidDataException($"The '{type}' relationship '{id}' is missing.");
    }

    private string ExistingTarget(string source, XElement relationship)
    {
        var target = ResolveTarget(source, relationship);
        if (!_removed.Contains(target))
        {
            if (_zip.FindPartPath(target) is { } original)
                return original;
            if (_changed.ContainsKey(target))
                return target;
        }
        throw new InvalidDataException($"The presentation is missing '{target}'.");
    }

    private static string ResolveTarget(string source, XElement relationship)
    {
        var target = Required(relationship, "Target");
        var origin = new Uri("https://package.invalid/" + source);
        if ((string?)relationship.Attribute("TargetMode") is not (null or "Internal") ||
            target.Length == 0 || target.Contains('\\') || target.StartsWith("//", StringComparison.Ordinal) ||
            Uri.TryCreate(target, UriKind.Absolute, out _) && !target.StartsWith('/') ||
            !Uri.TryCreate(origin, target, out var uri) || uri.Host != origin.Host ||
            uri.Scheme != origin.Scheme || uri.Query.Length > 0 || uri.Fragment.Length > 0)
            throw new InvalidDataException($"'{source}' has an invalid package relationship target.");
        return uri.AbsolutePath.TrimStart('/');
    }

    private static bool HasType(XElement relationship, string type) =>
        (string?)relationship.Attribute("Type") == R.NamespaceName + "/" + type;

    private static bool IsExternal(XElement relationship) => (string?)relationship.Attribute("TargetMode") == "External";

    private static string Required(XElement element, XName name) => (string?)element.Attribute(name)
        ?? throw new InvalidDataException($"The '{element.Name.LocalName}' element has no '{name.LocalName}' attribute.");

    private static uint ReadId(XElement element, XName name) =>
        uint.TryParse(Required(element, name), NumberStyles.None, CultureInfo.InvariantCulture, out var id)
        ? id : throw new InvalidDataException($"The '{element.Name.LocalName}' element has an invalid ID.");

    public void Dispose()
    {
        if (_ownsZip)
            _zip.Dispose();
    }
}
