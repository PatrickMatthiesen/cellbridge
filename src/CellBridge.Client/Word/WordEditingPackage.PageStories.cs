using System.Globalization;
using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    internal static bool IsValidPageStoryText(string? text) => text is null ||
        text.Length <= WordPageSetup.MaxStoryTextLength && IsXmlText(text) &&
        !text.Any(character => char.IsControl(character) || character is '\u2028' or '\u2029');

    private sealed partial class Document
    {
        private sealed record PageStory(string? Path = null, XElement? Paragraph = null, XElement? Run = null,
            XElement? TextNode = null, XElement[]? NumberRuns = null, XElement[]? TotalRuns = null, bool IsShared = false)
        {
            internal bool IsMissing => Path is null;
            internal string Text => TextNode?.Value ?? "";
            internal string Numbering => TotalRuns is not null ? "pageOfTotal" : NumberRuns is not null ? "page" : "none";
        }

        private sealed record PageStoryEdit(string Kind, string ReferenceType, PageStory Story, string Text, string Numbering);

        private Lazy<Dictionary<Uri, int>>? _pageStoryIncomingRelationships;

        private Dictionary<Uri, int> PageStoryIncomingRelationships =>
            (_pageStoryIncomingRelationships ??= new(IndexPageStoryIncomingRelationships)).Value;

        private bool SupportsPageStories() => !_evenAndOddHeaders && (_section is null ||
            !HasOtherNodes(_section) &&
            _section.Elements().Where(IsPageStoryReference)
                .All(element => (string?)element.Attribute(W("type")) is "default" or "first"));

        private bool IsInactivePageStoryToggle(XElement element) =>
            !element.Nodes().Any() && IsToggleProperty(element) && IsOff(AttributeValue(element));

        private bool IsPageStoryReference(XElement element) =>
            element.Name == W("headerReference") || element.Name == W("footerReference");

        private PageStoryEdit? PlanPageStoryEdit(string kind, string? text, string? numbering = null,
            string referenceType = "default", string? defaultText = null)
        {
            if (text is null && numbering is null)
                return null;
            var story = ReadEditablePageStory(kind, referenceType) ?? throw new InvalidDataException(
                $"Open this document in Word to change its {kind}.");
            if (numbering is not null && !UsesDefaultPageNumbers())
                throw new InvalidDataException("Open this document in Word to change its footer page numbers.");
            if (referenceType == "first" && story.IsShared)
            {
                if (text != (defaultText ?? story.Text))
                    throw new InvalidDataException($"The first page shares its {kind} with the other pages. Edit their shared text.");
                return null;
            }
            text ??= story.Text;
            numbering ??= story.Numbering;
            return text == story.Text && numbering == story.Numbering ? null : new(kind, referenceType, story, text, numbering);
        }

        private PageStory? ReadEditablePageStory(string kind, string referenceType,
            Func<string, XElement?>? readRoot = null)
        {
            if (!SupportsPageStories())
                return null;

            try
            {
                var name = W(kind + "Reference");
                var references = _section?.Elements(name).Take(3).ToArray() ?? [];
                var relationshipId = DocumentRelationshipNamespace + "id";
                if (references.Length > 2 || references.Select(element => (string?)element.Attribute(W("type")))
                        .Distinct(StringComparer.Ordinal).Count() != references.Length ||
                    references.Any(reference => reference.Nodes().Any() ||
                        reference.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                            attribute.Name != W("type") && attribute.Name != relationshipId) ||
                        (string?)reference.Attribute(relationshipId) is not { Length: > 0 }))
                    return null;
                var reference = references.FirstOrDefault(element => (string?)element.Attribute(W("type")) == referenceType);
                if (reference is null)
                {
                    if (!CanEditPageStoryParagraph(new XElement(W("p")), null))
                        return null;
                    // Creation must also avoid targets reserved by existing package relationships.
                    _ = PageStoryIncomingRelationships;
                    return new();
                }

                var id = reference.Attribute(relationshipId)!.Value;
                // The default and first page can intentionally use one relationship in this section.
                var expectedUses = references.Count(element => (string?)element.Attribute(relationshipId) == id);
                if (_document.Descendants().Attributes().Count(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Value.AsSpan().Trim().SequenceEqual(id)) != expectedUses)
                    return null;

                var relationships = MainRelationships.Root!.Elements(Relationships + "Relationship")
                    .Where(relationship => (string?)relationship.Attribute("Id") == id).Take(2).ToArray();
                if (relationships is not [var link] ||
                    (string?)link.Attribute("Type") != DocumentRelationshipNamespace.NamespaceName + "/" + kind ||
                    ResolvePictureRelationship(new Uri("/" + _documentPath, UriKind.Relative), link) is not { } target ||
                    _zip.FindPartPath(target.OriginalString[1..]) is not { } path ||
                    !HasPageStoryContentType(path, kind) ||
                    _zip.Contains(PackUriHelper.GetRelationshipPartUri(target).OriginalString[1..]) ||
                    PageStoryIncomingRelationships.GetValueOrDefault(PackUriHelper.GetNormalizedPartUri(target)) != 1)
                    return null;

                var root = readRoot is null ? ReadXml(path, PageStoryRootName(kind)).Root! : readRoot(path);
                if (root is null || HasOtherNodes(root) || root.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != MarkupCompatibility + "Ignorable") ||
                    root.Elements().Take(2).ToArray() is not [var paragraph])
                    return null;

                var properties = paragraph.Element(W("pPr"));
                if (!CanEditPageStoryParagraph(paragraph, properties))
                    return null;
                if (properties is not null && paragraph.Elements().First() != properties)
                    return null;

                const int maxRuns = 36;
                var runs = paragraph.Elements().Where(child => child != properties).Take(maxRuns + 1).ToArray();
                if (runs.Length == 0)
                    return new(path, paragraph, IsShared: expectedUses == 2);
                if (runs.Length > maxRuns)
                    return null;
                var contents = new XElement?[runs.Length];
                for (var index = 0; index < runs.Length; index++)
                {
                    if (!TryReadPageStoryRun(runs[index], out contents[index]))
                        return null;
                }

                var label = contents[0];
                if (label is not null && !IsPageStoryTextNode(label))
                    return null;
                var story = new PageStory(path, paragraph, runs[0], label, IsShared: expectedUses == 2);
                if (runs.Length == 1)
                    return story;
                return kind == "footer" && UsesDefaultPageNumbers() ?
                    ReadNumberedFooter(story, runs, contents) : null;
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException or ArgumentException or
                FormatException or InvalidOperationException)
            {
                // Optional or malformed stories keep their existing display behavior.
                return null;
            }
        }

        private bool TryReadPageStoryRun(XElement run, out XElement? content)
        {
            content = null;
            if (run.Name != W("r") || HasOtherNodes(run) || run.Attributes().Any(attribute =>
                    !attribute.IsNamespaceDeclaration &&
                    (attribute.Name.Namespace != _word || attribute.Name.LocalName is not ("rsidR" or "rsidRPr"))))
                return false;
            var children = run.Elements().Take(3).ToArray();
            if (children.Length > 0 && children[0].Name == W("rPr"))
            {
                if (!CanEditPageStoryRunProperties(run))
                    return false;
                children = children[1..];
            }
            if (children.Length > 1 || children is [var child] && child.Name == W("rPr"))
                return false;
            content = children.FirstOrDefault();
            return true;
        }

        private bool IsPageStoryTextNode(XElement text) => text.Name == W("t") &&
            text.Nodes().All(node => node.NodeType == XmlNodeType.Text) &&
            text.Attributes().All(attribute => attribute.Name == XNamespace.Xml + "space" &&
                attribute.Value is "preserve" or "default") && IsValidPageStoryText(text.Value);

        private bool CanEditPageStoryParagraph(XElement paragraph, XElement? properties) =>
            paragraph.Name == W("p") && paragraph.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
                attribute.Name.Namespace == _word && attribute.Name.LocalName is "rsidR" or "rsidRDefault" or "rsidRPr" or "rsidP" ||
                attribute.Name.Namespace == CommentParagraphs && attribute.Name.LocalName is "paraId" or "textId") &&
            HasPlainParagraphProperties(paragraph, properties) && !HasInheritedNumbering(properties) &&
            (properties is null || !HasOtherNodes(properties) && properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
                properties.Elements().All(property => property.Name.LocalName switch
                {
                    "rPr" => CanEditPageStoryRunProperties(properties),
                    "tabs" => IsPageStoryTabs(property),
                    "numPr" or "pageBreakBefore" => false,
                    _ => !property.HasElements && !HasOtherNodes(property) &&
                        property.Attributes().All(attribute => attribute.Name.Namespace == _word)
                }));

        private bool IsPageStoryTabs(XElement tabs) => !tabs.HasAttributes && !HasOtherNodes(tabs) &&
            tabs.Elements().All(tab => tab.Name == W("tab") && !tab.Nodes().Any() &&
                tab.Attribute(W("val")) is not null && tab.Attribute(W("pos")) is not null &&
                tab.Attributes().All(attribute => attribute.Name.Namespace == _word &&
                    attribute.Name.LocalName is "val" or "pos" or "leader"));

        private bool CanEditPageStoryRunProperties(XElement parent) =>
            parent.Element(W("rPr")) is { } properties && !HasOtherNodes(properties) &&
            properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            properties.Elements().GroupBy(property => property.Name).All(group => group.Count() == 1) &&
            properties.Elements().All(IsSupportedRunProperty) && PropertiesAllowDisplay(parent, "rPr", "rStyle", null, "character");

        private XName PageStoryRootName(string kind) => W(kind == "header" ? "hdr" : "ftr");

        private static string PageStoryContentType(string kind) =>
            "application/vnd.openxmlformats-officedocument.wordprocessingml." + kind + "+xml";

        private bool HasPageStoryContentType(string path, string kind)
        {
            var types = _types.Root!;
            var partName = "/" + path;
            var overrides = types.Elements(ContentTypes + "Override").Where(element =>
                string.Equals((string?)element.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
            var extension = Path.GetExtension(path).TrimStart('.');
            var matches = overrides.Length == 0 ? types.Elements(ContentTypes + "Default").Where(element =>
                string.Equals((string?)element.Attribute("Extension"), extension, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray() : overrides;
            return matches is [var match] && (string?)match.Attribute("ContentType") == PageStoryContentType(kind);
        }

        private Dictionary<Uri, int> IndexPageStoryIncomingRelationships()
        {
            var incoming = new Dictionary<Uri, int>();
            foreach (var path in _zip.PartPaths)
            {
                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                    continue;
                var uri = new Uri("/" + path, UriKind.Relative);
                if (!PackUriHelper.IsRelationshipPartUri(uri))
                    continue;
                var source = PackUriHelper.GetSourcePartUriFromRelationshipPartUri(uri);
                var relationships = string.Equals(path, RootRelationshipsPath, StringComparison.OrdinalIgnoreCase)
                    ? _rootRelationships
                    : string.Equals(path, MainRelationshipsPath, StringComparison.OrdinalIgnoreCase)
                        ? MainRelationships
                        : ReadXml(path, Relationships + "Relationships");
                foreach (var relationship in relationships.Root!.Elements())
                {
                    if (relationship.Name != Relationships + "Relationship")
                        throw new InvalidDataException();
                    if (ResolvePictureRelationship(source, relationship) is not { } target)
                        continue;
                    var normalized = PackUriHelper.GetNormalizedPartUri(target);
                    if (!incoming.TryAdd(normalized, 1))
                        incoming[normalized]++;
                    else
                        _budget.Charge(128L + normalized.OriginalString.Length * 2L);
                }
            }
            return incoming;
        }

        private void SetPageStory(XElement section, PageStoryEdit edit, WordPageSetup setup)
        {
            var story = edit.Story.IsMissing ? AddPageStory(section, edit.Kind, edit.ReferenceType) : edit.Story;
            var paragraph = story.Paragraph!;
            var run = story.Run;
            if (run is null)
                paragraph.Add(run = new XElement(W("r")));
            if (story.TextNode is { } text)
            {
                if (story.Text != edit.Text)
                {
                    text.Value = edit.Text;
                    if (edit.Text.StartsWith(' ') || edit.Text.EndsWith(' '))
                        text.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                }
            }
            else
                run.Add(TextElement(edit.Text));
            if (story.Numbering != edit.Numbering)
                SetFooterPageNumbering(story, paragraph, run, edit.Numbering, setup);
            _changes[story.Path!] = paragraph.Document!;
        }

        private PageStory AddPageStory(XElement section, string kind, string referenceType)
        {
            var relationships = MainRelationships.Root!;
            var relationshipNamespace = DocumentRelationshipNamespace;
            var ids = relationships.Elements(Relationships + "Relationship").Select(element => (string?)element.Attribute("Id"))
                .ToHashSet(StringComparer.Ordinal);
            var prefix = kind == "header" ? "rIdBrowserHeader" : "rIdBrowserFooter";
            foreach (var attribute in _document.Descendants().Attributes())
                if (!attribute.IsNamespaceDeclaration && attribute.Value.Trim().StartsWith(prefix, StringComparison.Ordinal))
                    ids.Add(attribute.Value.Trim());
            var id = prefix;
            for (var suffix = 1; ids.Contains(id); suffix++)
                id = prefix + suffix.ToString(CultureInfo.InvariantCulture);

            var types = _types.Root!;
            var overrides = types.Elements(ContentTypes + "Override").Select(element => (string?)element.Attribute("PartName"))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var directory = _documentPath[..(_documentPath.LastIndexOf('/') + 1)];
            var target = "browser-" + kind + ".xml";
            for (var suffix = 1; IsOccupied(directory + target); suffix++)
                target = "browser-" + kind + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
            var path = directory + target;

            relationships.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", relationshipNamespace.NamespaceName + "/" + kind), new XAttribute("Target", target)));
            types.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + path),
                new XAttribute("ContentType", PageStoryContentType(kind))));
            InsertPageProperty(section, new XElement(W(kind + "Reference"), new XAttribute(W("type"), referenceType),
                new XAttribute(relationshipNamespace + "id", id)));
            _changes[MainRelationshipsPath] = MainRelationships;
            _changes[ContentTypesPath] = _types;
            var paragraph = new XElement(W("p"));
            _ = new XDocument(new XElement(PageStoryRootName(kind),
                new XAttribute(XNamespace.Xmlns + "w", _word.NamespaceName), paragraph));
            return new(path, paragraph);

            bool IsOccupied(string candidate)
            {
                var uri = new Uri("/" + candidate, UriKind.Relative);
                return _zip.Contains(candidate) || overrides.Contains("/" + candidate) ||
                    _zip.Contains(PackUriHelper.GetRelationshipPartUri(uri).OriginalString[1..]) ||
                    PageStoryIncomingRelationships.ContainsKey(PackUriHelper.GetNormalizedPartUri(uri));
            }
        }
    }
}
