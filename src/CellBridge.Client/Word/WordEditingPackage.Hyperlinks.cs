using System.Globalization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private const int MaxHyperlinkLength = 4096;

    private static bool IsExternalHyperlink(string target)
    {
        if (target.Length > MaxHyperlinkLength ||
            !(target.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
              target.StartsWith("http://", StringComparison.OrdinalIgnoreCase)) ||
            target.Contains('\\') || target.Any(character => char.IsWhiteSpace(character) || char.IsControl(character)) ||
            !IsXmlText(target) || !Uri.TryCreate(target, UriKind.Absolute, out var uri) || uri.Host.Length == 0 ||
            !uri.IsWellFormedOriginalString())
            return false;

        var authority = target.AsSpan(target.IndexOf(':') + 3);
        var end = authority.IndexOfAny('/', '?', '#');
        return !(end < 0 ? authority : authority[..end]).Contains('@');
    }

    private sealed partial class Document
    {
        private XDocument? _mainRelationships;
        private Dictionary<string, string>? _hyperlinkTargets;
        private Dictionary<string, string>? _hyperlinkIdsByTarget;
        private HashSet<string>? _reservedHyperlinkIds;
        private int _nextHyperlinkId = 1;

        private string MainRelationshipsPath
        {
            get
            {
                var slash = _documentPath.LastIndexOf('/');
                return _documentPath[..(slash + 1)] + "_rels/" + _documentPath[(slash + 1)..] + ".rels";
            }
        }

        private XDocument MainRelationships => _mainRelationships ??= _zip.Contains(MainRelationshipsPath)
            ? PackageOperation(() => ReadXml(MainRelationshipsPath, Relationships + "Relationships"), _packageError)
            : new XDocument(new XElement(Relationships + "Relationships"));

        private XNamespace DocumentRelationshipNamespace =>
            _word.NamespaceName == Strict ? StrictOfficeRelationships : OfficeRelationships;

        private XName HyperlinkRelationshipId => DocumentRelationshipNamespace + "id";

        private string HyperlinkRelationshipType => DocumentRelationshipNamespace.NamespaceName + "/hyperlink";

        private bool IsEditableExternalHyperlink(XElement element) =>
            !HasOtherNodes(element) && element.HasElements && element.Elements().All(child => child.Name == W("r")) &&
            element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == HyperlinkRelationshipId ||
                attribute.Name == W("history") && (IsOn(attribute.Value) || IsOff(attribute.Value)) ||
                attribute.Name == W("tooltip") && attribute.Value.Length <= 1024 ||
                attribute.Name == W("tgtFrame") && attribute.Value.Length <= 255) &&
            ReadExternalHyperlink(element) is not null;

        private string? ReadExternalHyperlink(XElement element)
        {
            if ((string?)element.Attribute(HyperlinkRelationshipId) is not { } id)
                return null;
            IndexExternalHyperlinks();
            return _hyperlinkTargets!.GetValueOrDefault(id);
        }

        private void IndexExternalHyperlinks()
        {
            if (_hyperlinkTargets is not null)
                return;
            var targets = _hyperlinkTargets = new(StringComparer.Ordinal);
            var seenIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (var relationship in MainRelationships.Root!.Elements(Relationships + "Relationship"))
            {
                if ((string?)relationship.Attribute("Id") is not { Length: > 0 } id)
                    continue;
                if (!seenIds.Add(id))
                    targets.Remove(id);
                else if ((string?)relationship.Attribute("Type") == HyperlinkRelationshipType &&
                    (string?)relationship.Attribute("TargetMode") == "External" &&
                    (string?)relationship.Attribute("Target") is { } target && IsExternalHyperlink(target))
                    targets.Add(id, target);
            }
        }

        private XElement CreateExternalHyperlink(string target, XElement? source, string? originalId)
        {
            var hyperlink = new XElement(W("hyperlink"), source?.Attributes());
            hyperlink.SetAttributeValue(HyperlinkRelationshipId, originalId ?? GetOrAddHyperlinkId(target));
            return hyperlink;
        }

        private string GetOrAddHyperlinkId(string target)
        {
            IndexExternalHyperlinks();
            if (_hyperlinkIdsByTarget is null)
            {
                _hyperlinkIdsByTarget = new(StringComparer.Ordinal);
                foreach (var entry in _hyperlinkTargets!)
                    _hyperlinkIdsByTarget.TryAdd(entry.Value, entry.Key);
            }
            if (_hyperlinkIdsByTarget.TryGetValue(target, out var id))
                return id;

            const string prefix = "rIdBrowserHyperlink";
            var relationships = MainRelationships.Root!;
            if (_reservedHyperlinkIds is null)
            {
                _reservedHyperlinkIds = relationships.Elements().Select(item => (string?)item.Attribute("Id"))
                    .OfType<string>().ToHashSet(StringComparer.Ordinal);
                // Keep unresolved references in unsupported document markup unresolved.
                foreach (var attribute in _document.Descendants().Attributes())
                    if (!attribute.IsNamespaceDeclaration && attribute.Value.Trim().StartsWith(prefix, StringComparison.Ordinal))
                        _reservedHyperlinkIds.Add(attribute.Value.Trim());
            }
            do
                id = prefix + (_nextHyperlinkId++).ToString(CultureInfo.InvariantCulture);
            while (!_reservedHyperlinkIds.Add(id));

            relationships.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", HyperlinkRelationshipType), new XAttribute("Target", target),
                new XAttribute("TargetMode", "External")));
            _changes[MainRelationshipsPath] = MainRelationships;
            _hyperlinkIdsByTarget.Add(target, id);
            return id;
        }

        private IEnumerable<XElement> ParagraphInlineElements(XElement paragraph)
        {
            foreach (var child in paragraph.Elements())
            {
                if (child.Name == W("hyperlink"))
                {
                    foreach (var run in child.Elements())
                        yield return run;
                }
                else if (child.Name != W("pPr"))
                    yield return child;
            }
        }
    }
}
