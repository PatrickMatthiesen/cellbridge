using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private const int MaxHyperlinkUrlLength = 4096;

    // Keep the raw web address checks in sync with BrowserWorkbook.IsSafeExternalTarget.
    private static bool IsSafeObjectHyperlinkTarget(string? url)
    {
        if (url is not { Length: > 0 and <= MaxHyperlinkUrlLength } ||
            !(url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || url.StartsWith("http://", StringComparison.OrdinalIgnoreCase)) ||
            url.Contains('\\') || url.Any(character => char.IsWhiteSpace(character) || char.IsControl(character)) ||
            !Uri.TryCreate(url, UriKind.Absolute, out var uri) || uri.Host.Length == 0 || uri.UserInfo.Length != 0 ||
            !uri.IsWellFormedOriginalString())
            return false;

        var authority = url.AsSpan(url.IndexOf(':') + 3);
        var end = authority.IndexOfAny('/', '?', '#');
        if (end >= 0)
            authority = authority[..end];
        if (authority.IsEmpty || authority.Contains('@'))
            return false;

        try
        {
            XmlConvert.VerifyXmlChars(url);
            return true;
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private sealed partial class Deck
    {
        private sealed record ObjectHyperlink(XElement Identity, XElement? Click, XElement? Relationship, string? Target);
        private readonly Dictionary<Slide, Dictionary<string, XElement>?> _objectHyperlinkRelationships = [];

        private void EditObjectHyperlink(Slide slide, BrowserSlideEdit edit)
        {
            var removing = edit.Kind == "removeHyperlink";
            if (edit is not { Shape: > 0 and { } shapeId, X: null, Y: null, Width: null, Height: null, Type: null,
                    Data: null, Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null,
                    ExtraProperties: null or { Count: 0 } } || removing && edit.Text is not null)
                throw new InvalidDataException("Send a slide and shape, with a web address when setting a hyperlink.");
            if (!removing && !IsSafeObjectHyperlinkTarget(edit.Text))
                throw new InvalidDataException($"Enter an absolute HTTP or HTTPS address up to {MaxHyperlinkUrlLength} characters.");

            const string error = "Choose an unlocked top-level text box, simple shape, or embedded picture that supports web hyperlinks.";
            var shape = FindUnlockedTopLevelObject(slide, shapeId);
            if (shape is null || shape.Name != P + "sp" && shape.Name != P + "pic")
                throw new InvalidDataException(error);

            var formatting = ShapeLayout(slide, shape, grouped: false);
            _remainingArtwork = MaxArtwork;
            var incomplete = false;
            if (formatting.Bounds is null || ReadDrawing(slide, shape, formatting, project: true, grouped: false,
                    includeTextInsets: false, out _, ref incomplete)?.CanRotate != true ||
                ReadObjectHyperlink(slide, shape) is not { } link || removing && link.Click is null)
                throw new InvalidDataException(error);

            if (!removing && link.Target == edit.Text)
                return;

            var path = RelationshipsPath(slide.Path);
            var slideRoot = slide.Tree.Document!.Root!;
            if (removing)
                link.Click!.Remove();
            else
            {
                var relationships = ReadObjectHyperlinkRelationships(slide)!;
                var id = NewObjectHyperlinkId(slideRoot, relationships.Keys);
                RelationshipRoot(path, create: true)!.Add(new XElement(Relationships + "Relationship",
                    new XAttribute("Id", id), new XAttribute("Type", R.NamespaceName + "/hyperlink"),
                    new XAttribute("Target", edit.Text!), new XAttribute("TargetMode", "External")));
                if (link.Click is { } click)
                    click.SetAttributeValue(R + "id", id);
                else
                    InsertBeforeOrAppend(link.Identity, new XElement(A + "hlinkClick", new XAttribute(R + "id", id)),
                        link.Identity.Element(A + "extLst"));
                MarkChanged(path);
            }

            // Other slide markup can share this relationship, including text runs and imported extensions.
            if (link.Relationship is { } previous && (string?)previous.Attribute("Id") is { } previousId &&
                !slideRoot.DescendantsAndSelf().Attributes().Any(attribute =>
                    !attribute.IsNamespaceDeclaration && attribute.Value.Trim() == previousId))
            {
                previous.Remove();
                MarkChanged(path);
            }

            _objectHyperlinkRelationships.Remove(slide);
            MarkChanged(slide.Path);
        }

        private ObjectHyperlink? ReadObjectHyperlink(Slide slide, XElement shape)
        {
            var identity = ShapeProperties(shape)!;
            var click = OnlyElement(identity, A + "hlinkClick");
            var extensions = OnlyElement(identity, A + "extLst");
            if (identity.Elements().Any(element => element != click && element != extensions) ||
                click?.ElementsBeforeSelf().Any() == true ||
                shape.Descendants().Any(element => element != click && element.Name.Namespace == A &&
                    element.Name.LocalName is "hlinkClick" or "hlinkHover" or "hlinkMouseOver") ||
                ReadObjectHyperlinkRelationships(slide) is not { } relationships)
                return null;
            if (click is null)
                return new(identity, null, null, null);

            if (!HasPlainHyperlinkMarkup(click, R + "id") ||
                (string?)click.Attribute(R + "id") is not { Length: > 0 } id ||
                !relationships.TryGetValue(id, out var relationship) ||
                !HasPlainHyperlinkMarkup(relationship, "Id", "Type", "Target", "TargetMode") ||
                (string?)relationship.Attribute("Type") != R.NamespaceName + "/hyperlink" ||
                (string?)relationship.Attribute("TargetMode") != "External")
                return null;
            var target = (string?)relationship.Attribute("Target");
            return IsSafeObjectHyperlinkTarget(target) ? new(identity, click, relationship, target) : null;
        }

        private static bool HasPlainHyperlinkMarkup(XElement element, params XName[] attributes) =>
            element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attributes.Contains(attribute.Name)) &&
            element.Nodes().All(node => node is XText whitespace && string.IsNullOrWhiteSpace(whitespace.Value));

        private Dictionary<string, XElement>? ReadObjectHyperlinkRelationships(Slide slide)
        {
            if (_objectHyperlinkRelationships.TryGetValue(slide, out var cached))
                return cached;
            if (HasProtection(slide.Tree.Document!.Root!))
            {
                _objectHyperlinkRelationships.Add(slide, null);
                return null;
            }

            var relationships = new Dictionary<string, XElement>(StringComparer.Ordinal);
            var root = RelationshipRoot(RelationshipsPath(slide.Path));
            foreach (var relationship in root?.Elements() ?? [])
            {
                if (relationship.Name != Relationships + "Relationship" ||
                    (string?)relationship.Attribute("Id") is not { Length: > 0 } id || !relationships.TryAdd(id, relationship))
                {
                    _objectHyperlinkRelationships.Add(slide, null);
                    return null;
                }
                _budget.Charge(64);
            }
            _objectHyperlinkRelationships.Add(slide, relationships);
            return relationships;
        }

        private static string NewObjectHyperlinkId(XElement slide, IEnumerable<string> relationshipIds)
        {
            const string prefix = "rIdBrowserHyperlink";
            var reserved = relationshipIds.ToHashSet(StringComparer.Ordinal);
            // Preserve dangling references to IDs that imported markup already uses.
            foreach (var attribute in slide.DescendantsAndSelf().Attributes())
                if (!attribute.IsNamespaceDeclaration && attribute.Value.AsSpan().Trim().StartsWith(prefix, StringComparison.Ordinal))
                    reserved.Add(attribute.Value.Trim());

            for (var index = 1; ; index++)
            {
                var id = FormattableString.Invariant($"{prefix}{index}");
                if (!reserved.Contains(id))
                    return id;
            }
        }
    }
}
