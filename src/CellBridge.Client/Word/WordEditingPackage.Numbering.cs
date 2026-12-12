using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const string NumberingContentType =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";

        private readonly record struct ListFormat(string Kind, int? Start);

        private string? _numberingPath;
        private XDocument? _numbering;
        private XElement? _numberingCleanup;
        private readonly Dictionary<int, string> _listKinds = new();
        private readonly Dictionary<XElement, string?> _listEdits = new();
        private readonly HashSet<int> _numberingIds = new();
        private readonly HashSet<int> _abstractNumberingIds = new();
        private readonly Dictionary<string, int> _createdListDefinitions = new(StringComparer.Ordinal);
        private int _nextNumberingId = 1;
        private int _nextAbstractNumberingId;

        private void LoadNumbering(NumberingDefinitionsPart? part)
        {
            if (part is null)
                return;

            _numberingPath = PartPath(part);
            _numbering = ReadXml(_numberingPath, W("numbering"));
            var root = _numbering.Root!;
            _numberingCleanup = root.Element(W("numIdMacAtCleanup"));

            var formats = new Dictionary<int, ListFormat?>();
            foreach (var definition in root.Elements(W("abstractNum")))
            {
                if (ReadNumber((string?)definition.Attribute(W("abstractNumId"))) is not int id)
                    continue;
                formats[id] = _abstractNumberingIds.Add(id) ? ReadListFormat(definition) : null;
            }

            foreach (var instance in root.Elements(W("num")))
            {
                if (ReadNumber((string?)instance.Attribute(W("numId"))) is not int id || id == 0)
                    continue;
                if (!_numberingIds.Add(id))
                {
                    _listKinds.Remove(id);
                    continue;
                }

                var reference = instance.Element(W("abstractNumId"));
                if (ReadNumber(AttributeValue(reference)) is not int definitionId)
                    continue;
                _abstractNumberingIds.Add(definitionId);
                if (IsSimpleValue(reference) && formats.TryGetValue(definitionId, out var format) &&
                    format is { } listFormat && ReadListKind(instance, listFormat) is { } kind)
                    _listKinds.Add(id, kind);
            }
        }

        private ListFormat? ReadListFormat(XElement definition)
        {
            if (definition.Element(W("numStyleLink")) is not null ||
                definition.Element(W("styleLink")) is not null)
                return null;

            // Word uses multilevel definitions for ordinary lists. The browser only edits their first level.
            var levels = definition.Elements(W("lvl"))
                .Where(level => ReadNumber((string?)level.Attribute(W("ilvl"))) == 0).Take(2).ToArray();
            if (levels is not [var topLevel] || topLevel.Element(W("lvlPicBulletId")) is not null)
                return null;

            var text = topLevel.Element(W("lvlText"));
            if (text is null || (string?)text.Attribute(W("null")) is { } nullMarker && !IsOff(nullMarker))
                return null;

            var marker = AttributeValue(text);
            return AttributeValue(topLevel.Element(W("numFmt"))) switch
            {
                "bullet" when marker is { Length: 1 } && !char.IsWhiteSpace(marker[0]) => new ListFormat("bullet", null),
                "decimal" when marker is "%1." or "%1)" or "(%1)" or "%1" =>
                    new ListFormat("ordered", ReadNumber(AttributeValue(topLevel.Element(W("start"))))),
                _ => null
            };
        }

        private string? ReadListKind(XElement instance, ListFormat format)
        {
            var overrides = instance.Elements(W("lvlOverride")).Take(2).ToArray();
            var start = format.Start;
            if (overrides is [var levelOverride])
            {
                var startOverride = levelOverride.Element(W("startOverride"));
                if (ReadNumber((string?)levelOverride.Attribute(W("ilvl"))) != 0 ||
                    levelOverride.Elements().Count() != 1 || startOverride is null || !IsSimpleValue(startOverride))
                    return null;
                start = ReadNumber(AttributeValue(startOverride));
            }
            else if (overrides.Length != 0)
                return null;

            return format.Kind == "bullet" || start == 1 ? format.Kind : null;
        }

        private string? ReadList(XElement properties) => ReadNumberingId(properties) is int id &&
            _listKinds.TryGetValue(id, out var kind) ? kind : null;

        private bool IsNumberingDisabled(XElement? properties) => ReadNumberingId(properties) == 0;

        private int? ReadNumberingId(XElement? properties)
        {
            if (properties?.Element(W("numPr")) is not { } numbering || HasOtherNodes(numbering) ||
                numbering.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration))
                return null;

            var id = numbering.Element(W("numId"));
            var level = numbering.Element(W("ilvl"));
            if (id is null || !IsSimpleValue(id) || !IsSimpleValue(level) ||
                numbering.Elements().Count() != (level is null ? 1 : 2) ||
                level is not null && ReadNumber(AttributeValue(level)) != 0)
                return null;

            return ReadNumber(AttributeValue(id));
        }

        private bool HasInheritedNumbering(XElement? properties)
        {
            var id = AttributeValue(properties?.Element(W("pStyle"))) ?? _defaultStyleId;
            for (var depth = 0; id is not null && _stylesById.TryGetValue(id, out var style); depth++)
            {
                if (depth == 32)
                    return true;
                var inherited = style.Element(W("pPr"));
                if (inherited?.Element(W("numPr")) is not null)
                    return !IsNumberingDisabled(inherited);
                id = AttributeValue(style.Element(W("basedOn")));
            }

            var defaults = _styles?.Root?.Element(W("docDefaults"))?.Element(W("pPrDefault"))?.Element(W("pPr"));
            return defaults?.Element(W("numPr")) is not null && !IsNumberingDisabled(defaults);
        }

        private static int? ReadNumber(string? value) =>
            int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) && number >= 0
                ? number : null;

        private void WriteList(XElement paragraph, string? list) => _listEdits.Add(paragraph, list);

        private void SaveNumbering()
        {
            if (_listEdits.Count == 0)
                return;

            // Apply after the paragraph order is final, so insertions can join an adjacent list.
            var blocks = _body.Elements().ToArray();
            (string? Kind, int Id) previous = default;
            for (var index = 0; index < blocks.Length;)
            {
                var block = blocks[index];
                if (!_listEdits.TryGetValue(block, out var kind))
                {
                    previous = ExistingList(block);
                    index++;
                    continue;
                }
                if (kind is null)
                {
                    SetList(block, null);
                    previous = default;
                    index++;
                    continue;
                }

                var end = index + 1;
                while (end < blocks.Length && _listEdits.TryGetValue(blocks[end], out var nextKind) && nextKind == kind)
                    end++;

                var following = end < blocks.Length && !_listEdits.ContainsKey(blocks[end]) ? ExistingList(blocks[end]) : default;
                var id = previous.Kind == kind ? previous.Id : following.Kind == kind ? following.Id : CreateListInstance(kind);
                for (; index < end; index++)
                    SetList(blocks[index], id);
                previous = (kind, id);
            }
        }

        private (string? Kind, int Id) ExistingList(XElement block) => block.Name == W("p") &&
            ReadNumberingId(block.Element(W("pPr"))) is int id && _listKinds.TryGetValue(id, out var kind)
                ? (kind, id) : default;

        private void SetList(XElement paragraph, int? id)
        {
            var properties = paragraph.Element(W("pPr"));
            var oldNumbering = properties?.Element(W("numPr"));
            if (id is null && HasInheritedNumbering(properties))
                id = 0;
            if (id is null)
            {
                oldNumbering?.Remove();
                return;
            }

            properties ??= AddParagraphProperties(paragraph);
            var numbering = new XElement(W("numPr"), id == 0 ? null : ValueElement("ilvl", "0"),
                ValueElement("numId", id.Value.ToString(CultureInfo.InvariantCulture)));
            if (oldNumbering is not null)
                oldNumbering.ReplaceWith(numbering);
            else if (properties.Elements().FirstOrDefault(property => property.Name.Namespace != _word ||
                property.Name.LocalName is not ("pStyle" or "keepNext" or "keepLines" or "pageBreakBefore" or "framePr" or "widowControl"))
                is { } following)
                following.AddBeforeSelf(numbering);
            else
                properties.Add(numbering);
        }

        private int CreateListInstance(string kind)
        {
            if (_createdListDefinitions.Count == 0)
            {
                // Leave unresolved numbering references unresolved in paragraphs and styles we did not edit.
                ReserveNumberingReferences(_document.Root!);
                if (_styles?.Root is { } styles)
                    ReserveNumberingReferences(styles);
            }
            if (_numbering is null)
                CreateNumberingPart();

            var root = _numbering!.Root!;
            if (!_createdListDefinitions.TryGetValue(kind, out var definition))
            {
                definition = TakeId(_abstractNumberingIds, ref _nextAbstractNumberingId);
                _createdListDefinitions.Add(kind, definition);
                var abstractNumbering = CreateListDefinition(kind, definition);
                if ((root.Element(W("num")) ?? _numberingCleanup) is { } following)
                    following.AddBeforeSelf(abstractNumbering);
                else
                    root.Add(abstractNumbering);
            }

            var id = TakeId(_numberingIds, ref _nextNumberingId);
            var instance = new XElement(W("num"), new XAttribute(W("numId"), id),
                ValueElement("abstractNumId", definition.ToString(CultureInfo.InvariantCulture)),
                kind == "ordered" ? new XElement(W("lvlOverride"), new XAttribute(W("ilvl"), 0),
                    ValueElement("startOverride", "1")) : null);
            if (_numberingCleanup is not null)
                _numberingCleanup.AddBeforeSelf(instance);
            else
                root.Add(instance);
            _changes[_numberingPath!] = _numbering;
            return id;
        }

        private void ReserveNumberingReferences(XElement root)
        {
            foreach (var reference in root.Descendants(W("numId")))
                if (ReadNumber(AttributeValue(reference)) is int id)
                    _numberingIds.Add(id);
        }

        private static int TakeId(HashSet<int> used, ref int next)
        {
            while (!used.Add(next))
                next++;
            return next++;
        }

        private XElement CreateListDefinition(string kind, int id)
        {
            var bullet = kind == "bullet";
            var strict = _word.NamespaceName == Strict;
            return new XElement(W("abstractNum"), new XAttribute(W("abstractNumId"), id),
                ValueElement("multiLevelType", "singleLevel"),
                new XElement(W("lvl"), new XAttribute(W("ilvl"), 0),
                    ValueElement("start", "1"), ValueElement("numFmt", bullet ? "bullet" : "decimal"),
                    ValueElement("lvlText", bullet ? "\u2022" : "%1."),
                    new XElement(W("pPr"),
                        new XElement(W("tabs"), new XElement(W("tab"), new XAttribute(W("val"), "num"),
                            new XAttribute(W("pos"), 720))),
                        new XElement(W("ind"), new XAttribute(W(strict ? "start" : "left"), 720),
                            new XAttribute(W("hanging"), 360)))));
        }

        private void CreateNumberingPart()
        {
            var slash = _documentPath.LastIndexOf('/');
            var directory = _documentPath[..(slash + 1)];
            var relationshipsPath = directory + "_rels/" + _documentPath[(slash + 1)..] + ".rels";
            // Style creation can already have staged edits to the same relationships part.
            if (!_changes.TryGetValue(relationshipsPath, out var relationships))
                relationships = _zip.Contains(relationshipsPath)
                    ? PackageOperation(() => ReadXml(relationshipsPath, Relationships + "Relationships"), _packageError)
                    : new XDocument(new XElement(Relationships + "Relationships"));

            var types = _types.Root!;
            var names = types.Elements(ContentTypes + "Override").Select(type => (string?)type.Attribute("PartName"))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var target = "numbering.xml";
            for (var suffix = 1; _zip.Contains(directory + target) || names.Contains("/" + directory + target); suffix++)
                target = "numbering" + suffix.ToString(CultureInfo.InvariantCulture) + ".xml";
            _numberingPath = directory + target;

            var root = relationships.Root!;
            var ids = root.Elements(Relationships + "Relationship").Select(item => (string?)item.Attribute("Id"))
                .ToHashSet(StringComparer.Ordinal);
            var relationshipId = "rIdBrowserNumbering";
            for (var suffix = 1; ids.Contains(relationshipId); suffix++)
                relationshipId = "rIdBrowserNumbering" + suffix.ToString(CultureInfo.InvariantCulture);
            var typeName = _word.NamespaceName == Strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships/numbering"
                : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
            root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", relationshipId),
                new XAttribute("Type", typeName), new XAttribute("Target", target)));
            types.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + _numberingPath),
                new XAttribute("ContentType", NumberingContentType)));
            _changes[relationshipsPath] = relationships;
            _changes[ContentTypesPath] = _types;
            _numbering = new XDocument(new XElement(W("numbering"), new XAttribute(XNamespace.Xmlns + "w", _word.NamespaceName)));
        }
    }
}
