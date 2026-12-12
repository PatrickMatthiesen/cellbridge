using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const int MaxComments = 10_000;
        private const int MaxCommentLength = 16_384;
        private const string CommentContentTypePrefix = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
        private static readonly XNamespace CommentParagraphs = "http://schemas.microsoft.com/office/word/2010/wordml";
        private static readonly XNamespace CommentThreads = "http://schemas.microsoft.com/office/word/2012/wordml";
        private static readonly XNamespace CommentIds = "http://schemas.microsoft.com/office/word/2016/wordml/cid";
        private static readonly XNamespace CommentExtensions = "http://schemas.microsoft.com/office/word/2018/wordml/cex";
        private const string CommentThreadsRelationship = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";

        private CommentPart? _comments;
        private CommentPart? _commentThreads;
        private CommentPart? _commentIds;
        private CommentPart? _commentExtensions;

        private sealed record CommentPart(string Path, XDocument Xml)
        {
            public XElement Root => Xml.Root!;
        }

        private sealed record CommentEntry(int Id, XElement Xml, XElement? LastParagraph, string? ParagraphId, XElement? Thread,
            XElement? DurableId, XElement? Extension)
        {
            public string? ParentKey => (string?)Thread?.Attribute(CommentThreads + "paraIdParent");
            public bool Resolved => (string?)Thread?.Attribute(CommentThreads + "done") is { } done && IsOn(done);
            public bool Placeholder => (string?)Extension?.Attribute(CommentExtensions + "intelligentPlaceholder") is { } flag && IsOn(flag);
        }

        private void LoadComments(MainDocumentPart main)
        {
            _comments = LoadCommentPart(main.WordprocessingCommentsPart, W("comments"));
            _commentThreads = LoadCommentPart(main.WordprocessingCommentsExPart, CommentThreads + "commentsEx");
            _commentIds = LoadCommentPart(main.WordprocessingCommentsIdsPart, CommentIds + "commentsIds");
            _commentExtensions = LoadCommentPart(main.WordCommentsExtensiblePart, CommentExtensions + "commentsExtensible");
        }

        private CommentPart? LoadCommentPart(OpenXmlPart? part, XName root) =>
            part is null ? null : new CommentPart(PartPath(part), ReadXml(PartPath(part), root));

        private WordCommentProjection[] ReadComments()
        {
            if (_comments is null)
                return [];

            var entries = IndexComments();
            var byParagraph = entries.Values.Where(entry => entry.ParagraphId is not null)
                .ToDictionary(entry => entry.ParagraphId!, StringComparer.OrdinalIgnoreCase);
            var markers = IndexCommentMarkers();
            var result = new List<WordCommentProjection>();
            var remainingText = MaxText;
            foreach (var entry in entries.Values)
            {
                var root = FindCommentRoot(entry, byParagraph);
                if (root is null || root.Placeholder || entry.Placeholder || !markers.TryGetValue(root.Id, out var rootMarkers) ||
                    ReadCommentAnchor(rootMarkers) is not { } anchor)
                    continue;

                var text = ReadCommentText(entry.Xml);
                var author = (string?)entry.Xml.Attribute(W("author")) ?? "";
                var date = (string?)entry.Extension?.Attribute(CommentExtensions + "dateUtc") ?? (string?)entry.Xml.Attribute(W("date"));
                remainingText -= text.Length + author.Length + (date?.Length ?? 0);
                if (remainingText < 0)
                    throw new InvalidDataException("The document exceeds the browser's comment text limit.");
                var parentId = entry.ParentKey is { } key ? CommentId(byParagraph[key].Id) : null;
                result.Add(new WordCommentProjection(CommentId(entry.Id), anchor.Source, parentId, text, author, date,
                    root.Resolved, anchor.Start, anchor.Length,
                    !_locked && root.LastParagraph is not null && (entry == root ||
                        !markers.TryGetValue(entry.Id, out var ownMarkers) || ReadCommentAnchor(ownMarkers) is not null)));
            }
            return result.ToArray();
        }

        private Dictionary<int, CommentEntry> IndexComments()
        {
            var threads = IndexCommentMetadata(_commentThreads, CommentThreads + "commentEx", CommentThreads + "paraId");
            var ids = IndexCommentMetadata(_commentIds, CommentIds + "commentId", CommentIds + "paraId");
            var extensions = IndexCommentMetadata(_commentExtensions, CommentExtensions + "commentExtensible", CommentExtensions + "durableId");
            var durableIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in ids.Values)
                if (CommentHexKey((string?)item.Attribute(CommentIds + "durableId")) is not { } durableId || !durableIds.Add(durableId))
                    throw new InvalidDataException("The document contains unsupported Word comment metadata.");
            var entries = new Dictionary<int, CommentEntry>();
            var paragraphIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (_comments is null)
                return entries;

            foreach (var comment in _comments.Root.Elements(W("comment")))
            {
                if (entries.Count == MaxComments || ParseCommentId(comment) is not { } id)
                    throw new InvalidDataException("The document contains unsupported Word comment identifiers or too many comments.");
                var paragraph = comment.Descendants(W("p")).LastOrDefault(p =>
                    !p.Ancestors().TakeWhile(parent => parent != comment).Any(IsExcludedDisplayContent));
                var key = CommentHexKey((string?)paragraph?.Attribute(CommentParagraphs + "paraId"));
                if (key is not null && !paragraphIds.Add(key))
                    throw new InvalidDataException("The document contains duplicate Word comment paragraph identifiers.");
                var thread = key is null ? null : threads.GetValueOrDefault(key);
                var durable = key is null ? null : ids.GetValueOrDefault(key);
                var durableKey = CommentHexKey((string?)durable?.Attribute(CommentIds + "durableId"));
                var extension = durableKey is null ? null : extensions.GetValueOrDefault(durableKey);
                if (!entries.TryAdd(id, new CommentEntry(id, comment, paragraph, key, thread, durable, extension)))
                    throw new InvalidDataException("The document contains duplicate Word comment identifiers.");
            }
            return entries;
        }

        private static Dictionary<string, XElement> IndexCommentMetadata(CommentPart? part, XName element, XName keyName)
        {
            var index = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
            if (part is null)
                return index;
            foreach (var item in part.Root.Elements(element))
            {
                if (index.Count == MaxComments ||
                    CommentHexKey((string?)item.Attribute(keyName)) is not { } key || !index.TryAdd(key, item))
                    throw new InvalidDataException("The document contains unsupported Word comment metadata.");
            }
            return index;
        }

        private static string? CommentHexKey(string? value) => value is { Length: 8 } &&
            uint.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _) ? value : null;

        private static CommentEntry? FindCommentRoot(CommentEntry entry, Dictionary<string, CommentEntry> byParagraph)
        {
            for (var depth = 0; entry.ParentKey is { } key; depth++)
            {
                if (depth >= ProjectionLimits.MaxXmlDepth || !byParagraph.TryGetValue(key, out var parent))
                    return null;
                entry = parent;
            }
            return entry;
        }

        private string ReadCommentText(XElement comment)
        {
            if (!_displayableDefaults || !StyleAllowsDisplay(_defaultCharacterStyleId, "character") ||
                comment.Descendants().Any(IsDeletionRangeStart))
                return "";
            var result = new StringBuilder();
            var fields = new Stack<bool>();
            var remainingFields = comment.Descendants(W("fldChar")).Count(marker => !marker.Ancestors().Any(IsExcludedDisplayContent));
            var first = true;
            foreach (var block in comment.Elements().Where(block => block.Name == W("p") || block.Name == W("tbl")))
            {
                if (!first)
                    result.Append('\n');
                if (!AppendDisplayBlock(block, result, fields, ref remainingFields, showText: true))
                    return "";
                first = false;
            }
            return fields.Count == 0 && remainingFields == 0 ? NormalizeLineBreaks(result.ToString()) : "";
        }

        private void ApplyComment(WordReviewAction action, string author)
        {
            if ((uint)action.Source >= (uint)_blocks.Length)
                throw new InvalidDataException("Choose a paragraph in the current document.");

            var entries = IndexComments();
            var markers = IndexCommentMarkers(action.Kind == "comment" ? action.Source : null, out var paragraph);
            if (action.Kind == "comment")
            {
                if (action.Id is not null || paragraph is null || paragraph.Hidden)
                    throw new InvalidDataException("This paragraph does not support a new comment.");
                if (action.Start.HasValue != action.Length.HasValue)
                    throw new InvalidDataException("Choose a valid comment selection.");
                var text = ReadNewCommentText(action.Text);
                var id = NextCommentId(entries, markers);
                var start = action.Start ?? 0;
                var length = action.Length ?? paragraph.Length;
                AddCommentAnchor(paragraph, id, start, length);
                AddCommentEntry(id, text, author, null);
                return;
            }

            var byParagraph = entries.Values.Where(item => item.ParagraphId is not null)
                .ToDictionary(item => item.ParagraphId!, StringComparer.OrdinalIgnoreCase);
            if (!TryParseCommentId(action.Id, out var selectedId) || !entries.TryGetValue(selectedId, out var entry) ||
                FindCommentRoot(entry, byParagraph) is not { } root || root.Placeholder || entry.Placeholder ||
                root.LastParagraph is null || !markers.TryGetValue(root.Id, out var rootMarkers) ||
                ReadCommentAnchor(rootMarkers) is not { } anchor || anchor.Source != action.Source ||
                entry != root && markers.TryGetValue(entry.Id, out var entryMarkers) && ReadCommentAnchor(entryMarkers) is null)
                throw new InvalidDataException("Choose a comment attached to this paragraph.");

            switch (action.Kind)
            {
                case "reply":
                    if (root.Resolved)
                        throw new InvalidDataException("Reopen the comment before replying.");
                    var text = ReadNewCommentText(action.Text);
                    var id = NextCommentId(entries, markers);
                    var parent = EnsureThreadEntry(root);
                    var replyMarkers = entries.Values.Where(item => item != root && FindCommentRoot(item, byParagraph) == root)
                        .SelectMany(item => markers.TryGetValue(item.Id, out var reply) && ReadCommentAnchor(reply) is not null ? reply : [])
                        .ToArray();
                    MirrorCommentAnchor(rootMarkers, replyMarkers, id);
                    AddCommentEntry(id, text, author, (string)parent.Attribute(CommentThreads + "paraId")!);
                    break;
                case "resolve" or "reopen" when entry == root:
                    var thread = EnsureThreadEntry(root);
                    thread.SetAttributeValue(CommentThreads + "done", action.Kind == "resolve" ? "1" : "0");
                    SaveCommentPart(_commentThreads!);
                    break;
                case "deleteComment":
                    DeleteComment(entry, root, entries, byParagraph, markers);
                    break;
                default:
                    throw new InvalidDataException("Choose a supported comment action.");
            }
        }

        private static string ReadNewCommentText(string? value)
        {
            if (string.IsNullOrWhiteSpace(value) || value.Length > MaxCommentLength)
                throw new InvalidDataException("Enter a comment of up to 16,384 characters.");
            return NormalizeLineBreaks(value);
        }

        private static int NextCommentId(Dictionary<int, CommentEntry> entries, Dictionary<int, List<CommentMarker>> markers)
        {
            if (entries.Count >= MaxComments)
                throw new InvalidDataException("The document has reached the browser's comment limit.");
            var max = Math.Max(entries.Keys.DefaultIfEmpty(-1).Max(), markers.Keys.DefaultIfEmpty(-1).Max());
            if (max < int.MaxValue)
                return max + 1;
            for (var candidate = 0; ; candidate++)
                if (!entries.ContainsKey(candidate) && !markers.ContainsKey(candidate))
                    return candidate;
        }

        private int? ParseCommentId(XElement element) =>
            TryParseCommentId((string?)element.Attribute(W("id")), out var id) ? id : null;

        private static bool TryParseCommentId(string? value, out int id) =>
            int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out id);

        private static string CommentId(int id) => id.ToString(CultureInfo.InvariantCulture);

        private void AddCommentEntry(int id, string text, string author, string? parentKey)
        {
            var docRelationship = _word.NamespaceName == Strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships/comments"
                : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
            _comments ??= CreateCommentPart("comments", W("comments"), "w", docRelationship);
            var useThread = parentKey is not null || _commentThreads is not null;
            var paragraphs = text.Split('\n').Select((line, index) => new XElement(W("p"),
                index == 0 ? new XElement(W("r"), new XElement(W("annotationRef"))) : null,
                line.Length == 0 ? null : new XElement(W("r"), TextElements(line)))).ToArray();
            var date = XmlConvert.ToString(DateTime.UtcNow, "yyyy-MM-dd'T'HH:mm:ss'Z'");
            var comment = new XElement(W("comment"), new XAttribute(W("id"), CommentId(id)),
                new XAttribute(W("author"), author), new XAttribute(W("date"), date), paragraphs);
            _comments.Root.Add(comment);
            SaveCommentPart(_comments);
            if (!useThread && _commentIds is null)
                return;

            var key = NewCommentHexKey(CommentParagraphKeys());
            SetCommentParagraphId(paragraphs[^1], key);
            if (useThread)
                AddThreadEntry(key, parentKey);
            if (_commentIds is not null)
            {
                var durable = NewCommentHexKey(_commentIds.Root.Elements().Select(item => (string?)item.Attribute(CommentIds + "durableId"))
                    .Concat(_commentExtensions?.Root.Elements().Select(item => (string?)item.Attribute(CommentExtensions + "durableId")) ?? [])
                    .OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase));
                _commentIds.Root.Add(new XElement(CommentIds + "commentId", new XAttribute(CommentIds + "paraId", key),
                    new XAttribute(CommentIds + "durableId", durable)));
                SaveCommentPart(_commentIds);
                if (_commentExtensions is { } extensions)
                {
                    var extra = new XElement(CommentExtensions + "commentExtensible", new XAttribute(CommentExtensions + "durableId", durable),
                        new XAttribute(CommentExtensions + "dateUtc", date));
                    if (extensions.Root.Element(CommentExtensions + "extLst") is { } list)
                        list.AddBeforeSelf(extra);
                    else
                        extensions.Root.Add(extra);
                    SaveCommentPart(extensions);
                }
            }
        }

        private XElement EnsureThreadEntry(CommentEntry entry)
        {
            if (entry.Thread is { } thread)
                return thread;
            var key = entry.ParagraphId;
            if (key is null)
            {
                key = NewCommentHexKey(CommentParagraphKeys());
                SetCommentParagraphId(entry.LastParagraph!, key);
            }
            return AddThreadEntry(key, null);
        }

        private XElement AddThreadEntry(string key, string? parentKey)
        {
            _commentThreads ??= CreateCommentPart("commentsExtended", CommentThreads + "commentsEx", "w15", CommentThreadsRelationship);
            var entry = new XElement(CommentThreads + "commentEx", new XAttribute(CommentThreads + "paraId", key),
                parentKey is null ? null : new XAttribute(CommentThreads + "paraIdParent", parentKey),
                new XAttribute(CommentThreads + "done", "0"));
            _commentThreads.Root.Add(entry);
            SaveCommentPart(_commentThreads);
            return entry;
        }

        private HashSet<string> CommentParagraphKeys() => _comments!.Root.Descendants(W("p"))
            .Concat(_body.Descendants(W("p")))
            .Select(paragraph => (string?)paragraph.Attribute(CommentParagraphs + "paraId"))
            .Concat(_commentThreads?.Root.Elements().SelectMany(item => new[] { (string?)item.Attribute(CommentThreads + "paraId"),
                (string?)item.Attribute(CommentThreads + "paraIdParent") }) ?? [])
            .Concat(_commentIds?.Root.Elements().Select(item => (string?)item.Attribute(CommentIds + "paraId")) ?? [])
            .OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);

        private static string NewCommentHexKey(HashSet<string> existing)
        {
            string key;
            do
                key = RandomNumberGenerator.GetInt32(1, int.MaxValue).ToString("X8", CultureInfo.InvariantCulture);
            while (existing.Contains(key));
            return key;
        }

        private void SetCommentParagraphId(XElement paragraph, string key)
        {
            var root = _comments!.Root;
            var prefix = root.GetPrefixOfNamespace(CommentParagraphs);
            if (string.IsNullOrEmpty(prefix))
            {
                prefix = "w14";
                for (var suffix = 1; root.GetNamespaceOfPrefix(prefix) is not null; suffix++)
                    prefix = "w14Comments" + CommentId(suffix);
                root.SetAttributeValue(XNamespace.Xmlns + prefix, CommentParagraphs.NamespaceName);
            }
            var ignorable = root.Attribute(MarkupCompatibility + "Ignorable");
            if (!(ignorable?.Value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Contains(prefix) ?? false))
                root.SetAttributeValue(MarkupCompatibility + "Ignorable", ignorable is null ? prefix : ignorable.Value + " " + prefix);
            paragraph.SetAttributeValue(CommentParagraphs + "paraId", key);
            SaveCommentPart(_comments);
        }

        private CommentPart CreateCommentPart(string name, XName rootName, string prefix, string relationshipType)
        {
            var slash = _documentPath.LastIndexOf('/');
            var directory = _documentPath[..(slash + 1)];
            var relationshipsPath = directory + "_rels/" + _documentPath[(slash + 1)..] + ".rels";
            var rels = _changes.TryGetValue(relationshipsPath, out var pending) ? pending
                : _zip.Contains(relationshipsPath) ? ReadXml(relationshipsPath, Relationships + "Relationships")
                : new XDocument(new XElement(Relationships + "Relationships"));
            var partNames = _types.Root!.Elements(ContentTypes + "Override").Select(type => (string?)type.Attribute("PartName"))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var target = name + ".xml";
            for (var suffix = 1; _zip.Contains(directory + target) || partNames.Contains("/" + directory + target); suffix++)
                target = name + CommentId(suffix) + ".xml";

            var ids = rels.Root!.Elements(Relationships + "Relationship").Select(item => (string?)item.Attribute("Id"))
                .ToHashSet(StringComparer.Ordinal);
            var relationshipId = "rIdBrowser" + name;
            for (var suffix = 1; ids.Contains(relationshipId); suffix++)
                relationshipId = "rIdBrowser" + name + CommentId(suffix);
            rels.Root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", relationshipId),
                new XAttribute("Type", relationshipType), new XAttribute("Target", target)));
            var path = directory + target;
            _types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + path),
                new XAttribute("ContentType", CommentContentTypePrefix + name + "+xml")));
            _changes[relationshipsPath] = rels;
            _changes[ContentTypesPath] = _types;
            return new CommentPart(path, new XDocument(new XElement(rootName, new XAttribute(XNamespace.Xmlns + prefix, rootName.NamespaceName))));
        }

        private void SaveCommentPart(CommentPart part) => _changes[part.Path] = part.Xml;

        private void DeleteComment(CommentEntry entry, CommentEntry root, Dictionary<int, CommentEntry> entries,
            Dictionary<string, CommentEntry> byParagraph, Dictionary<int, List<CommentMarker>> markers)
        {
            var removed = entry == root ? entries.Values.Where(item => FindCommentRoot(item, byParagraph) == root).ToArray() : [entry];
            var removedKeys = removed.Select(item => item.ParagraphId).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);
            // A reply may itself be referenced by an imported comment. Keep it in the same thread.
            if (_commentThreads is { } threads)
            {
                var children = threads.Root.Elements(CommentThreads + "commentEx").Where(item =>
                    (string?)item.Attribute(CommentThreads + "paraIdParent") is { } parent && removedKeys.Contains(parent) &&
                    (string?)item.Attribute(CommentThreads + "paraId") is { } key && !removedKeys.Contains(key)).ToArray();
                if (entry == root && children.Length != 0)
                    throw new InvalidDataException("This comment has unsupported replies.");
                foreach (var child in children)
                    child.SetAttributeValue(CommentThreads + "paraIdParent", entry.ParentKey);
            }

            foreach (var item in removed)
            {
                item.Xml.Remove();
                item.Thread?.Remove();
                item.DurableId?.Remove();
                if (item.Extension?.Parent is not null)
                    item.Extension.Remove();
                if (markers.TryGetValue(item.Id, out var ownMarkers))
                    foreach (var marker in ownMarkers)
                        RemoveCommentMarker(marker.Xml);
            }
            SaveCommentPart(_comments!);
            if (removed.Any(item => item.Thread is not null))
                SaveCommentPart(_commentThreads!);
            if (removed.Any(item => item.DurableId is not null))
                SaveCommentPart(_commentIds!);
            if (removed.Any(item => item.Extension is not null))
                SaveCommentPart(_commentExtensions!);
        }
    }
}
