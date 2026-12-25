using System.Globalization;
using System.Security.Cryptography;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private static readonly XNamespace Presentation2010 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        private static readonly XNamespace Drawing2014 = "http://schemas.microsoft.com/office/drawing/2014/main";
        private readonly HashSet<string> _removedSlideParts = new(StringComparer.OrdinalIgnoreCase);

        internal void EditSlide(BrowserSlideEdit edit)
        {
            var sections = ReadSlideSections();
            if (edit.Kind == "slideInsert" && _slides.Count == 0 && edit.Slide == 0)
            {
                if (sections is { OnlySlideList: null })
                    throw new InvalidDataException("Choose a section in PowerPoint before inserting the first slide.");
                AppendSlide(edit.Type);
                sections?.OnlySlideList?.Add(SectionSlideReference(_slides[0].Id));
                return;
            }

            if ((uint)edit.Slide >= (uint)_slides.Count)
                throw new InvalidDataException("Choose a slide in this presentation.");

            var sectionReference = sections?.SlideReferences[edit.Slide];
            switch (edit.Kind)
            {
                case "slideMove":
                    if (edit.Target is not int target || (uint)target >= (uint)_slides.Count)
                        throw new InvalidDataException("Choose a destination slide in this presentation.");
                    if (target == edit.Slide)
                        break;
                    MoveSlide(edit.Slide, target);
                    if (sections is not null)
                        MoveReference(sectionReference!, sections.SlideReferences[target], edit.Slide < target);
                    break;
                case "slideInsert":
                case "slideDuplicate":
                    if (edit.Kind == "slideInsert")
                        AppendSlide(edit.Type, _slides[edit.Slide].Layout);
                    else
                        DuplicateSlide(_slides[edit.Slide]);
                    sectionReference?.AddAfterSelf(SectionSlideReference(_slides[^1].Id));
                    MoveSlide(_slides.Count - 1, edit.Slide + 1);
                    break;
                case "slideDelete":
                    DeleteSlide(edit.Slide, sectionReference);
                    break;
                default:
                    throw new InvalidDataException("Choose a supported slide edit.");
            }
        }

        private IEnumerable<XElement> SlideReferences() =>
            _presentation.Element(P + "sldIdLst")!.Elements(P + "sldId");

        private void RegisterSlide(string path, XElement root, LayoutReference? layout, SlidePart? imageSource = null)
        {
            var relationshipId = AddRelationship(_presentationPath, path, "slide");
            // Avoid reusing a deleted slide's identity when another browser still has that slide open.
            uint id;
            do
                id = (uint)RandomNumberGenerator.GetInt32(256, int.MaxValue);
            while (!_slideIds.Add(id));
            PresentationList("sldIdLst", "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst")
                .Add(new XElement(P + "sldId", new XAttribute("id", id), new XAttribute(R + "id", relationshipId)));
            MarkChanged(_presentationPath);
            _slides.Add(IndexSlide(id, path, ShapeTree(root), layout, imageSource));
        }

        private void MoveSlide(int source, int target)
        {
            if (source == target)
                return;

            var references = SlideReferences().ToArray();
            MoveReference(references[source], references[target], source < target);
            var slide = _slides[source];
            _slides.RemoveAt(source);
            _slides.Insert(target, slide);
            MarkChanged(_presentationPath);
        }

        private static void MoveReference(XElement reference, XElement target, bool after)
        {
            reference.Remove();
            if (after)
                target.AddAfterSelf(reference);
            else
                target.AddBeforeSelf(reference);
        }

        private void DuplicateSlide(Slide source)
        {
            if (_slides.Count >= MaxSlides)
                throw new InvalidDataException("The presentation has reached the browser's slide limit.");
            if (source.Layout is null)
                throw new InvalidDataException("The slide has no layout to duplicate.");

            var path = NextPart("slides/slide", ref _nextSlideNumber);
            var destinations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [source.Path] = path };
            if (source.Part?.NotesSlidePart is { } notes)
            {
                if (!ReferenceEquals(notes.SlidePart, source.Part) || notes.NotesMasterPart is null)
                    throw new InvalidDataException("The slide's notes have invalid relationships.");
                var notesIndex = 1;
                var notesPath = NextPart("notesSlides/notesSlide", ref notesIndex);
                var originalNotesPath = PartPath(notes);
                destinations.Add(originalNotesPath, notesPath);
                CopySlideRelationships(originalNotesPath, notesPath, destinations);
                AddPart(notesPath, CopySlideXml(originalNotesPath));
                AddContentType(notesPath, PowerPointContentType + "notesSlide+xml");
            }

            var charts = CopySlideCharts(source);
            CopySlideRelationships(source.Path, path, destinations, charts);
            var root = CopySlideXml(source.Path);
            var creationIds = root.Element(P + "cSld")?.Element(P + "extLst")?.Descendants(Presentation2010 + "creationId");
            if (creationIds is not null)
            {
                var used = _slides.SelectMany(slide => slide.Tree.Parent!.Element(P + "extLst")
                    ?.Descendants(Presentation2010 + "creationId") ?? [])
                    .Select(element => (string?)element.Attribute("val")).ToHashSet(StringComparer.Ordinal);
                foreach (var creationId in creationIds)
                {
                    string value;
                    do
                        value = RandomNumberGenerator.GetInt32(1, int.MaxValue).ToString(CultureInfo.InvariantCulture);
                    while (!used.Add(value));
                    creationId.SetAttributeValue("val", value);
                }
            }
            AddPart(path, root);
            AddContentType(path, PowerPointContentType + "slide+xml");
            // Until the output package is reopened, the source part resolves the shared image relationships.
            RegisterSlide(path, root, source.Layout, source.Part);
        }

        private void CopySlideRelationships(string source, string destination, Dictionary<string, string> destinations,
            Dictionary<string, string>? charts = null)
        {
            var relationships = CopySlideXml(RelationshipsPath(source));
            var relationshipPrefix = R.NamespaceName + "/";
            foreach (var relationship in relationships.Elements(Relationships + "Relationship"))
            {
                var type = (string?)relationship.Attribute("Type");
                var kind = type?.StartsWith(relationshipPrefix, StringComparison.Ordinal) == true
                    ? type[relationshipPrefix.Length..] : null;
                if (kind == "chart")
                {
                    if (charts is null || IsExternalSlideRelationship(relationship) ||
                        !charts.TryGetValue(SlidePartPath(ResolveSlideRelationship(source, relationship)), out var chart))
                        throw InvalidChartData();
                    relationship.SetAttributeValue("Target", SlidePartUri(destination).MakeRelativeUri(SlidePartUri(chart)).OriginalString);
                    continue;
                }
                if (kind is not ("slideLayout" or "notesMaster" or "notesSlide" or "slide" or "image" or "hyperlink" or "audio" or "video") &&
                    type != "http://schemas.microsoft.com/office/2007/relationships/media")
                    throw new InvalidDataException("Duplicate slides with comments or embedded objects in PowerPoint.");

                if (IsExternalSlideRelationship(relationship))
                {
                    if (kind is "slideLayout" or "notesMaster" or "notesSlide" or "slide")
                        throw new InvalidDataException("The slide contains an invalid external relationship.");
                    continue;
                }
                var target = ResolveSlideRelationship(source, relationship);
                var path = SlidePartPath(target);
                if (!_zip.Contains(path) || kind == "notesSlide" && !destinations.ContainsKey(path))
                    throw new InvalidDataException("The slide contains an invalid relationship target.");
                if (destinations.TryGetValue(path, out var copy))
                    target = new Uri(SlidePartUri(copy), target.Fragment);
                relationship.SetAttributeValue("Target", SlidePartUri(destination).MakeRelativeUri(target).OriginalString);
            }
            AddPart(RelationshipsPath(destination), relationships);
        }

        private XElement CopySlideXml(string path)
        {
            var root = _zip.ReadXml(path, _budget, Limits.MaxXmlDepth).Root!;
            root.Remove();
            foreach (var creationId in root.Descendants(Drawing2014 + "creationId"))
                creationId.SetAttributeValue("id", Guid.NewGuid().ToString("B").ToUpperInvariant());
            return root;
        }

        private void DeleteSlide(int index, XElement? sectionReference)
        {
            if (_slides.Count == 1)
                throw new InvalidDataException("Keep at least one slide in the presentation.");

            var slide = _slides[index];
            var reference = SlideReferences().ElementAt(index);
            var relationshipId = (string?)reference.Attribute(R + "id");
            if (_presentation.Descendants().Any(element => element != reference && element != sectionReference &&
                (element.Attributes().Any(attribute => attribute.Name.Namespace == R && attribute.Value == relationshipId) ||
                 element.Name.LocalName == "sldId" && Id(element) == slide.Id)))
                throw new InvalidDataException("The slide belongs to a custom show or has another presentation reference.");

            var relationshipsPath = RelationshipsPath(_presentationPath);
            var relationship = Root(relationshipsPath, Relationships + "Relationships")
                .Elements(Relationships + "Relationship").Single(element => (string?)element.Attribute("Id") == relationshipId);
            relationship.Remove();

            var graph = SlideRelationshipGraph();
            var descendants = LinkedSlideParts(graph, [slide.Path]);
            // A part is shared when a relationship from outside the slide's descendants can reach it.
            var surviving = LinkedSlideParts(graph, graph.Keys.Where(path => !descendants.Contains(path)));
            if (surviving.Contains(slide.Path))
                throw new InvalidDataException("Another part of the presentation links to this slide.");
            descendants.ExceptWith(surviving);

            foreach (var path in descendants)
            {
                _removedSlideParts.Add(path);
                var relations = RelationshipsPath(path);
                if (_zip.Contains(relations))
                    _removedSlideParts.Add(relations);
            }
            foreach (var type in _types.Elements(ContentTypes + "Override").Where(type =>
                _removedSlideParts.Contains(((string?)type.Attribute("PartName"))?.TrimStart('/') ?? "")).ToArray())
                type.Remove();

            reference.Remove();
            sectionReference?.Remove();
            _slides.RemoveAt(index);
            _slideIds.Remove(slide.Id);
            MarkChanged(ContentTypesPath);
            MarkChanged(_presentationPath);
            MarkChanged(relationshipsPath);
        }

        private Dictionary<string, string[]> SlideRelationshipGraph()
        {
            var graph = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
            foreach (var path in _zip.PartPaths)
            {
                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                    continue;
                var folder = path.LastIndexOf('/') + 1;
                if (folder < 6 || !path.AsSpan(folder - 6, 6).Equals("_rels/", StringComparison.OrdinalIgnoreCase) ||
                    folder > 6 && path[folder - 7] != '/')
                    continue;

                var source = path[..(folder - 6)] + path[folder..^5];
                graph.Add(source, Root(path, Relationships + "Relationships").Elements(Relationships + "Relationship")
                    .Where(relationship => !IsExternalSlideRelationship(relationship))
                    .Select(relationship => SlidePartPath(ResolveSlideRelationship(source, relationship)))
                    .Where(_zip.Contains).ToArray());
            }
            return graph;
        }

        private static HashSet<string> LinkedSlideParts(Dictionary<string, string[]> graph, IEnumerable<string> start)
        {
            var reached = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pending = new Stack<string>(start);
            while (pending.TryPop(out var part))
                if (reached.Add(part) && graph.TryGetValue(part, out var targets))
                    foreach (var target in targets)
                        pending.Push(target);
            return reached;
        }

        private static bool IsExternalSlideRelationship(XElement relationship) =>
            (string?)relationship.Attribute("TargetMode") == "External";

        private static Uri SlidePartUri(string path) => new("https://package.invalid/" + path);

        private static string SlidePartPath(Uri uri) => uri.AbsolutePath.TrimStart('/');

        private static Uri ResolveSlideRelationship(string source, XElement relationship)
        {
            var origin = SlidePartUri(source);
            var target = (string?)relationship.Attribute("Target");
            if ((string?)relationship.Attribute("TargetMode") is not (null or "Internal") ||
                string.IsNullOrEmpty(target) || target.Contains('\\') || target.StartsWith("//", StringComparison.Ordinal) ||
                Uri.TryCreate(target, UriKind.Absolute, out _) && !target.StartsWith('/') ||
                !Uri.TryCreate(origin, target, out var uri) || uri.Authority != origin.Authority ||
                uri.Scheme != origin.Scheme || uri.Query.Length != 0)
                throw new InvalidDataException("The presentation contains an invalid relationship target.");
            return uri;
        }
    }
}
