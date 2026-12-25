using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private static MemoryStream ValidatePictureReplacement(MemoryStream output, WordObjectEdit edit,
        HashSet<(int Source, int Paragraph)> displayed)
    {
        try
        {
            if (!WithProjectionDocument(output, document => document.KeepsPicturesVisible(edit, displayed),
                    LayoutMode.ObjectEdit, projectSavedPackage: true))
                throw new InvalidDataException("This replacement exceeds the browser's Word picture display limits.");
            output.Position = 0;
            return output;
        }
        catch
        {
            output.Dispose();
            throw;
        }
    }

    private sealed partial class Document
    {
        private MemoryStream ReplacePicture(WordObjectEdit edit, PictureEditTarget target, string data)
        {
            var (image, extension, contentType) = DecodePicture(data);
            var r = target.Embed.Name.Namespace;
            var originalId = target.Embed.Value;
            var (path, relationshipId) = AddPictureRelationship(extension, contentType, r);
            target.Embed.Value = relationshipId;
            EditPicture(target, edit);

            var removed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (RemoveUnusedPicture(originalId, r) is { } originalPath)
                removed.Add(originalPath);
            _changes[_documentPath] = _document;
            return PackageOperation(() => _zip.RewriteForEditor(_changes, removed, _limits, _budget,
                (path, image)), _packageError);
        }

        private MemoryStream DeletePicture(PictureEditTarget target)
        {
            var id = target.Embed.Value;
            var relationshipNamespace = target.Embed.Name.Namespace;
            target.Run.Remove();

            if (RemoveUnusedPicture(id, relationshipNamespace) is not { } path)
                return SaveDocumentForEditor();
            _changes[_documentPath] = _document;
            return PackageOperation(() => _zip.RewriteForEditor(_changes,
                new HashSet<string>(StringComparer.OrdinalIgnoreCase) { path }, _limits, _budget), _packageError);
        }

        internal bool KeepsPicturesVisible(WordObjectEdit edit, HashSet<(int Source, int Paragraph)> displayed)
        {
            var locations = ProjectPictureLocations(out var layouts);
            var layout = layouts[edit.Source];
            var selected = edit.TableParagraph is { } ordinal ? FindTableParagraph(layout.Table, ordinal)?.Picture : layout.Picture;
            return selected is { CanEdit: true } && displayed.IsSubsetOf(locations);
        }

        private HashSet<(int Source, int Paragraph)> ProjectPictureLocations(out WordBlockLayout[] layouts)
        {
            layouts = new WordBlockLayout[_blocks.Length];
            Project(layouts: layouts);
            var locations = new HashSet<(int, int)>();
            for (var source = 0; source < layouts.Length; source++)
            {
                var layout = layouts[source];
                if (layout.Picture is not null)
                    locations.Add((source, -1));
                if (layout.Table is not { } table)
                    continue;
                var index = 0;
                foreach (var paragraph in table.SelfAndDescendants().SelectMany(item => item.Cells()).SelectMany(cell => cell.Paragraphs))
                {
                    if (paragraph.Picture is not null)
                        locations.Add((source, index));
                    index++;
                }
            }
            return locations;
        }

        private string? RemoveUnusedPicture(string id, XNamespace r)
        {
            // Legacy markup can refer to an image through attributes outside the relationship namespace.
            if (_document.Descendants().Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Value.Trim() == id))
                return null;

            try
            {
                var relationship = MainRelationships.Root!.Elements(Relationships + "Relationship")
                    .SingleOrDefault(element => (string?)element.Attribute("Id") == id);
                if (relationship is null || (string?)relationship.Attribute("Type") != r.NamespaceName + "/image")
                    return null;

                var target = ResolvePictureRelationship(new Uri("/" + _documentPath, UriKind.Relative), relationship);
                if (target is null || !_zip.Contains(target.OriginalString[1..]))
                    return null;

                var path = target.OriginalString[1..];
                var keepMedia = _zip.Contains(PackUriHelper.GetRelationshipPartUri(target).OriginalString[1..]) ||
                    HasOtherPictureRelationship(target, relationship);
                relationship.Remove();
                _changes[MainRelationshipsPath] = MainRelationships;
                if (keepMedia)
                    return null;
                var overrides = _types.Root!.Elements(ContentTypes + "Override").Where(element =>
                    string.Equals((string?)element.Attribute("PartName"), "/" + path, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (overrides.Length != 0)
                {
                    overrides.Remove();
                    _changes[ContentTypesPath] = _types;
                }
                return path;
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException or ArgumentException or
                FormatException or InvalidOperationException)
            {
                // Keep the relationship and media when an unrelated relationship part cannot be resolved.
                return null;
            }
        }

        private bool HasOtherPictureRelationship(Uri target, XElement original)
        {
            foreach (var path in _zip.PartPaths)
            {
                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                    continue;
                var uri = new Uri("/" + path, UriKind.Relative);
                if (!PackUriHelper.IsRelationshipPartUri(uri))
                    continue;
                var source = PackUriHelper.GetSourcePartUriFromRelationshipPartUri(uri);
                var relationships = string.Equals(path, MainRelationshipsPath, StringComparison.OrdinalIgnoreCase) ?
                    MainRelationships : _changes.GetValueOrDefault(path) ?? ReadXml(path, Relationships + "Relationships");
                foreach (var relationship in relationships.Root!.Elements())
                {
                    if (relationship == original)
                        continue;
                    if (relationship.Name != Relationships + "Relationship")
                        return true;
                    if (ResolvePictureRelationship(source, relationship) is { } other &&
                        PackUriHelper.ComparePartUri(target, other) == 0)
                        return true;
                }
            }
            return false;
        }

        private static Uri? ResolvePictureRelationship(Uri source, XElement relationship)
        {
            if ((string?)relationship.Attribute("TargetMode") == "External")
                return null;
            if ((string?)relationship.Attribute("TargetMode") is not (null or "Internal") ||
                (string?)relationship.Attribute("Target") is not { Length: > 0 } target ||
                target.IndexOfAny(['\\', '?', '#']) >= 0 || target.StartsWith("//", StringComparison.Ordinal) ||
                Uri.TryCreate(target, UriKind.Absolute, out _) && !target.StartsWith('/'))
                throw new InvalidDataException();
            return PackUriHelper.ResolvePartUri(source, new Uri(target, UriKind.Relative));
        }
    }
}
