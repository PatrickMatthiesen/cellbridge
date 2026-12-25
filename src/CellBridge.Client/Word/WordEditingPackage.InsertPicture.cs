using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal sealed record WordPictureInsert([property: JsonRequired] int Source, string Data, string Alt, double Width, double Height,
    int? Offset = null);

internal static partial class WordEditingPackage
{
    internal static MemoryStream InsertPicture(Stream input, WordPictureInsert edit)
    {
        var (output, read) = PreparePictureInsert(input, edit);
        try
        {
            read(null);
            output.Position = 0;
            return output;
        }
        catch
        {
            output.Dispose();
            throw;
        }
    }

    internal static (MemoryStream Package, Func<Action<string?>?, WordEditingView> Read) PreparePictureInsert(
        Stream input, WordPictureInsert edit)
    {
        var (package, index) = WithProjectionDocument(input, document => document.InsertPicture(edit), LayoutMode.PictureInsert);
        return (package, appendStructure =>
        {
            var view = ReadView(package, appendStructure);
            if (view.Layout.Blocks[index].Picture is not { CanEdit: true })
                throw new InvalidDataException("This picture cannot be edited within the browser's Word display limits.");
            return view;
        });
    }

    private sealed partial class Document
    {
        private string[] _pictureStoryPaths = [];

        private void IndexPictureStoryPaths(WordprocessingDocument package)
        {
            _pictureStoryPaths = package.GetAllParts()
                .Where(part => part is HeaderPart or FooterPart or FootnotesPart or EndnotesPart or
                    WordprocessingCommentsPart or GlossaryDocumentPart)
                .Select(PartPath)
                .ToArray();
        }

        internal (MemoryStream Output, int Index) InsertPicture(WordPictureInsert edit)
        {
            if (_locked)
                throw new InvalidDataException("Open this protected or signed document in Word to edit it.");
            if (_trackChanges)
                throw new InvalidDataException("Use suggestions when Word Track Changes is on.");
            if (edit.Source != -1 && (uint)edit.Source >= (uint)_blocks.Length)
                throw new InvalidDataException("Choose a current Word block after which to insert the picture.");
            if (_blocks.Length == MaxParagraphs)
                throw new InvalidDataException("The edit exceeds the browser's paragraph limit.");
            var (index, continuation) = edit.Offset is int offset ? LocateCaretInsertion(edit.Source, offset)
                : (edit.Source == -1 ? _blocks.Length : edit.Source + 1, null);
            if (index > 0 && (BlockRanges[index - 1].ContinuesRange || HasRevisedParagraphMark(_blocks[index - 1])))
                throw new InvalidDataException("Choose a position outside Word fields, ranges and revised paragraph breaks.");
            if (!ValidPictureSize(edit.Width) || !ValidPictureSize(edit.Height))
                throw new InvalidDataException("Use picture dimensions between 1 and 1440 points.");
            if (edit.Alt is not { Length: <= MaxPictureAltLength } || !IsXmlText(edit.Alt))
                throw new InvalidDataException("Use valid picture alternative text with no more than 256 characters.");

            var (image, extension, contentType) = DecodePicture(edit.Data);
            var strict = _word.NamespaceName == Strict;
            var r = strict ? StrictOfficeRelationships : OfficeRelationships;
            var (path, relationshipId) = AddPictureRelationship(extension, contentType, r);
            var paragraph = CreatePictureParagraph(edit, relationshipId, strict, r);
            SetList(paragraph, null);
            PlaceInsertedBlock(index, paragraph, continuation);

            _changes[_documentPath] = _document;
            var output = PackageOperation(() => _zip.RewriteForEditor(_changes, new HashSet<string>(), _limits, _budget,
                (path, image)), _packageError);
            return (output, index);
        }

        private bool HasRevisedParagraphMark(XElement block) => block.Elements(W("pPr")).Elements(W("rPr")).Elements()
            .Any(node => node.Name.Namespace == _word && node.Name.LocalName is "ins" or "del" or "moveFrom" or "moveTo");

        private (byte[] Bytes, string Extension, string ContentType) DecodePicture(string data)
        {
            var (bytes, extension, contentType, _, _) = BrowserImage.DecodeBase64(data, MaxPictureBytes, _budget,
                "Use base64 PNG or JPEG picture data within the browser's image limits.");
            return (bytes, extension, contentType);
        }

        private (string Path, string Id) AddPictureRelationship(string extension, string contentType, XNamespace r)
        {
            var slash = _documentPath.LastIndexOf('/');
            var directory = _documentPath[..(slash + 1)];
            var relationshipsPath = MainRelationshipsPath;
            var relationships = MainRelationships;
            var ids = relationships.Root!.Elements(Relationships + "Relationship")
                .Select(element => (string?)element.Attribute("Id")).ToHashSet(StringComparer.Ordinal);
            const string idPrefix = "rIdBrowserPicture";
            // Legacy markup can refer to an image through attributes outside the relationship namespace.
            foreach (var attribute in _document.Descendants().Attributes())
                if (!attribute.IsNamespaceDeclaration && attribute.Value.Trim().StartsWith(idPrefix, StringComparison.Ordinal))
                    ids.Add(attribute.Value.Trim());
            var id = idPrefix;
            for (var suffix = 1; ids.Contains(id); suffix++)
                id = idPrefix + suffix.ToString(CultureInfo.InvariantCulture);

            var overrides = _types.Root!.Elements(ContentTypes + "Override")
                .Select(element => (string?)element.Attribute("PartName")).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var target = "media/browser-picture." + extension;
            for (var suffix = 1; _zip.Contains(directory + target) || overrides.Contains("/" + directory + target); suffix++)
                target = "media/browser-picture" + suffix.ToString(CultureInfo.InvariantCulture) + "." + extension;
            var path = directory + target;
            relationships.Root.Add(new XElement(Relationships + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", r.NamespaceName + "/image"), new XAttribute("Target", target)));
            _types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + path),
                new XAttribute("ContentType", contentType)));
            _changes[relationshipsPath] = relationships;
            _changes[ContentTypesPath] = _types;
            return (path, id);
        }

        private XElement CreatePictureParagraph(WordPictureInsert edit, string relationshipId, bool strict, XNamespace r)
        {
            var wp = strict ? StrictWordDrawing : WordDrawing;
            var a = strict ? StrictDrawing : Drawing;
            var pic = strict ? StrictPicture : Picture;
            var (drawingId, pictureId) = AllocatePictureIds();
            var name = "Picture " + drawingId.ToString(CultureInfo.InvariantCulture);
            var width = (int)Math.Round(edit.Width * EmusPerPoint, MidpointRounding.AwayFromZero);
            var height = (int)Math.Round(edit.Height * EmusPerPoint, MidpointRounding.AwayFromZero);
            var picture = new XElement(pic + "pic",
                new XElement(pic + "nvPicPr",
                    new XElement(pic + "cNvPr", new XAttribute("id", pictureId), new XAttribute("name", name)),
                    new XElement(pic + "cNvPicPr")),
                new XElement(pic + "blipFill", new XElement(a + "blip", new XAttribute(r + "embed", relationshipId)),
                    new XElement(a + "stretch", new XElement(a + "fillRect"))),
                new XElement(pic + "spPr",
                    new XElement(a + "xfrm", new XElement(a + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                        Extent(a + "ext")),
                    new XElement(a + "prstGeom", new XAttribute("prst", "rect"), new XElement(a + "avLst"))));
            var drawing = new XElement(W("drawing"), new XAttribute(XNamespace.Xmlns + "wp", wp),
                new XAttribute(XNamespace.Xmlns + "a", a), new XAttribute(XNamespace.Xmlns + "pic", pic),
                new XAttribute(XNamespace.Xmlns + "r", r),
                new XElement(wp + "inline", Extent(wp + "extent"),
                    new XElement(wp + "docPr", new XAttribute("id", drawingId), new XAttribute("name", name),
                        new XAttribute("descr", edit.Alt)),
                    new XElement(a + "graphic", new XElement(a + "graphicData", new XAttribute("uri", pic.NamespaceName), picture))));
            var alignment = ReadAlignment(null, _defaultStyleId) is null
                ? new XElement(W("pPr"), ValueElement("jc", strict ? "start" : "left"))
                : null;
            return new XElement(W("p"), alignment, new XElement(W("r"), drawing));

            XElement Extent(XName element) => new(element, new XAttribute("cx", width), new XAttribute("cy", height));
        }

        private (uint DrawingId, uint PictureId) AllocatePictureIds()
        {
            var ids = new HashSet<uint>();
            AddIds(_document);
            foreach (var path in _pictureStoryPaths)
                AddIds(PackageOperation(() => _zip.ReadXml(path, _budget, _limits.MaxXmlDepth), _packageError));
            uint id = 1;
            while (ids.Contains(id))
                id++;
            var drawingId = id++;
            while (ids.Contains(id))
                id++;
            return (drawingId, id);

            void AddIds(XDocument story)
            {
                foreach (var element in story.Descendants())
                    if ((element.Name == WordDrawing + "docPr" || element.Name == StrictWordDrawing + "docPr" ||
                        element.Name == Picture + "cNvPr" || element.Name == StrictPicture + "cNvPr") &&
                        uint.TryParse((string?)element.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture,
                            out var value) && ids.Add(value))
                        _budget.Charge(32);
            }
        }
    }
}
