using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal sealed record WordPictureLayout([property: JsonIgnore] BrowserImage? Image, double Width, double Height, string Alt, string Align,
    bool CanEdit = false, string Name = "", bool CanDelete = false)
{
    public string DataUrl { get; init; } = "";
    public string Alignment => Align;
    public bool CanEditName => CanEdit;
    public bool CanEditAlignment => CanEdit;
}

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const int MaxPictureBytes = 4 * 1024 * 1024;
        private const int MaxPictureBytesInspected = 12 * 1024 * 1024;
        private const int MaxPictureResponseBytes = 8 * 1024 * 1024;
        private const int MaxPictureCount = 128;
        private const int MaxTotalPicturePixels = 32 * 1024 * 1024;
        private const int MaxPictureAltLength = 256;
        private const int MaxPictureNameLength = 256;
        private const int EmusPerPoint = 12_700;
        private const int MaxPicturePoints = 1440;
        private static readonly XNamespace WordDrawing = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Picture = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private static readonly XNamespace OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace StrictWordDrawing = "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing";
        private static readonly XNamespace StrictDrawing = "http://purl.oclc.org/ooxml/drawingml/main";
        private static readonly XNamespace StrictPicture = "http://purl.oclc.org/ooxml/drawingml/picture";
        private static readonly XNamespace StrictOfficeRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        private static readonly XName LocalDpi = XName.Get("useLocalDpi", "http://schemas.microsoft.com/office/drawing/2010/main");

        private readonly Dictionary<XElement, (WordPictureLayout Layout, PictureEditTarget? EditTarget)> _pictureLayouts = new();

        private sealed record PictureReference(string Id, double Width, double Height, string Alt, string Name, string Align,
            PictureEditTarget? EditTarget);
        private sealed record PictureEditTarget(XElement Run, XElement Extent, XElement? ShapeExtent, XElement Properties,
            XElement PictureProperties, XAttribute Embed, bool CanDelete);
        private sealed record PictureData(BrowserImage? Image, int Pixels, int JsonBytes);

        private void IndexPictures(MainDocumentPart main, bool includeDataUrls)
        {
            if (_limits != ProjectionLimits)
                return;

            var parts = main.Parts.Where(pair => pair.OpenXmlPart is ImagePart)
                .ToDictionary(pair => pair.RelationshipId, pair => (ImagePart)pair.OpenXmlPart, StringComparer.Ordinal);
            if (parts.Count == 0)
                return;

            var loaded = new Dictionary<string, PictureData?>(StringComparer.OrdinalIgnoreCase);
            var remainingInput = MaxPictureBytesInspected;
            var remainingResponse = MaxPictureResponseBytes;
            var remainingPixels = MaxTotalPicturePixels;
            var ranges = BlockRanges;
            for (var index = 0; index < _blocks.Length; index++)
            {
                if (!ranges[index].Isolated)
                    continue;

                foreach (var paragraph in PictureParagraphs(_blocks[index]))
                {
                    if (ReadPictureReference(paragraph) is not { } picture || !parts.TryGetValue(picture.Id, out var part))
                        continue;

                    var path = PartPath(part);
                    if (!loaded.TryGetValue(path, out var data))
                    {
                        data = ReadPictureData(part, path, includeDataUrls, ref remainingInput);
                        loaded.Add(path, data);
                    }

                    // Account for every occurrence, even when the image is shared in memory.
                    if (data is null || data.Pixels > remainingPixels)
                        continue;
                    var altLength = picture.EditTarget is null ? picture.Alt.Length : MaxPictureAltLength;
                    var nameLength = picture.EditTarget is null ? picture.Name.Length : MaxPictureNameLength;
                    var responseBytes = data.JsonBytes + (altLength + nameLength) * 6 + 256;
                    if (responseBytes > remainingResponse)
                        continue;

                    remainingResponse -= responseBytes;
                    remainingPixels -= data.Pixels;
                    _pictureLayouts.Add(paragraph, (new WordPictureLayout(data.Image, picture.Width, picture.Height,
                        picture.Alt, picture.Align, picture.EditTarget is not null, picture.Name,
                        picture.EditTarget?.CanDelete == true), picture.EditTarget));
                    if (_pictureLayouts.Count == MaxPictureCount)
                        return;
                }
            }
        }

        private WordPictureLayout? ReadPictureLayout(XElement block) =>
            _pictureLayouts.TryGetValue(block, out var picture) ? picture.Layout : null;

        private IEnumerable<XElement> PictureParagraphs(XElement block)
        {
            if (block.Name == W("p"))
                return [block];
            if (block.Name != W("tbl") || !PropertiesAllowDisplay(block, "tblPr", "tblStyle", _defaultTableStyleId, "table") ||
                block.Descendants().Any(node => node.Name == W("fldChar") || IsDeletionRangeStart(node)))
                return [];
            return NestedTableBlocks(block).Where(child => child.Name == W("p") &&
                !child.Ancestors().Any(IsExcludedDisplayContent));
        }

        private PictureReference? ReadPictureReference(XElement block)
        {
            if (!_displayableDefaults ||
                !StyleAllowsDisplay(_defaultCharacterStyleId, "character") || !ParagraphAllowsDisplay(block) ||
                ReadStandalonePictureRun(block) is not { } run ||
                !PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character") ||
                run.Element(W("drawing")) is not { } drawing)
                return null;

            var properties = block.Element(W("pPr"));
            var runProperties = run.Element(W("rPr"));
            if (properties?.Elements().Any(property => property.Name.Namespace != _word ||
                    !ParagraphProperties.Contains(property.Name.LocalName)) == true ||
                properties?.Elements().GroupBy(property => property.Name).Any(group => group.Count() > 1) == true ||
                properties?.Descendants().Any(node => node.Name.Namespace == _word &&
                    node.Name.LocalName is "pPrChange" or "rPrChange" or "ins" or "del" or "moveFrom" or "moveTo") == true ||
                runProperties?.Elements().Any(property => !IsSupportedRunProperty(property)) == true ||
                !IsSimpleValue(properties?.Element(W("pStyle"))) || !IsSimpleValue(properties?.Element(W("jc"))) ||
                !IsNumberingDisabled(properties) && (properties?.Element(W("numPr")) is not null || HasInheritedNumbering(properties)))
                return null;

            var strict = _word.NamespaceName == Strict;
            var wp = strict ? StrictWordDrawing : WordDrawing;
            var a = strict ? StrictDrawing : Drawing;
            var pic = strict ? StrictPicture : Picture;
            var r = strict ? StrictOfficeRelationships : OfficeRelationships;
            var alignment = ReadAlignment(properties, AttributeValue(properties?.Element(W("pStyle"))) ?? _defaultStyleId);
            if (alignment is null || !HasPictureChildren(drawing, wp + "inline") ||
                drawing.Element(wp + "inline") is not { } inline ||
                !HasPictureChildren(inline, wp + "extent", wp + "effectExtent", wp + "docPr", wp + "cNvGraphicFramePr", a + "graphic") ||
                inline.Element(wp + "docPr") is not { } docProperties || !PictureIsVisible(docProperties) ||
                inline.Element(wp + "extent") is not { } extent ||
                !TryReadPicturePoints(extent, "cx", out var width) || !TryReadPicturePoints(extent, "cy", out var height) ||
                inline.Element(a + "graphic") is not { } graphic || !HasPictureChildren(graphic, a + "graphicData") ||
                graphic.Element(a + "graphicData") is not { } data || (string?)data.Attribute("uri") != pic.NamespaceName ||
                !HasPictureChildren(data, pic + "pic") || data.Element(pic + "pic") is not { } picture ||
                !HasPictureChildren(picture, pic + "nvPicPr", pic + "blipFill", pic + "spPr") ||
                picture.Element(pic + "nvPicPr") is not { } nonVisual ||
                !HasPictureChildren(nonVisual, pic + "cNvPr", pic + "cNvPicPr") ||
                nonVisual.Element(pic + "cNvPr") is not { } pictureProperties || !PictureIsVisible(pictureProperties))
                return null;

            if (picture.Element(pic + "blipFill") is not { } fill ||
                !HasPictureChildren(fill, a + "blip", a + "srcRect", a + "stretch") ||
                fill.Element(a + "srcRect") is { } crop && !IsEmptyPictureElement(crop) ||
                fill.Element(a + "stretch") is not { } stretch || !HasPictureChildren(stretch, a + "fillRect") ||
                stretch.Element(a + "fillRect") is { } fillRect && !IsEmptyPictureElement(fillRect) ||
                fill.Element(a + "blip") is not { } blip || !HasPictureChildren(blip, a + "extLst") ||
                blip.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != r + "embed" && attribute.Name != "cstate") ||
                blip.Element(a + "extLst") is { } extensions && !IsPictureDpiExtension(extensions, a) ||
                blip.Attribute(r + "embed") is not { Value.Length: > 0 } embed)
                return null;

            var alt = ((string?)docProperties.Attribute("descr") ?? (string?)docProperties.Attribute("title") ?? "").Trim();
            var name = (string?)docProperties.Attribute("name") ?? "";
            return new PictureReference(embed.Value, width, height, LimitPictureText(alt, MaxPictureAltLength),
                LimitPictureText(name, MaxPictureNameLength), alignment,
                ReadPictureEditTarget(block, run, inline, picture, extent, docProperties, pictureProperties, embed, wp, a, pic));
        }

        private static string LimitPictureText(string value, int limit) =>
            value.Length <= limit ? value : value[..(char.IsHighSurrogate(value[limit - 1]) ? limit - 1 : limit)];

        private PictureEditTarget? ReadPictureEditTarget(XElement paragraph, XElement run, XElement inline, XElement picture,
            XElement extent, XElement properties, XElement pictureProperties, XAttribute embed,
            XNamespace wp, XNamespace a, XNamespace pic)
        {
            if (_locked || _trackChanges || paragraph.Descendants().Any(PreventsTableLayout) ||
                !HasPictureChildren(extent) || !HasPictureChildren(properties) || paragraph.Elements(W("r")).Any(run =>
                    !PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character")) ||
                !HasPlainParagraphProperties(paragraph, paragraph.Element(W("pPr"))) ||
                inline.Descendants().Any(node => (node.Name == a + "graphicFrameLocks" || node.Name == a + "picLocks") &&
                    (node.Attribute("noResize") is { } noResize && !IsOff(noResize.Value) ||
                     node.Attribute("noSelect") is { } noSelect && !IsOff(noSelect.Value))) ||
                inline.Element(wp + "effectExtent") is { } effect &&
                    (!HasPictureChildren(effect) || effect.Attributes().Any(attribute =>
                        !attribute.IsNamespaceDeclaration && attribute.Value != "0")) ||
                picture.Element(pic + "spPr") is not { } shape || !HasPictureChildren(shape, a + "xfrm", a + "prstGeom") ||
                shape.Element(a + "prstGeom") is not { } geometry || (string?)geometry.Attribute("prst") != "rect" ||
                !HasPictureChildren(geometry, a + "avLst") ||
                geometry.Element(a + "avLst") is { } adjustments && !IsEmptyPictureElement(adjustments))
                return null;

            var canDelete = paragraph.Parent == _body && HasPictureChildren(pictureProperties) &&
                inline.DescendantsAndSelf().Attributes().All(attribute =>
                    attribute.Name.Namespace != embed.Name.Namespace || attribute == embed);
            var transform = shape.Element(a + "xfrm");
            if (transform is null)
                return new(run, extent, null, properties, pictureProperties, embed, canDelete);
            if (transform.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                !HasPictureChildren(transform, a + "off", a + "ext") ||
                transform.Element(a + "off") is not { } offset || !HasPictureChildren(offset) ||
                (string?)offset.Attribute("x") != "0" || (string?)offset.Attribute("y") != "0" ||
                transform.Element(a + "ext") is not { } shapeExtent || !HasPictureChildren(shapeExtent) ||
                (string?)shapeExtent.Attribute("cx") != (string?)extent.Attribute("cx") ||
                (string?)shapeExtent.Attribute("cy") != (string?)extent.Attribute("cy"))
                return null;

            return new(run, extent, shapeExtent, properties, pictureProperties, embed, canDelete);
        }

        private XElement? ReadStandalonePictureRun(XElement paragraph)
        {
            if (HasOtherNodes(paragraph))
                return null;
            XElement? pictureRun = null;
            foreach (var child in paragraph.Elements())
            {
                if (child.Name == W("pPr"))
                    continue;
                if (child.Name != W("r") || !HasPictureChildren(child, W("rPr"), W("drawing")))
                    return null;
                if (child.Element(W("drawing")) is null)
                    continue;
                if (pictureRun is not null)
                    return null;
                pictureRun = child;
            }
            return pictureRun;
        }

        private static bool HasPictureChildren(XElement element, params XName[] names) =>
            !HasOtherNodes(element) && element.Elements().All(child => names.Contains(child.Name)) &&
            element.Elements().GroupBy(child => child.Name).All(group => group.Count() == 1);

        private static bool IsEmptyPictureElement(XElement element) =>
            !element.HasElements && !HasOtherNodes(element) && element.Attributes().All(attribute => attribute.IsNamespaceDeclaration);

        private static bool PictureIsVisible(XElement properties) =>
            properties.Attribute("hidden") is not { } hidden || IsOff(hidden.Value);

        private static bool IsPictureDpiExtension(XElement extensions, XNamespace drawing) =>
            HasPictureChildren(extensions, drawing + "ext") &&
            extensions.Element(drawing + "ext") is { } extension && HasPictureChildren(extension, LocalDpi) &&
            extension.Element(LocalDpi) is { HasElements: false } dpi && !HasOtherNodes(dpi);

        private static bool TryReadPicturePoints(XElement extent, string attribute, out double points)
        {
            points = 0;
            if (!int.TryParse((string?)extent.Attribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out var emus) ||
                emus <= 0 || emus > MaxPicturePoints * EmusPerPoint)
                return false;
            points = (double)emus / EmusPerPoint;
            return true;
        }

        private PictureData? ReadPictureData(ImagePart part, string path, bool includeDataUrl, ref int remainingInput)
        {
            var contentType = part.ContentType;
            if (contentType is not ("image/png" or "image/jpeg") || !_zip.Contains(path))
                return null;
            var length = _zip.PartLength(path);
            if (length <= 0 || length > MaxPictureBytes || length > remainingInput)
                return null;
            remainingInput -= (int)length;
            var base64Length = BrowserImage.Base64Length((int)length);
            byte[] bytes;
            try
            {
                // RawOfficeZip already checked the expanded ZIP entry length for this part.
                _budget.Charge(length + 512);
                using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
                bytes = new byte[(int)length];
                stream.ReadExactly(bytes);
                if (stream.ReadByte() != -1)
                    return null;
            }
            catch (Exception error) when (error is InvalidDataException or IOException)
            {
                return null;
            }

            var size = contentType == "image/png" ? BrowserImage.ReadPngSize(bytes) : BrowserImage.ReadJpegSize(bytes);
            if (size is not { } dimensions)
                return null;
            // Preserve the same display budget for imported documents, object edits and replacements.
            // Count the equivalent inline JSON size without encoding or allocating a base64 string.
            var inlineSize = "data:;base64,".Length + contentType.Length + base64Length + CountBase64PlusSigns(bytes) * 5;
            return new PictureData(includeDataUrl ? new BrowserImage(bytes, contentType) : null,
                dimensions.Width * dimensions.Height, inlineSize);
        }

        private static int CountBase64PlusSigns(ReadOnlySpan<byte> bytes)
        {
            // '+' is alphabet index 62. The padded tail can produce it only in its first two sextets.
            const int plus = 62;
            var count = 0;
            while (bytes.Length >= 3)
            {
                var group = (bytes[0] << 16) | (bytes[1] << 8) | bytes[2];
                count += (group >> 18) == plus ? 1 : 0;
                count += ((group >> 12) & 63) == plus ? 1 : 0;
                count += ((group >> 6) & 63) == plus ? 1 : 0;
                count += (group & 63) == plus ? 1 : 0;
                bytes = bytes[3..];
            }
            if (!bytes.IsEmpty && (bytes[0] >> 2) == plus)
                count++;
            if (bytes.Length == 2 && (((bytes[0] & 3) << 4) | (bytes[1] >> 4)) == plus)
                count++;
            return count;
        }
    }
}
