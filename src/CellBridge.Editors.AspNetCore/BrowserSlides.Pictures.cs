using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int MaxPictureAltText = 1_000;
        private const int CropScale = 100_000;
        private const string PictureEditError = "Choose an editable top-level embedded PNG or JPEG picture.";
        private const string LocalDpiExtension = "{28A0092B-C50C-407E-A947-70E740481C1C}";
        private const string CreationIdExtension = "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}";

        private sealed record EditablePicture(XElement Identity, XElement Fill, XAttribute Embed,
            XElement Relationship, string ImagePath, bool SharedPart);
        private sealed record PictureMediaUse(bool ImageOnly, bool Shared);

        private static readonly string[] CropSides = ["l", "t", "r", "b"];
        private Dictionary<string, PictureMediaUse>? _pictureMediaUses;
        private readonly Dictionary<Slide, Dictionary<string, XElement>> _pictureRelationships = [];

        private void EditPicture(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0, X: null, Y: null, Width: null, Height: null, Type: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null, ChartPoint: null,
                    SlideId: null, CornerRadius: null, Rotation: null, TableFormat: null, ChartLabel: null,
                    LineStyle: null, TextBox: null, ChartSeries: null, ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send a slide, a picture, and the value for one picture edit.");

            var shape = FindSlideObject(slide, edit.Shape);
            if (shape is null || ReadEditablePicture(slide, shape) is not { } picture)
                throw new InvalidDataException(PictureEditError);

            var changed = edit switch
            {
                { Kind: "pictureCrop", Crop: { } crop, Text: null, Data: null } => SetPictureCrop(picture, crop),
                { Kind: "pictureAlt", Crop: null, Text: { } text, Data: null } => SetPictureAltText(picture, text),
                { Kind: "replaceImage", Crop: null, Text: null, Data: { } data } => ReplacePicture(slide, picture, data),
                _ => throw new InvalidDataException("Send all four crop sides, alt text, or replacement image data.")
            };
            if (changed)
                MarkChanged(slide.Path);
        }

        private EditablePicture? ReadEditablePicture(Slide slide, XElement shape)
        {
            if (_locked || P.NamespaceName != Transitional + "presentationml/2006/main" || shape.Name != P + "pic" ||
                shape.Parent != slide.Tree || !TryReadObjectLocks(shape, out _) ||
                !IsValidFlip((string?)slide.Tree.Document?.Root?.Attribute("show")) ||
                (string?)slide.Tree.Document?.Root?.Attribute("show") is "0" or "false" ||
                ShapeProperties(shape) is not { } identity || Id(identity) is 0 or > int.MaxValue ||
                slide.AmbiguousIds.Contains(Id(identity)) || (string?)identity.Attribute("descr") is { Length: > MaxPictureAltText } ||
                !OnlyAttributes(shape) || shape.DescendantNodes().OfType<XText>().Any(node => !string.IsNullOrWhiteSpace(node.Value)) ||
                shape.Elements().ToArray() is not [var nonVisual, var fill, var properties] ||
                !HasEditablePictureIdentity(slide, shape, nonVisual, identity) || !HasEditablePictureGeometry(properties) ||
                ReadPictureFill(fill) is not { Parent: { } blip } embed ||
                EmbeddedImagePart(slide, embed.Value) is not { } image ||
                ReadImage(slide, blip) is null || !_editablePictureImages.Contains(image))
                return null;

            var imagePath = PartPath(image);
            if (_zip.Contains(RelationshipsPath(imagePath)))
                return null;

            try
            {
                var mediaPath = Uri.UnescapeDataString(imagePath);
                var use = PictureMediaUses()?.GetValueOrDefault(mediaPath);
                if (use is not { ImageOnly: true })
                    return null;
                var relationship = PictureRelationships(slide).GetValueOrDefault(embed.Value);
                if (relationship is null || (string?)relationship.Attribute("Type") != R.NamespaceName + "/image" ||
                    !string.Equals(Uri.UnescapeDataString(SlidePartPath(ResolveSlideRelationship(slide.Path, relationship))),
                        mediaPath, StringComparison.OrdinalIgnoreCase))
                    return null;
                return new EditablePicture(identity, fill, embed, relationship, imagePath, use.Shared);
            }
            catch (Exception error) when (error is InvalidDataException or XmlException or UriFormatException or OpenXmlPackageException)
            {
                return null;
            }
        }

        private Dictionary<string, PictureMediaUse>? PictureMediaUses()
        {
            if (!_checkedSeparationRelationships)
            {
                _checkedSeparationRelationships = true;
                _separationRelationships = ReadSeparationRelationships();
            }

            var imageType = R.NamespaceName + "/image";
            return _pictureMediaUses ??= _separationRelationships?
                .Where(link => link.Target is not null)
                .GroupBy(link => link.Target!, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => new PictureMediaUse(
                    group.All(link => !link.HasFragment && link.Type == imageType), group.Skip(1).Any()),
                    StringComparer.OrdinalIgnoreCase);
        }

        private Dictionary<string, XElement> PictureRelationships(Slide slide)
        {
            if (!_pictureRelationships.TryGetValue(slide, out var relationships))
            {
                var root = RelationshipRoot(RelationshipsPath(slide.Path));
                relationships = root?.Elements(Relationships + "Relationship")
                    .ToDictionary(element => (string)element.Attribute("Id")!, StringComparer.Ordinal) ?? [];
                _pictureRelationships.Add(slide, relationships);
            }
            return relationships;
        }

        private bool HasEditablePictureIdentity(Slide slide, XElement shape, XElement nonVisual, XElement identity)
        {
            var click = identity.Element(A + "hlinkClick");
            if (nonVisual.Name != P + "nvPicPr" || !OnlyAttributes(nonVisual) ||
                nonVisual.Elements().ToArray() is not [var name, var drawing, var application] || name != identity ||
                !OnlyAttributes(identity, "id", "name", "descr", "title", "hidden") ||
                identity.Attribute("name") is null ||
                click is not null && ReadObjectHyperlink(slide, shape)?.Click != click ||
                !HasPictureExtension(identity.Elements().Where(child => child != click), Drawing2014 + "creationId", CreationIdExtension, "id",
                    value => Guid.TryParseExact(value, "B", out _)) ||
                drawing.Name != P + "cNvPicPr" || !OnlyAttributes(drawing, "preferRelativeResize") ||
                !IsValidFlip((string?)drawing.Attribute("preferRelativeResize")) ||
                application.Name != P + "nvPr" || application.HasElements || !OnlyAttributes(application))
                return false;

            return drawing.Elements().ToArray() switch
            {
                [] => true,
                [var locks] => locks.Name == A + "picLocks" && !locks.HasElements &&
                    OnlyAttributes(locks, "noGrp", "noSelect", "noRot", "noChangeAspect", "noMove", "noResize",
                        "noEditPoints", "noAdjustHandles", "noChangeArrowheads", "noChangeShapeType", "noCrop") &&
                    locks.Attributes().All(attribute => attribute.IsNamespaceDeclaration || IsOff(attribute.Value) ||
                        attribute.Name == "noChangeAspect" && IsValidFlip(attribute.Value)),
                _ => false
            };
        }

        private bool HasPictureExtension(IEnumerable<XElement> children, XName kind, string uri, string attribute, Func<string?, bool> valid)
        {
            return children.ToArray() switch
            {
                [] => true,
                [var list] => list.Name == A + "extLst" && OnlyAttributes(list) &&
                    list.Elements().ToArray() is [var extension] && extension.Name == A + "ext" &&
                    OnlyAttributes(extension, "uri") &&
                    string.Equals((string?)extension.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase) &&
                    extension.Elements().ToArray() is [var value] && value.Name == kind && !value.HasElements &&
                    OnlyAttributes(value, attribute) && valid((string?)value.Attribute(attribute)),
                _ => false
            };
        }

        private bool HasEditablePictureGeometry(XElement properties)
        {
            if (properties.Name != P + "spPr" || !OnlyAttributes(properties, "bwMode") ||
                (string?)properties.Attribute("bwMode") is not (null or "auto"))
                return false;
            var children = properties.Elements().ToArray();
            if (children is not [var transform, var geometry, ..] || children.Length > 3 ||
                children.Length == 3 && (children[2].Name != A + "effectLst" ||
                    children[2].HasElements || !OnlyAttributes(children[2])) ||
                transform.Name != A + "xfrm" || !OnlyAttributes(transform, "rot", "flipH", "flipV") ||
                !HasValidOrientation(transform) || ReadBounds(transform) is null ||
                transform.Elements().ToArray() is not [var offset, var extent] ||
                offset.Name != A + "off" || offset.HasElements || !OnlyAttributes(offset, "x", "y") ||
                extent.Name != A + "ext" || extent.HasElements || !OnlyAttributes(extent, "cx", "cy") ||
                geometry.Name != A + "prstGeom" || !OnlyAttributes(geometry, "prst") || (string?)geometry.Attribute("prst") != "rect")
                return false;
            return geometry.Elements().ToArray() switch
            {
                [] => true,
                [var list] => list.Name == A + "avLst" && !list.HasElements && OnlyAttributes(list),
                _ => false
            };
        }

        private XAttribute? ReadPictureFill(XElement fill)
        {
            if (fill.Name != P + "blipFill" || !OnlyAttributes(fill, "dpi", "rotWithShape") ||
                (string?)fill.Attribute("dpi") is not (null or "0") ||
                (string?)fill.Attribute("rotWithShape") is not (null or "1" or "true"))
                return null;
            var children = fill.Elements().ToArray();
            if (children is not [var blip, .., var stretch] || children.Length > 3 ||
                blip.Name != A + "blip" || !OnlyAttributes(blip, R + "embed", "cstate") ||
                (string?)blip.Attribute("cstate") is not (null or "email" or "screen" or "print" or "hqprint" or "none") ||
                !HasPictureExtension(blip.Elements(), PictureLocalDpi, LocalDpiExtension, "val",
                    value => value is not null && IsValidFlip(value)) ||
                stretch.Name != A + "stretch" || !OnlyAttributes(stretch) || !HasSimplePictureStretch(stretch))
                return null;

            if (children.Length == 3 && (children[1].Name != A + "srcRect" || !IsPictureRectangle(children[1], zeroOnly: false)))
                return null;
            return blip.Attribute(R + "embed");
        }

        private bool HasSimplePictureStretch(XElement stretch) => stretch.Elements().ToArray() switch
        {
            [] => true,
            [var rectangle] => rectangle.Name == A + "fillRect" && IsPictureRectangle(rectangle, zeroOnly: true),
            _ => false
        };

        private static bool IsPictureRectangle(XElement rectangle, bool zeroOnly)
        {
            if (rectangle.HasElements || rectangle.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    (attribute.Name.Namespace != XNamespace.None || !CropSides.Contains(attribute.Name.LocalName) ||
                    Number(rectangle, attribute.Name.LocalName) is not (>= -CropScale and <= CropScale))))
                return false;
            var values = CropSides.Select(side => Number(rectangle, side) ?? 0).ToArray();
            return zeroOnly ? values.All(value => value == 0) : HasVisibleCrop(values);
        }

        private static bool HasVisibleCrop(int[] values) =>
            values.All(value => value < CropScale) &&
            values[0] + values[2] < CropScale && values[1] + values[3] < CropScale;

        private bool SetPictureCrop(EditablePicture picture, BrowserSlideCrop crop)
        {
            double[] fractions = [crop.Left, crop.Top, crop.Right, crop.Bottom];
            const string error = "Use finite crop fractions from -1 to 1 that leave part of the picture visible.";
            if (fractions.Any(value => !(value is >= -1 and <= 1)))
                throw new InvalidDataException(error);
            var values = fractions.Select(value => (int)Math.Round(value * CropScale, MidpointRounding.AwayFromZero)).ToArray();
            if (!HasVisibleCrop(values))
                throw new InvalidDataException(error);

            var current = picture.Fill.Element(A + "srcRect");
            if (values.All(value => value == 0))
            {
                current?.Remove();
                return current is not null;
            }
            if (current is not null && CropSides.Select(side => Number(current, side) ?? 0).SequenceEqual(values))
                return false;

            var updated = new XElement(A + "srcRect", CropSides.Zip(values, (side, value) => new XAttribute(side, value)));
            if (current is null)
                picture.Embed.Parent!.AddAfterSelf(updated);
            else
                current.ReplaceWith(updated);
            return true;
        }

        private static bool SetPictureAltText(EditablePicture picture, string text)
        {
            if (text.Length > MaxPictureAltText)
                throw new InvalidDataException("Use at most 1,000 characters for picture alt text.");
            VerifyTextCharacters(text);
            var description = text.Length == 0 ? null : text;
            if ((string?)picture.Identity.Attribute("descr") == description)
                return false;
            picture.Identity.SetAttributeValue("descr", description);
            return true;
        }

        private bool ReplacePicture(Slide slide, EditablePicture picture, string data)
        {
            var (bytes, extension, contentType, _, _) = BrowserImage.DecodeBase64(data, MaxObjectImageBytes, _budget,
                "Use a base64-encoded PNG or JPEG up to 2 MiB and 16,777,216 pixels.");
            CheckPictureBudget(bytes.Length, picture.Embed);
            var index = 1;
            string path;
            do
                path = NextPart("media/image", ref index, extension);
            while (_pictureMediaUses!.ContainsKey(Uri.UnescapeDataString(path)));

            // Some legacy markup uses image relationship IDs in unqualified attributes.
            var sharedRelationship = HasOtherPictureEmbedUse(slide, picture.Embed.Value, picture.Embed);
            if (sharedRelationship)
            {
                var id = AddRelationship(slide.Path, path, "image");
                if (HasOtherPictureEmbedUse(slide, id))
                    throw new InvalidDataException("The slide already refers to the replacement image relationship.");
                picture.Embed.Value = id;
            }
            else
            {
                var target = SlidePartUri(slide.Path).MakeRelativeUri(SlidePartUri(path)).OriginalString;
                picture.Relationship.SetAttributeValue("Target", target);
                MarkChanged(RelationshipsPath(slide.Path));
                if (!picture.SharedPart)
                {
                    _removedSlideParts.Add(picture.ImagePath);
                    _types.Elements(ContentTypes + "Override").Where(element =>
                        (string?)element.Attribute("PartName") is { } partName &&
                        string.Equals(Uri.UnescapeDataString(partName), "/" + Uri.UnescapeDataString(picture.ImagePath),
                            StringComparison.OrdinalIgnoreCase)).Remove();
                }
            }

            AddContentType(path, contentType);
            _addedObjectMedia = (path, bytes);
            return sharedRelationship;
        }

        // Never allow an inserted or larger picture to push another visible picture out of the preview.
        // Count each image part once, including a replaced image if a second picture still uses it.
        private void CheckPictureBudget(int length, XAttribute? replacing = null)
        {
            var remaining = MaxProjectedImages - length;
            var counted = new HashSet<ImagePart>();
            foreach (var slide in _slides)
            foreach (var picture in slide.Tree.Descendants(P + "pic"))
            {
                var embed = picture.Element(P + "blipFill")?.Element(A + "blip")?.Attribute(R + "embed");
                if (embed is null || embed == replacing || IsHidden(picture) || picture.Ancestors(P + "grpSp").Any(IsHidden) ||
                    EmbeddedImagePart(slide, embed.Value) is not { } image || !counted.Add(image) ||
                    !IsPreviewImage(image.ContentType))
                    continue;
                var size = _zip.PartLength(PartPath(image));
                if (size > MaxProjectedImages)
                    continue;
                remaining -= size;
                if (remaining < 0)
                    throw new InvalidDataException("Choose a smaller picture. Visible pictures can use up to 8 MiB in total.");
            }
        }

        private static bool IsPreviewImage(string contentType) =>
            contentType is "image/png" or "image/jpeg" or "image/gif" or "image/webp" or "image/bmp";

        private static bool HasOtherPictureEmbedUse(Slide slide, string id, XAttribute? original = null) =>
            slide.Tree.Document!.Descendants().Attributes().Any(attribute =>
                attribute != original && !attribute.IsNamespaceDeclaration && attribute.Value.Trim() == id);
    }
}
