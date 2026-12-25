using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private void RotateObject(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0 and { } shapeId, Rotation: >= 0 and <= 360 and { } degrees,
                    X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send a shape and a clockwise angle from 0 to 360 degrees.");

            const string error = "Choose an unlocked top-level simple shape or embedded picture to rotate.";
            var shape = FindUnlockedTopLevelObject(slide, shapeId);
            if (shape is null || shape.Name != P + "sp" && shape.Name != P + "pic")
                throw new InvalidDataException(error);

            var formatting = ShapeLayout(slide, shape, grouped: false);
            if (formatting.Bounds is null)
                throw new InvalidDataException(error);

            _remainingArtwork = MaxArtwork;
            var incomplete = false;
            if (ReadDrawing(slide, shape, formatting, project: true, grouped: false, includeTextInsets: false,
                    out _, ref incomplete)?.CanRotate != true)
                throw new InvalidDataException(error);

            var transform = ObjectTransform(shape, isTable: false)!;
            var rotation = (int)Math.Round(degrees * 60_000, MidpointRounding.AwayFromZero) % GeometryFullTurn;
            if ((Number(transform, "rot") ?? 0) != rotation)
            {
                transform.SetAttributeValue("rot", rotation);
                MarkChanged(slide.Path);
            }
        }

        private bool CanRotateDrawing(Slide slide, XElement shape, BrowserSlideDrawing drawing)
        {
            if (_locked || (shape.Name != P + "sp" && shape.Name != P + "pic") ||
                !IsUnlockedTopLevelObject(slide, shape) || OnlyElement(shape, P + "spPr") is not { } properties ||
                ObjectTransform(shape, isTable: false) is not { } transform || !HasValidOrientation(transform) ||
                ReadBounds(transform) is null || properties.Element(A + "custGeom") is not null ||
                properties.Elements(A + "prstGeom").Skip(1).Any() || properties.Element(A + "scene3d") is not null ||
                properties.Element(A + "sp3d") is not null || properties.Element(A + "extLst")?.HasElements == true)
                return false;

            if (shape.Name == P + "pic")
                return drawing.Image is not null && CanRotatePicture(shape, properties);

            var fillReference = shape.Element(P + "style")?.Element(A + "fillRef");
            var fill = FindFill(properties) ?? ThemeStyle(slide, fillReference, "fillStyleLst");
            return drawing.Geometry is { } geometry && geometry != "line" &&
                !geometry.StartsWith("bentConnector", StringComparison.Ordinal) &&
                !geometry.StartsWith("curvedConnector", StringComparison.Ordinal) &&
                (fill?.Name != A + "gradFill" || (string?)fill?.Attribute("rotWithShape") is not ("0" or "false" or "off"));
        }

        private bool CanRotatePicture(XElement picture, XElement properties)
        {
            if (ReadEmbeddedPictureReference(picture) is not { Parent: { } blip } || blip.Attribute(R + "link") is not null ||
                blip.Descendants(A + "ext").SelectMany(extension => extension.Elements()).Any(element => element.Name != PictureLocalDpi) ||
                properties.Element(A + "prstGeom") is { } preset && ((string?)preset.Attribute("prst") != "rect" ||
                    !TryReadPresetAdjustments(preset, [], [])) ||
                properties.Element(A + "ln") is not null || FindFill(properties) is not null ||
                properties.Element(A + "effectLst")?.HasElements == true || properties.Element(A + "effectDag") is not null)
                return false;

            var fill = picture.Element(P + "blipFill")!;
            var stretch = fill.Element(A + "stretch")!;
            return stretch.Elements().All(element => element.Name == A + "fillRect" && element.Attributes()
                .All(attribute => attribute.IsNamespaceDeclaration || attribute.Value is "0" or "0%"));
        }
    }
}
