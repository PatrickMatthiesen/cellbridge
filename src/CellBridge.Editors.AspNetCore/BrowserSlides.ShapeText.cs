using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideTextBoxEdit(string? Anchor = null, bool? Wrap = null,
    double? Left = null, double? Top = null, double? Right = null, double? Bottom = null);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private (bool CanAddText, XElement? BodyProperties) ShapeTextEdits(XElement shape, ShapeFormatting formatting,
            bool groupLocked)
        {
            if (_locked || groupLocked || shape.Name != P + "sp" || Placeholder(shape) is not null ||
                formatting.Bounds is not { Width: > 0, Height: > 0 } || !HasValidOrientation(formatting.Transform) ||
                !TryReadObjectLocks(shape, out var locks) || HasObjectLock(locks, "noTextEdit") ||
                OnlyElement(shape, P + "spPr") is not { } shapeProperties ||
                shapeProperties.Elements(A + "prstGeom").Any(preset => (string?)preset.Attribute("prst") is { } name &&
                    (name is "line" or "lineInv" || name.Contains("Connector", StringComparison.Ordinal))))
                return default;

            if (shape.Element(P + "txBody") is null)
                return (true, null);

            if (OnlyElement(shape, P + "txBody") is not { } body ||
                OnlyElement(body, A + "bodyPr") is not { } properties || !IsOrdinaryTextBox(properties) ||
                body.Elements().Any(child => child.Name != A + "bodyPr" && child.Name != A + "lstStyle" && child.Name != A + "p") ||
                body.Elements(A + "lstStyle").Skip(1).Any())
                return default;

            var paragraphs = body.Elements(A + "p");
            if (paragraphs.FirstOrDefault() is not { } first ||
                paragraphs.Any(paragraph => !CanEditParagraph(paragraph, allowBreaks: true)))
                return default;

            var canAddText = !paragraphs.Skip(1).Any() && ReadParagraphText(first, null) == 0;
            return (canAddText, HasTextContent(shape, body) ? properties : null);
        }

        private bool IsOrdinaryTextBox(XElement properties) =>
            (string?)properties.Attribute("vert") is null or "horz" &&
            (string?)properties.Attribute("fromWordArt") is null or "0" or "false" &&
            (properties.Attribute("numCol") is null || Number(properties, "numCol") == 1) &&
            (properties.Attribute("rot") is null || Number(properties, "rot") == 0) &&
            (properties.Element(A + "prstTxWarp") is null ||
                (string?)OnlyElement(properties, A + "prstTxWarp")?.Attribute("prst") == "textNoShape") &&
            (string?)properties.Attribute("wrap") is null or "none" or "square" &&
            IsTextAnchor((string?)properties.Attribute("anchor")) &&
            new[] { "lIns", "tIns", "rIns", "bIns" }.All(name => properties.Attribute(name) is null || Number(properties, name) is not null);

        private static bool IsTextAnchor(string? anchor) => anchor is null or "t" or "ctr" or "b" or "just" or "dist";

        private void EditShapeText(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not
                {
                    Shape: > 0, X: null, Y: null, Width: null, Height: null, Type: null, Data: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null, ChartPoint: null,
                    ChartLabel: null, SlideId: null, TableFormat: null, LineStyle: null, CornerRadius: null,
                    Rotation: null, ExtraProperties: null or { Count: 0 }
                } || (edit.Kind == "shapeText" ? edit.Text is null || edit.TextBox is not null :
                    edit.TextBox is null || edit.Text is not null))
                throw new InvalidDataException("Send a slide, a shape, and either initial text or text box properties.");

            var shape = FindSlideObject(slide, edit.Shape);
            if (shape is null || EditableShapeLayout(slide, shape) is not { } formatting)
                throw new InvalidDataException("Choose an editable shape on this slide.");

            var (canAddText, bodyProperties) = ShapeTextEdits(shape, formatting, groupLocked: false);
            if (edit.Kind == "shapeText")
            {
                if (!canAddText)
                    throw new InvalidDataException("Choose an editable shape with no text.");
                AddShapeText(shape, edit.Text!);
            }
            else
            {
                if (bodyProperties is null)
                    throw new InvalidDataException("Choose a shape with editable text box properties.");
                if (!SetTextBoxProperties(bodyProperties, edit.TextBox!))
                    return;
            }
            MarkChanged(slide.Path);
        }

        private void AddShapeText(XElement shape, string text)
        {
            if (text.Length is 0 or > MaxParagraphText)
                throw new InvalidDataException("Enter 1 to 32,767 characters of shape text.");
            VerifyTextCharacters(text);
            text = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
            if (text.AsSpan().Count('\n') > MaxParagraphBreaks)
                throw new InvalidDataException("Use at most 256 line breaks in shape text.");

            var body = shape.Element(P + "txBody");
            if (body is null)
            {
                body = new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p"));
                InsertBeforeOrAppend(shape, body, shape.Element(P + "extLst"));
            }
            ReplaceParagraphText(body.Element(A + "p")!, text);
        }

        private bool SetTextBoxProperties(XElement properties, BrowserSlideTextBoxEdit edit)
        {
            if (!IsTextAnchor(edit.Anchor) || edit == new BrowserSlideTextBoxEdit())
                throw new InvalidDataException("Choose a supported text box alignment, wrap setting, or inset.");

            var changed = edit.Anchor is { } anchor && SetAttribute(properties, "anchor", anchor);
            changed |= edit.Wrap is { } wrap && SetAttribute(properties, "wrap", wrap ? "square" : "none");
            changed |= SetInset("lIns", edit.Left);
            changed |= SetInset("tIns", edit.Top);
            changed |= SetInset("rIns", edit.Right);
            changed |= SetInset("bIns", edit.Bottom);
            return changed;

            bool SetInset(string name, double? points)
            {
                if (points is null)
                    return false;
                var emu = Math.Round(points.Value * EmuPerPoint, MidpointRounding.AwayFromZero);
                if (!double.IsFinite(emu) || emu is < int.MinValue or > int.MaxValue)
                    throw new InvalidDataException("Choose text box insets within the PowerPoint coordinate range.");
                return SetAttribute(properties, name, ((int)emu).ToString(CultureInfo.InvariantCulture));
            }
        }
    }
}
