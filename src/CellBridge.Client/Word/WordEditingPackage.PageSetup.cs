using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

[JsonNumberHandling(JsonNumberHandling.Strict)]
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record WordPageSetup([property: JsonRequired] double Width, [property: JsonRequired] double Height,
    [property: JsonRequired] double Top, [property: JsonRequired] double Right,
    [property: JsonRequired] double Bottom, [property: JsonRequired] double Left,
    string? HeaderText = null, string? FooterText = null,
    double? HeaderDistance = null, double? FooterDistance = null, bool? DifferentFirstPage = null,
    string? FooterPageNumbering = null, string? FirstHeaderText = null, string? FirstFooterText = null)
{
    internal const double MinSize = 144;
    internal const double MaxSize = 1584;
    internal const double MaxMarginFraction = .4;
    internal const double DefaultStoryDistance = 36;
    internal const int MaxStoryTextLength = 512;
    internal static readonly WordPageSetup Default = new(612, 792, 72, 72, 72, 72);

    internal bool IsWithinBounds() =>
        Width is >= MinSize and <= MaxSize && Height is >= MinSize and <= MaxSize &&
        Top >= 0 && Top <= Height * MaxMarginFraction && Bottom >= 0 && Bottom <= Height * MaxMarginFraction &&
        Right >= 0 && Right <= Width * MaxMarginFraction && Left >= 0 && Left <= Width * MaxMarginFraction;

    // OOXML stores page measurements as whole twentieths of a point.
    internal WordPageSetup RoundedDimensions() =>
        new(Round(Width), Round(Height), Round(Top), Round(Right), Round(Bottom), Round(Left),
            HeaderDistance: HeaderDistance is { } header ? Round(header) : null,
            FooterDistance: FooterDistance is { } footer ? Round(footer) : null);

    private bool HasValidStoryDistances() => IsValidDistance(HeaderDistance) && IsValidDistance(FooterDistance);

    private bool IsValidDistance(double? points) => points is null || points >= 0 && points <= Height * MaxMarginFraction;

    internal bool HasValidDimensions()
    {
        if (!IsWithinBounds() || !HasValidStoryDistances())
            return false;
        var rounded = RoundedDimensions();
        return rounded.IsWithinBounds() && rounded.HasValidStoryDistances();
    }

    internal bool HasValidStoryText() => WordEditingPackage.IsValidPageStoryText(HeaderText) &&
        WordEditingPackage.IsValidPageStoryText(FooterText) && WordEditingPackage.IsValidPageStoryText(FirstHeaderText) &&
        WordEditingPackage.IsValidPageStoryText(FirstFooterText);

    internal bool HasValidFooterPageNumbering() => FooterPageNumbering is null or "none" or "page" or "pageOfTotal";

    internal bool IsValid() => HasValidDimensions() && HasValidStoryText() && HasValidFooterPageNumbering();

    internal static int Twips(double points) => (int)Math.Round(points * 20, MidpointRounding.AwayFromZero);

    private static double Round(double points) => Twips(points) / 20d;
}

internal static partial class WordEditingPackage
{
    internal static MemoryStream EditPageSetup(Stream input, WordPageSetup edit) =>
        WithProjectionDocument(input, document => document.EditPageSetup(edit));

    private sealed partial class Document
    {
        private readonly bool _specialPageSettings;
        private readonly bool _evenAndOddHeaders;

        private bool IsSpecialPageSetting(XElement element) => element.Name.Namespace == _word &&
            (element.Name.LocalName is "mirrorMargins" or "gutterAtTop" or "printTwoOnOne" or
                "bookFoldPrinting" or "bookFoldRevPrinting") && !IsOff(AttributeValue(element));

        private bool HasSectionBreaks() => _body.Descendants(W("sectPr")).Any(section => section != _section);

        private static bool IsPageSetupRestriction(string name) =>
            name is "ins" or "del" or "moveFrom" or "moveTo" or "cellIns" or "cellDel" or "cellMerge" or
                "tblGridChange" or "numberingChange" or "permStart" or "permEnd" ||
            name.EndsWith("PrChange", StringComparison.Ordinal) ||
            name.StartsWith("moveFromRange", StringComparison.Ordinal) ||
            name.StartsWith("moveToRange", StringComparison.Ordinal) ||
            name.StartsWith("customXml", StringComparison.Ordinal) &&
                (name.EndsWith("RangeStart", StringComparison.Ordinal) || name.EndsWith("RangeEnd", StringComparison.Ordinal));

        private bool TryGetEditablePageSetup(out WordPageSetup setup)
        {
            setup = WordPageSetup.Default with
            {
                HeaderDistance = WordPageSetup.DefaultStoryDistance,
                FooterDistance = WordPageSetup.DefaultStoryDistance
            };
            if (_locked || _trackChanges || _specialPageSettings || HasSectionBreaks() ||
                _body.Descendants().Any(element => element.Name.Namespace == _word &&
                    IsPageSetupRestriction(element.Name.LocalName)))
                return false;
            if (_section is null)
                return true;

            var lastOrder = -1;
            foreach (var child in _section.Elements())
            {
                var order = PagePropertyOrder(child);
                // Header and footer references can repeat. The other supported properties are singletons.
                if (order < 0 || order < lastOrder || order == lastOrder && order != 0)
                    return false;
                lastOrder = order;
            }

            var size = _section.Element(W("pgSz"));
            var margin = _section.Element(W("pgMar"));
            var defaults = setup;
            var header = PagePoints(margin, "header", WordPageSetup.DefaultStoryDistance);
            var footer = PagePoints(margin, "footer", WordPageSetup.DefaultStoryDistance);
            setup = new(PagePoints(size, "w", defaults.Width), PagePoints(size, "h", defaults.Height),
                PagePoints(margin, "top", defaults.Top), PagePoints(margin, "right", defaults.Right),
                PagePoints(margin, "bottom", defaults.Bottom), PagePoints(margin, "left", defaults.Left),
                HeaderDistance: header, FooterDistance: footer);
            if (!setup.IsWithinBounds() || PagePoints(margin, "gutter", 0) != 0 ||
                double.IsNaN(header) || double.IsNaN(footer))
                return false;
            var orientation = (string?)size?.Attribute(W("orient"));
            return orientation is null || orientation == (setup.Width > setup.Height ? "landscape" : "portrait");
        }

        private int PagePropertyOrder(XElement element)
        {
            if (element.Name.Namespace != _word)
                return -1;
            // This order also locates the insertion point for missing page size and margin elements.
            return element.Name.LocalName switch
            {
                "headerReference" or "footerReference" => 0,
                "footnotePr" => 1,
                "endnotePr" => 2,
                "type" when AttributeValue(element) is "nextPage" => 3,
                "pgSz" when !element.HasElements => 4,
                "pgMar" when !element.HasElements => 5,
                "paperSrc" => 6,
                "pgNumType" => 7,
                "cols" when !element.HasElements && ((string?)element.Attribute(W("num")) is null or "1") &&
                    IsOn((string?)element.Attribute(W("equalWidth"))) &&
                    (element.Attribute(W("sep")) is null || IsOff((string?)element.Attribute(W("sep")))) => 8,
                "formProt" when IsOff(AttributeValue(element)) => 9,
                "vAlign" when AttributeValue(element) == "top" => 10,
                "noEndnote" => 11,
                "titlePg" when !element.Nodes().Any() && IsToggleProperty(element) => 12,
                "textDirection" when AttributeValue(element) == "lrTb" => 13,
                "bidi" when IsOff(AttributeValue(element)) => 14,
                "rtlGutter" when IsOff(AttributeValue(element)) => 15,
                "docGrid" when (string?)element.Attribute(W("type")) is null or "default" => 16,
                _ => -1,
            };
        }

        private double PagePoints(XElement? element, string name, double fallback) =>
            element?.Attribute(W(name)) is not { } attribute ? fallback :
            int.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value / 20d :
            double.NaN;

        private bool HasDifferentFirstPage => _section?.Element(W("titlePg")) is { } first && IsOn(AttributeValue(first));

        internal MemoryStream EditPageSetup(WordPageSetup edit)
        {
            if (!edit.HasValidDimensions())
                throw new InvalidDataException("Choose page dimensions and margins within the browser's Word layout limits.");
            if (!edit.HasValidStoryText())
                throw new InvalidDataException("Use a single line of up to 512 characters for the header or footer.");
            if (!edit.HasValidFooterPageNumbering())
                throw new InvalidDataException("Choose a supported footer page numbering format.");
            if (!TryGetEditablePageSetup(out var current))
                throw new InvalidDataException("Open this document in Word to change its page setup.");
            var rounded = edit.RoundedDimensions();
            var updated = rounded with
            {
                HeaderDistance = rounded.HeaderDistance ?? current.HeaderDistance,
                FooterDistance = rounded.FooterDistance ?? current.FooterDistance
            };
            var differentFirstPage = edit.DifferentFirstPage ?? HasDifferentFirstPage;
            if (!differentFirstPage && (edit.FirstHeaderText is not null || edit.FirstFooterText is not null))
                throw new InvalidDataException("Enable Different First Page to edit its header or footer.");
            PageStoryEdit?[] stories =
            [
                PlanPageStoryEdit("header", edit.HeaderText),
                PlanPageStoryEdit("footer", edit.FooterText, edit.FooterPageNumbering),
                PlanPageStoryEdit("header", edit.FirstHeaderText, referenceType: "first", defaultText: edit.HeaderText),
                PlanPageStoryEdit("footer", edit.FirstFooterText, referenceType: "first", defaultText: edit.FooterText)
            ];
            var dimensionsChanged = current != updated;
            var firstPageChanged = differentFirstPage != HasDifferentFirstPage;
            if (!dimensionsChanged && !firstPageChanged && stories.All(story => story is null))
                return _zip.UnchangedForEditor();

            var section = _section ?? new XElement(W("sectPr"));
            var documentChanged = dimensionsChanged || firstPageChanged ||
                stories.Any(story => story?.Story.IsMissing == true);
            if (documentChanged && _section is null)
                _body.Add(section);
            if (dimensionsChanged)
                SetPageDimensions(section, current, updated);
            if (firstPageChanged)
            {
                if (differentFirstPage)
                {
                    if (section.Element(W("titlePg")) is { } toggle)
                        toggle.SetAttributeValue(W("val"), null);
                    else
                        InsertPageProperty(section, new XElement(W("titlePg")));
                }
                else
                    section.Element(W("titlePg"))!.Remove();
            }
            foreach (var story in stories)
                if (story is not null)
                    SetPageStory(section, story, updated);

            return documentChanged ? SaveDocumentForEditor() :
                PackageOperation(() => _zip.RewriteForEditor(_changes, new HashSet<string>(), _limits, _budget), _packageError);
        }

        private void SetPageDimensions(XElement section, WordPageSetup current, WordPageSetup updated)
        {
            var size = section.Element(W("pgSz"));
            if (size is null || updated.Width != current.Width || updated.Height != current.Height)
            {
                size ??= InsertPageProperty(section, new XElement(W("pgSz")));
                size.SetAttributeValue(W("w"), WordPageSetup.Twips(updated.Width));
                size.SetAttributeValue(W("h"), WordPageSetup.Twips(updated.Height));
                size.SetAttributeValue(W("orient"), updated.Width > updated.Height ? "landscape" : "portrait");
            }

            var margin = section.Element(W("pgMar"));
            if (margin is null || updated.Top != current.Top || updated.Right != current.Right ||
                updated.Bottom != current.Bottom || updated.Left != current.Left ||
                updated.HeaderDistance != current.HeaderDistance || updated.FooterDistance != current.FooterDistance)
            {
                var existing = margin is not null;
                margin ??= InsertPageProperty(section, new XElement(W("pgMar"), new XAttribute(W("gutter"), 0)));
                if (!existing || updated.HeaderDistance != current.HeaderDistance)
                    margin.SetAttributeValue(W("header"), WordPageSetup.Twips(updated.HeaderDistance ?? WordPageSetup.DefaultStoryDistance));
                if (!existing || updated.FooterDistance != current.FooterDistance)
                    margin.SetAttributeValue(W("footer"), WordPageSetup.Twips(updated.FooterDistance ?? WordPageSetup.DefaultStoryDistance));
                margin.SetAttributeValue(W("top"), WordPageSetup.Twips(updated.Top));
                margin.SetAttributeValue(W("right"), WordPageSetup.Twips(updated.Right));
                margin.SetAttributeValue(W("bottom"), WordPageSetup.Twips(updated.Bottom));
                margin.SetAttributeValue(W("left"), WordPageSetup.Twips(updated.Left));
            }
        }

        private XElement InsertPageProperty(XElement section, XElement element)
        {
            var order = PagePropertyOrder(element);
            if (section.Elements().FirstOrDefault(child => PagePropertyOrder(child) > order) is { } next)
                next.AddBeforeSelf(element);
            else
                section.Add(element);
            return element;
        }
    }
}
