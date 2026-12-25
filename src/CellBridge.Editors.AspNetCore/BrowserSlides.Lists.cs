using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private readonly record struct ParagraphList(XElement? Marker, string? Kind, bool Unsupported = false);

        private ParagraphList ReadParagraphList(IEnumerable<XElement?> styles)
        {
            foreach (var style in styles)
            {
                if (style is null)
                    continue;

                XElement? marker = null;
                string? kind = null;
                foreach (var element in style.Elements())
                {
                    if (element.Name.Namespace != A)
                        return new(marker, null, Unsupported: true);

                    var value = element.Name.LocalName switch
                    {
                        "buNone" => "none",
                        "buChar" => "bullet",
                        "buAutoNum" => "number",
                        _ => null
                    };
                    if (element.Name.LocalName == "buBlip" || value is not null && marker is not null)
                        return new(element, null, Unsupported: true);
                    if (value is not null)
                        (marker, kind) = (element, value);
                }

                if (marker is not null)
                    return new(marker, kind);
            }

            return default;
        }

        private void SetParagraphList(XElement properties, XElement? marker, string kind)
        {
            var replacement = kind switch
            {
                "bullet" => new XElement(A + "buChar", new XAttribute("char", "•")),
                "number" => new XElement(A + "buAutoNum", new XAttribute("type", "arabicPeriod")),
                _ => new XElement(A + "buNone")
            };

            // Replace a direct choice in place. Insert an override before the remaining
            // paragraph properties without changing the source of an inherited choice.
            if (marker is not null && marker.Parent == properties)
                marker.ReplaceWith(replacement);
            else if (properties.Elements().FirstOrDefault(element => element.Name.Namespace == A &&
                element.Name.LocalName is "tabLst" or "defRPr" or "extLst") is { } following)
                following.AddBeforeSelf(replacement);
            else
                properties.Add(replacement);
        }
    }
}
