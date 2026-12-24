using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const string PageNumberPrefix = "Page ";
        private const string PageNumberSeparator = " of ";
        private const int PageNumberSuffixLength = 12; // Tab, both literals and two browser field tokens.

        private PageStory? ReadNumberedFooter(PageStory story, XElement[] runs, XElement?[] contents)
        {
            if (contents.Length < 8 || contents[1] is not { } tab || tab.Name != W("tab") ||
                tab.HasAttributes || tab.Nodes().Any() || !HasText(2, PageNumberPrefix) ||
                ReadFieldEnd(3, "\f") is not int pageEnd)
                return null;

            var numbered = story with { NumberRuns = runs[1..(pageEnd + 1)] };
            if (pageEnd == runs.Length - 1)
                return numbered;

            var separator = pageEnd + 1;
            return HasText(separator, PageNumberSeparator) && ReadFieldEnd(separator + 1, "\v") == runs.Length - 1 ?
                numbered with { TotalRuns = runs[separator..] } : null;

            bool HasText(int index, string value) =>
                contents[index] is { } text && IsPageStoryTextNode(text) && text.Value == value;

            int? ReadFieldEnd(int start, string token)
            {
                if (start >= contents.Length || contents[start] is not { } begin || begin.Name != W("fldChar"))
                    return null;
                var separator = -1;
                for (var index = start + 1; index < contents.Length; index++)
                {
                    if (contents[index] is not { } marker || marker.Name != W("fldChar"))
                        continue;
                    if (separator < 0 && IsPlainFieldMarker(marker, "separate"))
                    {
                        separator = index;
                        continue;
                    }
                    return separator >= 0 && ReadComplexPageField(begin, contents[separator]!, marker)?.Token == token ?
                        index : null;
                }
                return null;
            }
        }

        private void SetFooterPageNumbering(PageStory story, XElement paragraph, XElement label, string numbering,
            WordPageSetup setup)
        {
            if (numbering == "none")
            {
                story.NumberRuns!.Remove();
                story.TotalRuns?.Remove();
                return;
            }
            if (numbering == "page" && story.TotalRuns is { } total)
            {
                total.Remove();
                return;
            }

            var properties = (story.NumberRuns is { } page ? page[1] : label).Element(W("rPr"));
            if (story.NumberRuns is null)
            {
                AddFooterTabStop(paragraph, setup.Width - setup.Left - setup.Right);
                paragraph.Add(Run(new XElement(W("tab"))), Run(TextElement(PageNumberPrefix)), Field("PAGE"));
            }
            if (numbering == "pageOfTotal")
                paragraph.Add(Run(TextElement(PageNumberSeparator)), Field("NUMPAGES"));

            XElement Run(XElement content) => new(W("r"), properties is null ? null : new XElement(properties), content);

            XElement[] Field(string instruction) =>
            [
                Marker("begin", new XAttribute(W("dirty"), "true")),
                Run(new XElement(W("instrText"), new XAttribute(XNamespace.Xml + "space", "preserve"), " " + instruction + " ")),
                Marker("separate"), Run(TextElement("1")), Marker("end")
            ];

            XElement Marker(string type, XAttribute? extra = null) =>
                Run(new XElement(W("fldChar"), new XAttribute(W("fldCharType"), type), extra));
        }

        private void AddFooterTabStop(XElement paragraph, double width)
        {
            var properties = paragraph.Element(W("pPr"));
            if (FindParagraphProperty(ParagraphPropertyChain(properties), "tabs") is not null)
                return;
            properties ??= AddParagraphProperties(paragraph);
            var tabs = new XElement(W("tabs"), new XElement(W("tab"),
                new XAttribute(W("val"), "right"), new XAttribute(W("pos"), WordPageSetup.Twips(width))));
            var next = properties.Elements().FirstOrDefault(element => element.Name.LocalName is not
                ("pStyle" or "keepNext" or "keepLines" or "pageBreakBefore" or "widowControl" or "numPr" or "suppressLineNumbers" or "pBdr" or "shd"));
            if (next is { } later)
                later.AddBeforeSelf(tabs);
            else
                properties.Add(tabs);
        }
    }
}
