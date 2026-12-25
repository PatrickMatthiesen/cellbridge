using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const string SectionExtensionUri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
        private const int MaxSectionNameLength = 256;
        private sealed record SlideSections(XElement[] SlideReferences, XElement? OnlySlideList);

        private void RenameSlideSection(BrowserSlideEdit edit)
        {
            if (edit is not { SlideId: { } slideId, Text: { Length: <= MaxSectionNameLength } name, Shape: null,
                    X: null, Y: null, Width: null, Height: null, Type: null, Data: null, Color: null, Row: 0,
                    Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null, ChartPoint: null, CornerRadius: null,
                    Rotation: null, TableFormat: null, ChartLabel: null, LineStyle: null, TextBox: null,
                    ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send a slide ID and a section name to rename a section.");
            if (string.IsNullOrWhiteSpace(name) || name.AsSpan().IndexOfAny('\r', '\n', '\t') >= 0)
                throw new InvalidDataException("Use a single line of text for the section name.");
            VerifyTextCharacters(name);
            if ((uint)edit.Slide >= (uint)_slides.Count || _slides[edit.Slide].Id != slideId)
                throw new InvalidDataException("The selected slide does not match the section rename.");

            var reference = ReadSlideSections()?.SlideReferences[edit.Slide];
            if (!CanRenameSlideSection(reference) || Id(reference) != slideId)
                throw new InvalidDataException("Choose a slide in an existing PowerPoint section.");

            var section = reference!.Parent!.Parent!;
            if ((string?)section.Attribute("name") == name)
                return;
            section.SetAttributeValue("name", name);
            MarkChanged(_presentationPath);
        }

        private bool CanRenameSlideSection(XElement? reference) =>
            !_locked && reference?.Parent?.Parent?.Attribute("id") is not null;

        private SlideSections? ReadSlideSections() =>
            TryReadSlideSections(out var sections) ? sections : throw InvalidSlideSections();

        private bool TryReadSlideSections(out SlideSections? sections)
        {
            sections = null;
            var lists = _presentation.Descendants(Presentation2010 + "sectionLst").Take(2).ToArray();
            var extensions = _presentation.Descendants(P + "ext")
                .Where(extension => string.Equals((string?)extension.Attribute("uri"), SectionExtensionUri,
                    StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
            if (lists.Length == 0 && extensions.Length == 0)
                return true;

            var presentationExtensions = OnlyElement(_presentation, P + "extLst");
            if (lists.Length != 1 || extensions.Length != 1 || lists[0].Parent != extensions[0] ||
                presentationExtensions is null || extensions[0].Parent != presentationExtensions ||
                extensions[0].Elements().Count() != 1 || !lists[0].HasElements || !HasSectionAttributes(lists[0]))
                return false;

            var sectionIds = new HashSet<Guid>();
            var references = new XElement[_slides.Count];
            var index = 0;
            XElement? onlySlideList = null;
            foreach (var section in lists[0].Elements())
            {
                if (section.Name != Presentation2010 + "section" || !HasSectionAttributes(section, "id", "name") ||
                    (string?)section.Attribute("id") is { } id &&
                    (!Guid.TryParseExact(id, "B", out var sectionId) || !sectionIds.Add(sectionId)))
                    return false;

                var slideList = section.Elements().FirstOrDefault();
                if (slideList?.Name != Presentation2010 + "sldIdLst" || !HasSectionAttributes(slideList) ||
                    slideList.ElementsAfterSelf().Any(element => element.Name != Presentation2010 + "extLst") ||
                    slideList.ElementsAfterSelf().Skip(1).Any())
                    return false;

                onlySlideList = slideList;
                foreach (var reference in slideList.Elements())
                {
                    // The ordered sections must cover the presentation slide list exactly once.
                    if (reference.Name != Presentation2010 + "sldId" || reference.HasElements ||
                        !HasSectionAttributes(reference, "id") || index == _slides.Count ||
                        Id(reference) != _slides[index].Id)
                        return false;
                    references[index++] = reference;
                }
            }

            if (index != _slides.Count)
                return false;

            sections = new SlideSections(references, lists[0].Elements().Skip(1).Any() ? null : onlySlideList);
            return true;
        }

        private static string? ReadSectionName(XElement? reference)
        {
            var name = (string?)reference?.Parent?.Parent?.Attribute("name");
            if (string.IsNullOrWhiteSpace(name))
                return null;

            // A section name may appear on every thumbnail. Bound the repeated display text.
            if (name.Length <= MaxSectionNameLength)
                return name;

            var end = char.IsHighSurrogate(name[MaxSectionNameLength - 1]) ? MaxSectionNameLength - 1 : MaxSectionNameLength;
            return name[..end] + "…";
        }

        private static bool HasSectionAttributes(XElement element, params XName[] allowed) =>
            element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || allowed.Contains(attribute.Name)) &&
            !element.Nodes().OfType<XText>().Any(text => !string.IsNullOrWhiteSpace(text.Value));

        private static XElement SectionSlideReference(uint id) =>
            new(Presentation2010 + "sldId", new XAttribute("id", id));

        private static InvalidDataException InvalidSlideSections() =>
            new("The presentation has invalid or ambiguous slide sections. Repair the sections in PowerPoint.");
    }
}
