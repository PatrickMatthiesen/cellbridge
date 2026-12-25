using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private static readonly string[] ThemeAccentNames = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];

    private static readonly BrowserSlideThemePalette[] ThemePalettes =
    [
        new("cellbridge", "CellBridge", ["#4F81BD", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646"]),
        new("ocean", "Ocean", ["#155C9E", "#00867F", "#5548B1", "#107AAB", "#21715B", "#B2572C"]),
        new("forest", "Forest", ["#2D654A", "#885529", "#506F22", "#266C77", "#804F69", "#A07A1B"]),
        new("sunset", "Sunset", ["#A63050", "#B25124", "#643882", "#B2781D", "#344E8A", "#874153"]),
        new("slate", "Slate", ["#405B79", "#9D502F", "#517342", "#73558A", "#2E7584", "#9C4663"]),
        new("orchard", "Orchard", ["#98355F", "#53791F", "#9B5424", "#6150A3", "#20766B", "#A56C14"])
    ];

    private sealed partial class Deck
    {
        private const string ThemeColorsError = "Open this presentation in PowerPoint to change its theme colors.";

        private void ChangeThemeColors(BrowserSlideEdit edit)
        {
            if (edit is not { Shape: null, X: null, Y: null, Width: null, Height: null, Text: null, Data: null,
                    Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, Positions: null,
                    ChartPoint: null, CornerRadius: null, Rotation: null, TableFormat: null, ChartLabel: null,
                    LineStyle: null, TextBox: null, ChartSeries: null, Crop: null, Gradient: null,
                    ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send only a slide, slide ID and theme palette for a theme color change.");
            if ((uint)edit.Slide >= (uint)_slides.Count || edit.SlideId != _slides[edit.Slide].Id)
                throw new InvalidDataException("Select the current slide and try again.");
            var palette = ThemePalettes.FirstOrDefault(palette => palette.Id == edit.Type)
                ?? throw new InvalidDataException("Choose a supported theme color palette.");
            var themes = ReadEditableThemeAccents() ?? throw new InvalidDataException(ThemeColorsError);

            foreach (var (path, accents) in themes)
            {
                for (var index = 0; index < accents.Length; index++)
                {
                    var value = accents[index];
                    var rgb = palette.Colors[index][1..];
                    if (!value.Value.Equals(rgb, StringComparison.OrdinalIgnoreCase))
                    {
                        value.Value = rgb;
                        MarkChanged(path);
                    }
                }
            }
        }

        private BrowserSlideThemePalette[]? ReadThemePalettes() =>
            ReadEditableThemeAccents() is null ? null : ThemePalettes;

        private string[]? ReadSlideThemeColors(Slide slide)
        {
            try
            {
                if (slide.Layout is not { MasterPath: { } master, ThemePath: { } theme } layout ||
                    ThemeParent(slide.Path, "slideLayout") != layout.Path ||
                    ThemeParent(layout.Path, "slideMaster") != master || ThemeParent(master, "theme") != theme ||
                    ReadThemeAccents(theme) is not { } accents)
                    return null;

                var colors = new string[accents.Length];
                for (var index = 0; index < accents.Length; index++)
                {
                    var color = accents[index];
                    if (color.HasElements || ReadRgb(color) is not { } rgb)
                        return null;
                    colors[index] = "#" + rgb.ToUpperInvariant();
                }
                return colors;
            }
            catch (Exception error) when (error is InvalidDataException or XmlException)
            {
                return null;
            }
        }

        private Dictionary<string, XAttribute[]>? ReadEditableThemeAccents()
        {
            if (_locked || _slides.Count == 0)
                return null;

            try
            {
                var masterPaths = RegisteredThemeParts(_presentationPath, _presentation, "sldMaster", "slideMaster");
                var themes = new Dictionary<string, XAttribute[]>(StringComparer.OrdinalIgnoreCase);
                var layouts = new Dictionary<string, LayoutReference>(StringComparer.OrdinalIgnoreCase);
                foreach (var master in masterPaths)
                {
                    var masterRoot = Root(master, P + "sldMaster");
                    if (OnlyElement(masterRoot, P + "clrMap") is null ||
                        ThemeParent(master, "theme") is not { } theme)
                        return null;
                    if (!themes.ContainsKey(theme))
                    {
                        if (ReadThemeAccents(theme) is not { } accents || accents.Any(color =>
                                color.Name != A + "srgbClr" || color.HasElements || !OnlyAttributes(color, "val") ||
                                !string.IsNullOrWhiteSpace(color.Value) || ReadRgb(color) is null))
                            return null;
                        themes.Add(theme, accents.Select(color => color.Attribute("val")!).ToArray());
                    }

                    foreach (var layout in RegisteredThemeParts(master, masterRoot, "sldLayout", "slideLayout"))
                    {
                        var root = Root(layout, P + "sldLayout");
                        if (OnlyElement(OnlyElement(root, P + "cSld"), P + "spTree") is null ||
                            !HasSupportedThemeMapping(root) || ThemeParent(layout, "slideMaster") != master ||
                            !layouts.TryAdd(layout, new LayoutReference(layout, master, theme)))
                            return null;
                    }
                }

                if (_slides.Any(slide => slide.Layout is not { } layout ||
                        layouts.GetValueOrDefault(layout.Path) != layout || ThemeParent(slide.Path, "slideLayout") != layout.Path ||
                        !HasSupportedThemeMapping(slide.Tree.Parent!.Parent!)))
                    return null;

                // A theme shared by a notes or handout master would recolor content outside the slides.
                foreach (var relationship in ThemeRelationships(_presentationPath).Where(relationship =>
                    IsThemeRelationship(relationship, "notesMaster") || IsThemeRelationship(relationship, "handoutMaster")))
                {
                    var otherMaster = ThemeRelationshipTarget(_presentationPath, relationship);
                    if (ThemeRelationships(otherMaster).Any(link => IsThemeRelationship(link, "theme") &&
                        themes.ContainsKey(ThemeRelationshipTarget(otherMaster, link))))
                        return null;
                }
                return themes;
            }
            catch (Exception error) when (error is InvalidDataException or XmlException)
            {
                return null;
            }
        }

        private XElement[]? ReadThemeAccents(string path)
        {
            var root = Root(path, A + "theme");
            var elements = OnlyElement(root, A + "themeElements");
            if (root.Element(MarkupCompatibility + "AlternateContent") is not null ||
                elements?.Element(MarkupCompatibility + "AlternateContent") is not null ||
                OnlyElement(elements, A + "clrScheme") is not { } scheme ||
                scheme.Element(MarkupCompatibility + "AlternateContent") is not null)
                return null;

            var accents = new XElement[ThemeAccentNames.Length];
            for (var index = 0; index < accents.Length; index++)
            {
                var slot = OnlyElement(scheme, A + ThemeAccentNames[index]);
                if (slot is null || !OnlyAttributes(slot) || slot.Elements().Take(2).ToArray() is not [var color])
                    return null;
                accents[index] = color;
            }
            return accents;
        }

        private bool HasSupportedThemeMapping(XElement root)
        {
            if (root.Element(MarkupCompatibility + "AlternateContent") is not null)
                return false;
            var overrides = root.Elements(P + "clrMapOvr").Take(2).ToArray();
            return overrides is [] || overrides is [var mapping] &&
                mapping.Elements().Take(2).ToArray() is [var choice] && !choice.HasElements &&
                (choice.Name == A + "masterClrMapping" || choice.Name == A + "overrideClrMapping");
        }

        private HashSet<string> RegisteredThemeParts(string source, XElement root, string element, string kind)
        {
            var list = OnlyElement(root, P + (element + "IdLst")) ?? throw new InvalidDataException(ThemeColorsError);
            var links = ThemeRelationships(source).Where(link => IsThemeRelationship(link, kind))
                .ToDictionary(link => (string)link.Attribute("Id")!, StringComparer.Ordinal);
            var ids = new HashSet<uint>();
            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var registration in list.Elements())
            {
                if (registration.Name != P + (element + "Id") || Id(registration) < 2147483648u ||
                    !ids.Add(Id(registration)) || (string?)registration.Attribute(R + "id") is not { } id ||
                    !links.Remove(id, out var link) || !paths.Add(ThemeRelationshipTarget(source, link)))
                    throw new InvalidDataException(ThemeColorsError);
            }
            return paths.Count > 0 && links.Count == 0 ? paths : throw new InvalidDataException(ThemeColorsError);
        }

        private string? ThemeParent(string source, string kind)
        {
            var links = ThemeRelationships(source);
            if (links.Any(link => IsThemeRelationship(link, "themeOverride") || kind != "theme" && IsThemeRelationship(link, "theme")))
                return null;
            var parents = links.Where(link => IsThemeRelationship(link, kind)).Take(2).ToArray();
            return parents is [var parent] ? ThemeRelationshipTarget(source, parent) : null;
        }

        private IEnumerable<XElement> ThemeRelationships(string source)
        {
            var root = RelationshipRoot(RelationshipsPath(source));
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var link in root?.Elements() ?? [])
            {
                if (link.Name != Relationships + "Relationship" || (string?)link.Attribute("Id") is not { Length: > 0 } id ||
                    !ids.Add(id) || (string?)link.Attribute("Type") is not { Length: > 0 })
                    throw new InvalidDataException(ThemeColorsError);
                yield return link;
            }
        }

        private bool IsThemeRelationship(XElement relationship, string kind) =>
            (string?)relationship.Attribute("Type") == R.NamespaceName + "/" + kind;

        private string ThemeRelationshipTarget(string source, XElement link)
        {
            var target = ResolveSlideRelationship(source, link);
            return target.Fragment.Length == 0 && _zip.FindPartPath(SlidePartPath(target)) is { } path
                ? path : throw new InvalidDataException(ThemeColorsError);
        }
    }
}
