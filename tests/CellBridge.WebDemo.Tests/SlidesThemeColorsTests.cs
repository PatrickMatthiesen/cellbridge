using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesThemeColorsTests
{
    private const string Theme = "ppt/theme/theme1.xml";
    private const string OtherTheme = "ppt/theme/theme2.xml";
    private const string Master = "ppt/slideMasters/slideMaster1.xml";
    private const string OtherMaster = "ppt/slideMasters/slideMaster2.xml";
    private const string MasterLinks = "ppt/slideMasters/_rels/slideMaster1.xml.rels";
    private const string Layout = "ppt/slideLayouts/slideLayout1.xml";
    private const string OtherLayout = "ppt/slideLayouts/slideLayout2.xml";
    private const string LayoutLinks = "ppt/slideLayouts/_rels/slideLayout1.xml.rels";
    private const string SlideLinks = "ppt/slides/_rels/slide1.xml.rels";
    private const string Presentation = "ppt/presentation.xml";
    private const string PresentationLinks = "ppt/_rels/presentation.xml.rels";
    private const string Types = "[Content_Types].xml";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Slides = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly BrowserSlideEdit OceanEdit = new("themeColors", 0, SlideId: 256, Type: "ocean");

    [Fact]
    public void RecolorsNativeThemeAndRetainsDirectPaintsAndOtherParts()
    {
        using var source = EditableCopy(SlidesTestDeck.CreateWithContent());
        const uint directId = 9;
        using (var document = PresentationDocument.Open(source, true))
        {
            var tree = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!.CommonSlideData!.ShapeTree!;
            var themed = Assert.Single(tree.Elements<P.Shape>());
            var direct = (P.Shape)themed.CloneNode(true);
            direct.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id = directId;
            Assert.Single(direct.Descendants<A.Field>()).Remove();
            themed.ShapeProperties!.Append(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
            Assert.Single(themed.Descendants<A.RunProperties>()).Append(
                new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent2 }));
            direct.ShapeProperties!.Append(new A.SolidFill(new A.RgbColorModelHex { Val = "4F81BD" }));
            Assert.Single(direct.Descendants<A.RunProperties>()).Append(new A.SolidFill(new A.RgbColorModelHex { Val = "C0504D" }));
            tree.Append(direct);
        }

        var before = Read(source);
        var palettes = Assert.IsType<BrowserSlideThemePalette[]>(before.ThemePalettes);
        Assert.InRange(palettes.Length, 5, 7);
        Assert.Equal(palettes.Length, palettes.Select(palette => palette.Id).Distinct().Count());
        var defaults = Assert.Single(palettes, palette => palette.Id == "cellbridge");
        var ocean = Assert.Single(palettes, palette => palette.Id == "ocean");
        Assert.Equal(defaults.Colors, Assert.Single(before.Slides).ThemeColors);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            """{"kind":"themeColors","slide":0,"slideId":256,"type":"ocean"}""", JsonSerializerOptions.Web)!;
        using var saved = Edit(source, edit);
        var slide = Assert.Single(Read(saved).Slides);
        Assert.Equal(ocean.Colors, slide.ThemeColors);
        var themedShape = Assert.Single(slide.Shapes, shape => shape.Id == SlidesTestDeck.TextShapeId);
        Assert.Equal(ocean.Colors[0].ToLowerInvariant(), themedShape.Drawing!.Fill);
        Assert.Equal(ocean.Colors[1].ToLowerInvariant(), themedShape.Paragraphs[0].Format!.Color);
        var directShape = Assert.Single(slide.Shapes, shape => shape.Id == directId);
        Assert.Equal("#4f81bd", directShape.Drawing!.Fill);
        Assert.Equal("#c0504d", directShape.Paragraphs[0].Format!.Color);

        AssertThemeChanges(source, saved, ocean.Colors, Theme);
        saved.Position = 0;
        using (var document = PresentationDocument.Open(saved, false))
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
        using var repeated = Edit(saved, edit);
        Assert.Equal(saved.ToArray(), repeated.ToArray());
        using var restored = Edit(saved, edit with { Type = "cellbridge" });
        Assert.Equal(defaults.Colors, Assert.Single(Read(restored).Slides).ThemeColors);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AppliesOnePaletteAcrossBothMasters(bool sharedTheme)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var twoSlides = Edit(source, new("slideInsert", 0));
        using var twoMasters = EditableCopy(twoSlides.ToArray());
        using (var zip = new ZipArchive(twoMasters, ZipArchiveMode.Update, leaveOpen: true))
        {
            CopyPart(zip, Master, OtherMaster, xml =>
                xml.Descendants(Slides + "sldLayoutId").Single().SetAttributeValue("id", 2147483651u));
            CopyPart(zip, Layout, OtherLayout);
            CopyPart(zip, MasterLinks, "ppt/slideMasters/_rels/slideMaster2.xml.rels", xml =>
            {
                Link(xml, "slideLayout").SetAttributeValue("Target", "../slideLayouts/slideLayout2.xml");
                if (!sharedTheme)
                    Link(xml, "theme").SetAttributeValue("Target", "../theme/theme2.xml");
            });
            CopyPart(zip, LayoutLinks, "ppt/slideLayouts/_rels/slideLayout2.xml.rels", xml =>
                Link(xml, "slideMaster").SetAttributeValue("Target", "../slideMasters/slideMaster2.xml"));
            if (!sharedTheme)
                CopyPart(zip, Theme, OtherTheme, xml => Accent(xml, "accent1").SetAttributeValue("val", "654321"));

            Mutate(zip, Presentation, xml => xml.Root!.Element(Slides + "sldMasterIdLst")!.Add(
                new XElement(Slides + "sldMasterId", new XAttribute("id", 2147483650u),
                    new XAttribute(OfficeRelationships + "id", "rIdOtherMaster"))));
            Mutate(zip, PresentationLinks, xml => xml.Root!.Add(Relationship("rIdOtherMaster", "slideMaster", "slideMasters/slideMaster2.xml")));
            Mutate(zip, "ppt/slides/_rels/slide2.xml.rels", xml =>
                Link(xml, "slideLayout").SetAttributeValue("Target", "../slideLayouts/slideLayout2.xml"));
            Mutate(zip, Types, xml =>
            {
                CopyContentType(xml, Master, OtherMaster);
                CopyContentType(xml, Layout, OtherLayout);
                if (!sharedTheme)
                    CopyContentType(xml, Theme, OtherTheme);
            });
        }

        var before = Read(twoMasters);
        Assert.Equal(sharedTheme ? "#4F81BD" : "#654321", before.Slides[1].ThemeColors![0]);
        var ocean = Assert.Single(before.ThemePalettes!, palette => palette.Id == "ocean");
        using var saved = Edit(twoMasters, OceanEdit with { Slide = 1, SlideId = before.Slides[1].SlideId });
        Assert.All(Read(saved).Slides, slide => Assert.Equal(ocean.Colors, slide.ThemeColors));
        AssertThemeChanges(twoMasters, saved, ocean.Colors, sharedTheme ? [Theme] : [Theme, OtherTheme]);
    }

    [Fact]
    public void RejectsWrongOrMissingSlideAndPaletteIdsAndUnrelatedArguments()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        BrowserSlideEdit[] invalid =
        [
            OceanEdit with { Slide = -1 }, OceanEdit with { Slide = 1 }, OceanEdit with { SlideId = null },
            OceanEdit with { SlideId = 257 }, OceanEdit with { Type = null }, OceanEdit with { Type = "Ocean" },
            OceanEdit with { Type = "unknown" }, OceanEdit with { Shape = 2 }, OceanEdit with { Color = "#123456" },
            OceanEdit with { Rows = 2 }, OceanEdit with { X = 1 },
            OceanEdit with { ExtraProperties = new() { ["palette"] = JsonSerializer.SerializeToElement("ocean") } }
        ];
        var bytes = source.ToArray();
        foreach (var edit in invalid)
            Assert.Throws<InvalidDataException>(() => Edit(source, edit));
        Assert.Equal(bytes, source.ToArray());
    }

    [Theory]
    [InlineData("protected")]
    [InlineData("missing layout")]
    [InlineData("unregistered layout")]
    [InlineData("ambiguous layout")]
    [InlineData("missing accent")]
    [InlineData("ambiguous accent")]
    [InlineData("transformed accent")]
    public void HidesPaletteChoicesForUnsupportedPackagesAndRejectsEdits(string issue)
    {
        using var source = EditableCopy(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true))
        {
            switch (issue)
            {
                case "protected":
                    Mutate(zip, Presentation, xml => xml.Root!.Add(new XElement(Slides + "modifyVerifier")));
                    break;
                case "missing layout":
                    zip.GetEntry(SlideLinks)!.Delete();
                    break;
                case "unregistered layout":
                    Mutate(zip, Master, xml => xml.Root!.Element(Slides + "sldLayoutIdLst")!.Remove());
                    break;
                case "ambiguous layout":
                    Mutate(zip, SlideLinks, xml => xml.Root!.Add(Relationship("rIdAmbiguous", "slideLayout", "../slideLayouts/slideLayout1.xml")));
                    break;
                case "missing accent":
                    Mutate(zip, Theme, xml => Accent(xml, "accent6").Parent!.Remove());
                    break;
                case "ambiguous accent":
                    Mutate(zip, Theme, xml => Accent(xml, "accent1").Parent!.AddAfterSelf(new XElement(Accent(xml, "accent1").Parent!)));
                    break;
                case "transformed accent":
                    Mutate(zip, Theme, xml => Accent(xml, "accent1").Add(new XElement(Drawing + "shade", new XAttribute("val", 75000))));
                    break;
            }
        }

        var bytes = source.ToArray();
        var deck = Read(source);
        Assert.Null(deck.ThemePalettes);
        var json = JsonSerializer.SerializeToElement(deck, JsonSerializerOptions.Web);
        Assert.False(json.TryGetProperty("themePalettes", out _));
        Assert.Throws<InvalidDataException>(() => Edit(source, OceanEdit));
        Assert.Equal(bytes, source.ToArray());
    }

    private static BrowserDeck Read(Stream input)
    {
        input.Position = 0;
        return BrowserSlides.Read(input);
    }

    private static MemoryStream Edit(Stream input, BrowserSlideEdit edit)
    {
        input.Position = 0;
        return BrowserSlides.Author(input, edit);
    }

    private static MemoryStream EditableCopy(byte[] bytes)
    {
        var stream = new MemoryStream();
        stream.Write(bytes);
        stream.Position = 0;
        return stream;
    }

    private static XElement Link(XDocument xml, string kind) =>
        Assert.Single(xml.Root!.Elements(), link => (string?)link.Attribute("Type") == OfficeRelationships.NamespaceName + "/" + kind);

    private static XElement Relationship(string id, string kind, string target) =>
        new(PackageRelationships + "Relationship", new XAttribute("Id", id),
            new XAttribute("Type", OfficeRelationships.NamespaceName + "/" + kind), new XAttribute("Target", target));

    private static void CopyContentType(XDocument xml, string from, string to)
    {
        var original = Assert.Single(xml.Root!.Elements(ContentTypes + "Override"),
            type => (string?)type.Attribute("PartName") == "/" + from);
        var copy = new XElement(original);
        copy.SetAttributeValue("PartName", "/" + to);
        original.AddAfterSelf(copy);
    }

    private static XElement Accent(XDocument xml, string name) =>
        xml.Root!.Element(Drawing + "themeElements")!.Element(Drawing + "clrScheme")!
            .Element(Drawing + name)!.Element(Drawing + "srgbClr")!;

    private static void CopyPart(ZipArchive zip, string from, string to, Action<XDocument>? edit = null)
    {
        var xml = LoadXml(zip.GetEntry(from)!);
        edit?.Invoke(xml);
        using var copy = zip.CreateEntry(to).Open();
        xml.Save(copy, SaveOptions.DisableFormatting);
    }

    private static void Mutate(ZipArchive zip, string path, Action<XDocument> edit)
    {
        var entry = zip.GetEntry(path)!;
        var xml = LoadXml(entry);
        edit(xml);
        entry.Delete();
        using var output = zip.CreateEntry(path).Open();
        xml.Save(output, SaveOptions.DisableFormatting);
    }

    private static XDocument LoadXml(ZipArchiveEntry entry)
    {
        using var source = entry.Open();
        return XDocument.Load(source, LoadOptions.PreserveWhitespace);
    }

    private static void AssertThemeChanges(Stream original, Stream saved, string[] colors, params string[] themes)
    {
        original.Position = 0;
        saved.Position = 0;
        using var before = new ZipArchive(original, ZipArchiveMode.Read, leaveOpen: true);
        using var after = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(before.Entries.Select(entry => entry.FullName).Order(), after.Entries.Select(entry => entry.FullName).Order());
        foreach (var part in before.Entries)
        {
            var updated = after.GetEntry(part.FullName)!;
            if (themes.Contains(part.FullName))
            {
                var previousXml = LoadXml(part);
                var updatedXml = LoadXml(updated);
                for (var index = 0; index < colors.Length; index++)
                {
                    var name = $"accent{index + 1}";
                    Assert.Equal(colors[index][1..], (string?)Accent(updatedXml, name).Attribute("val"));
                    Accent(previousXml, name).SetAttributeValue("val", colors[index][1..]);
                }
                Assert.True(XNode.DeepEquals(previousXml, updatedXml));
            }
            else
            {
                Assert.Equal(EntryBytes(part), EntryBytes(updated));
            }
        }
    }

    private static byte[] EntryBytes(ZipArchiveEntry entry)
    {
        using var source = entry.Open();
        using var bytes = new MemoryStream();
        source.CopyTo(bytes);
        return bytes.ToArray();
    }
}
