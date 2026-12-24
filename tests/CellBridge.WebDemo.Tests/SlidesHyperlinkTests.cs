using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesHyperlinkTests
{
    private const int TextBox = SlidesTestDeck.TextShapeId;
    private const int Picture = 8;
    private const string FirstUrl = "https://example.test/guide?mode=1&topic=slides#start";
    private const string SecondUrl = "http://example.test/reference";

    [Fact]
    public void AddsMovesUpdatesAndRemovesNativeObjectHyperlinks()
    {
        using var source = CreateDeck(slide =>
            Identity(slide, TextBox).Append(new A.NonVisualDrawingPropertiesExtensionList()));
        using var inserted = Edit(source, new("insertShape", 0, Type: "ellipse"));
        var simpleShape = Read(inserted).Slides[0].Shapes[^1].Id;
        foreach (var id in new[] { TextBox, Picture, simpleShape })
        {
            var before = Project(inserted, id);
            Assert.True(before.CanEditLink);
            Assert.Null(before.Link);
            Assert.DoesNotContain("\"link\"", JsonSerializer.Serialize(before, JsonSerializerOptions.Web));
        }

        var command = JsonSerializer.Deserialize<BrowserSlideEdit>(
            JsonSerializer.Serialize(new { kind = "setHyperlink", slide = 0, shape = TextBox, text = FirstUrl }),
            JsonSerializerOptions.Web)!;
        using var linked = Edit(inserted, command);
        using var linkedPicture = Edit(linked, new("setHyperlink", 0, Picture, Text: SecondUrl));
        using var linkedShape = Edit(linkedPicture, new("setHyperlink", 0, simpleShape, Text: FirstUrl));
        using var moved = Edit(linkedShape, new("transform", 0, TextBox, X: 100, Y: 150));
        using var edited = Edit(moved, new("setHyperlink", 0, TextBox, Text: SecondUrl));
        using var unchanged = Edit(edited, new("setHyperlink", 0, TextBox, Text: SecondUrl));

        Assert.Equal(edited.ToArray(), unchanged.ToArray());
        var projected = Project(edited, TextBox);
        Assert.True(projected.CanEditLink);
        Assert.Equal((100d, 150d, SecondUrl), (projected.X, projected.Y, projected.Link));
        Assert.Equal(SecondUrl, Project(edited, Picture).Link);
        Assert.Equal(FirstUrl, Project(edited, simpleShape).Link);

        using (var document = OpenValidated(edited))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            Assert.Equal(SecondUrl, NativeTarget(slide, TextBox));
            Assert.Equal(SecondUrl, NativeTarget(slide, Picture));
            Assert.Equal(FirstUrl, NativeTarget(slide, simpleShape));
            Assert.Equal(3, slide.HyperlinkRelationships.Count());
            Assert.Equal(["hlinkClick", "extLst"], Identity(slide, TextBox).ChildElements.Select(child => child.LocalName));
            Assert.Empty(slide.Slide!.Descendants<A.RunProperties>().SelectMany(run => run.Elements<A.HyperlinkOnClick>()));
            Assert.Equal(["Original title", "1"], SlidesTestDeck.TextOf(slide));
            Assert.IsType<ImagePart>(slide.GetPartById(slide.Slide.Descendants<A.Blip>().Single().Embed!.Value!));
        }

        using var removedText = Edit(edited, new("removeHyperlink", 0, TextBox));
        using var removedShape = Edit(removedText, new("removeHyperlink", 0, simpleShape));
        using var removedAll = Edit(removedShape, new("removeHyperlink", 0, Picture));
        Assert.True(Project(removedAll, TextBox).CanEditLink);
        Assert.Null(Project(removedAll, TextBox).Link);
        using var reopened = OpenValidated(removedAll);
        var finalSlide = Assert.Single(SlidesTestDeck.OrderedSlides(reopened));
        Assert.Empty(finalSlide.HyperlinkRelationships);
        Assert.Empty(finalSlide.Slide!.Descendants<A.HyperlinkOnClick>());
        Assert.IsType<A.NonVisualDrawingPropertiesExtensionList>(Identity(finalSlide, TextBox).FirstChild);
    }

    [Fact]
    public void KeepsASharedImportedRelationshipWhenUpdatingAndRemovingObjectLinks()
    {
        const string shared = "sharedLink";
        using var source = CreateDeck(slide =>
        {
            slide.AddHyperlinkRelationship(new Uri(FirstUrl), true, shared);
            Identity(slide, TextBox).Append(new A.HyperlinkOnClick { Id = shared });
            Identity(slide, Picture).Append(new A.HyperlinkOnClick { Id = shared });
        });
        Assert.Equal(FirstUrl, Project(source, TextBox).Link);
        using var updated = Edit(source, new("setHyperlink", 0, TextBox, Text: SecondUrl));
        using var removed = Edit(updated, new("removeHyperlink", 0, TextBox));
        Assert.Equal(SecondUrl, Project(updated, TextBox).Link);
        Assert.Equal(FirstUrl, Project(updated, Picture).Link);
        Assert.Equal(FirstUrl, Project(removed, Picture).Link);
        using var document = OpenValidated(removed);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
        Assert.Equal(shared, Assert.Single(slide.HyperlinkRelationships).Id);
        Assert.Equal(shared, Identity(slide, Picture).GetFirstChild<A.HyperlinkOnClick>()!.Id!.Value);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("//example.test")]
    [InlineData("example.test")]
    [InlineData("https:///path")]
    [InlineData("https://example.test/%g0")]
    [InlineData(" https://example.test/")]
    [InlineData("https://example.test/a b")]
    [InlineData(@"https://example.test/\path")]
    [InlineData("https://example.test/a\nb")]
    [InlineData("https://example.test/\u0000")]
    [InlineData("https://user:secret@example.test/")]
    [InlineData("https://@example.test/")]
    [InlineData("mailto:person@example.test")]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///C:/test.pptx")]
    public void RejectsUnsupportedDestinationsWithoutEchoingTheInput(string? url)
    {
        using var source = CreateDeck();
        var error = Assert.Throws<InvalidDataException>(() => Edit(source, new("setHyperlink", 0, TextBox, Text: url)));
        Assert.Equal("Enter an absolute HTTP or HTTPS address up to 4096 characters.", error.Message);
    }

    [Fact]
    public void BoundsTheRawDestinationLength()
    {
        var limit = FirstUrl + new string('a', 4096 - FirstUrl.Length);
        using var source = CreateDeck();
        using var linked = Edit(source, new("setHyperlink", 0, TextBox, Text: limit));
        Assert.Equal(limit, Project(linked, TextBox).Link);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("setHyperlink", 0, TextBox, Text: limit + "a")));
    }

    [Theory]
    [InlineData("https://user:secret@example.test/")]
    [InlineData("https://@example.test/")]
    [InlineData("https://example.test/%g0")]
    [InlineData("https://example.test/a b")]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///C:/test.pptx")]
    public void HidesUnsafeImportedTargetsAndPreservesThemWhenEditingAnotherObject(string target)
    {
        const string unsafeId = "unsafeLink";
        using var source = CreateDeck(slide =>
        {
            slide.AddHyperlinkRelationship(new Uri(SecondUrl), true, unsafeId);
            Identity(slide, TextBox).Append(new A.HyperlinkOnClick { Id = unsafeId });
        });
        source.Position = 0;
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true))
        using (var part = SlideRelationships(zip).Open())
        {
            var xml = XDocument.Load(part);
            Relationship(xml, unsafeId).SetAttributeValue("Target", target);
            part.Position = 0;
            part.SetLength(0);
            xml.Save(part);
        }

        AssertUnsupported(source, TextBox);
        var json = JsonSerializer.Serialize(Read(source), JsonSerializerOptions.Web);
        Assert.DoesNotContain(target, json, StringComparison.Ordinal);
        using var edited = Edit(source, new("setHyperlink", 0, Picture, Text: FirstUrl));
        Assert.Equal(FirstUrl, Project(edited, Picture).Link);
        edited.Position = 0;
        using var saved = new ZipArchive(edited, ZipArchiveMode.Read);
        using var relationships = SlideRelationships(saved).Open();
        Assert.Equal(target, (string?)Relationship(XDocument.Load(relationships), unsafeId).Attribute("Target"));
    }

    [Theory]
    [InlineData("action")]
    [InlineData("tooltip")]
    [InlineData("hover")]
    [InlineData("text run")]
    [InlineData("missing relationship")]
    [InlineData("internal relationship")]
    [InlineData("image relationship")]
    public void RejectsImportedComplexLinksAndLeavesTheirMarkupIntact(string kind)
    {
        using var source = CreateDeck(slide =>
        {
            const string id = "rIdBrowserHyperlink1";
            if (kind == "internal relationship")
                slide.AddHyperlinkRelationship(new Uri("slide1.xml", UriKind.Relative), false, id);
            else if (kind != "missing relationship")
                slide.AddHyperlinkRelationship(new Uri(FirstUrl), true, id);
            var click = new A.HyperlinkOnClick { Id = id };
            var identity = Identity(slide, TextBox);
            if (kind == "action")
                click.Action = "ppaction://hlinksldjump";
            if (kind == "tooltip")
                click.Tooltip = "Imported ScreenTip";
            if (kind == "image relationship")
                click.Id = slide.Slide!.Descendants<A.Blip>().Single().Embed!.Value;
            if (kind == "hover")
                identity.Append(new A.HyperlinkOnHover { Id = id });
            else if (kind == "text run")
                slide.Slide!.Descendants<A.RunProperties>().Single().Append(click);
            else
                identity.Append(click);
        });

        AssertUnsupported(source, TextBox);
        using var edited = Edit(source, new("setHyperlink", 0, Picture, Text: SecondUrl));
        using var original = Open(source);
        using var updated = Open(edited);
        var before = Assert.Single(SlidesTestDeck.OrderedSlides(original));
        var after = Assert.Single(SlidesTestDeck.OrderedSlides(updated));
        Assert.Equal(before.Slide!.Descendants<P.Shape>().Single().OuterXml, after.Slide!.Descendants<P.Shape>().Single().OuterXml);
        Assert.NotEqual("rIdBrowserHyperlink1", Identity(after, Picture).GetFirstChild<A.HyperlinkOnClick>()!.Id!.Value);
    }

    [Fact]
    public void RejectsLockedObjectsAndUnsupportedObjectTypes()
    {
        using var source = CreateDeck(slide =>
        {
            var shape = slide.Slide!.Descendants<P.Shape>().Single();
            shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.Append(new A.ShapeLocks { NoSelection = true });
        });
        AssertUnsupported(source, TextBox);

        using var connector = Edit(source, new("insertShape", 0, Type: "line"));
        AssertUnsupported(connector, Read(connector).Slides[0].Shapes[^1].Id);
        using var table = Edit(source, new("tableInsert", 0, Rows: 2, Columns: 2));
        AssertUnsupported(table, Assert.Single(Read(table).Slides[0].Shapes, shape => shape.Table is not null).Id);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsEditsToProtectedPresentationsAndSlides(bool slideProtection)
    {
        using var source = CreateDeck();
        using var linked = Edit(source, new("setHyperlink", 0, TextBox, Text: FirstUrl));
        using var protectedDeck = new MemoryStream();
        protectedDeck.Write(linked.ToArray());
        protectedDeck.Position = 0;
        using (var document = PresentationDocument.Open(protectedDeck, true))
        {
            if (slideProtection)
                SlidesTestDeck.OrderedSlides(document)[0].Slide!.Append(new P.ModificationVerifier());
            else
                document.PresentationPart!.Presentation!.ModificationVerifier = new P.ModificationVerifier();
        }
        AssertUnsupported(protectedDeck, TextBox);
    }

    private static void AssertUnsupported(MemoryStream stream, int id)
    {
        var projected = Project(stream, id);
        Assert.False(projected.CanEditLink);
        Assert.Null(projected.Link);
        var json = JsonSerializer.Serialize(projected, JsonSerializerOptions.Web);
        Assert.DoesNotContain("\"canEditLink\"", json);
        Assert.DoesNotContain("\"link\"", json);
        Assert.Throws<InvalidDataException>(() => Edit(stream, new("setHyperlink", 0, id, Text: SecondUrl)));
        Assert.Throws<InvalidDataException>(() => Edit(stream, new("removeHyperlink", 0, id)));
    }

    private static ZipArchiveEntry SlideRelationships(ZipArchive zip) => Assert.Single(zip.Entries,
        entry => entry.FullName.StartsWith("ppt/slides/_rels/", StringComparison.Ordinal));

    private static XElement Relationship(XDocument xml, string id) =>
        Assert.Single(xml.Root!.Elements(), element => (string?)element.Attribute("Id") == id);

    private static P.NonVisualDrawingProperties Identity(SlidePart slide, int id) =>
        Assert.Single(slide.Slide!.Descendants<P.NonVisualDrawingProperties>(), identity => identity.Id!.Value == id);

    private static string NativeTarget(SlidePart slide, int id)
    {
        var click = Assert.Single(Identity(slide, id).Elements<A.HyperlinkOnClick>());
        var relationship = Assert.Single(slide.HyperlinkRelationships, link => link.Id == click.Id!.Value);
        Assert.True(relationship.IsExternal);
        return relationship.Uri.OriginalString;
    }

    private static MemoryStream CreateDeck(Action<SlidePart>? configure = null)
    {
        var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        if (configure is not null)
        {
            stream.Position = 0;
            using var document = PresentationDocument.Open(stream, true);
            configure(Assert.Single(SlidesTestDeck.OrderedSlides(document)));
        }
        return stream;
    }

    private static BrowserShape Project(MemoryStream stream, int id) =>
        Assert.Single(Read(stream).Slides[0].Shapes, shape => shape.Id == id);

    private static BrowserDeck Read(MemoryStream stream)
    {
        stream.Position = 0;
        return BrowserSlides.Read(stream);
    }

    private static MemoryStream Edit(MemoryStream stream, BrowserSlideEdit edit)
    {
        stream.Position = 0;
        return BrowserSlides.Author(stream, edit);
    }

    private static PresentationDocument Open(MemoryStream stream)
    {
        stream.Position = 0;
        return PresentationDocument.Open(stream, false);
    }

    private static PresentationDocument OpenValidated(MemoryStream stream)
    {
        var document = Open(stream);
        Assert.Empty(new OpenXmlValidator().Validate(document));
        return document;
    }
}
