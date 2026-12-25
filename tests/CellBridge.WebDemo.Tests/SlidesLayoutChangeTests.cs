using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.PowerPoint;
using CellBridge.Editors.AspNetCore;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesLayoutChangeTests
{
    [Theory]
    [InlineData("title", "Subtitle,Title")]
    [InlineData("titleContent", "Content,Title")]
    [InlineData("section", "Subtitle,Title")]
    [InlineData("twoContent", "Content,Content,Title")]
    [InlineData("comparison", "Content,Content,Heading,Heading,Title")]
    [InlineData("titleOnly", "Title")]
    [InlineData("blank", "")]
    [InlineData("contentCaption", "Caption,Content,Title")]
    public void ChangesAnExistingBlankSlideToEveryGalleryType(string type, string labels)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        var before = Assert.Single(Read(source).Slides);
        Assert.True(before.CanChangeLayout);
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""{"kind":"slideLayout","slide":0,"type":"{{type}}"}""", JsonSerializerOptions.Web)!;
        using var changed = Edit(source, edit);
        var after = Assert.Single(Read(changed).Slides);
        Assert.Equal(before.SlideId, after.SlideId);
        Assert.True(after.CanChangeLayout);
        Assert.Equal(labels, string.Join(",", after.Shapes.Select(shape => shape.Placeholder).Order()));
        Assert.All(after.Shapes, shape =>
        {
            Assert.True(shape.Id > 0);
            Assert.False(Assert.Single(shape.Paragraphs).ReadOnly);
        });
        Validate(changed);
    }

    [Fact]
    public void PreservesRichFieldsAndArtworkWhileDroppingOnlyPristineEmptyFields()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var gallery = Edit(source, new("slideLayout", 0, Type: "comparison"));
        var before = Assert.Single(Read(gallery).Slides);
        var originalTitle = Shape(before, SlidesTestDeck.TextShapeId);
        Assert.Null(originalTitle.Placeholder);
        var title = Assert.Single(before.Shapes, shape => shape.Placeholder == "Title");
        var content = before.Shapes.Where(shape => shape.Placeholder == "Content").OrderBy(shape => shape.X).ToArray();
        var headings = before.Shapes.Where(shape => shape.Placeholder == "Heading").OrderBy(shape => shape.X).ToArray();
        gallery.Position = 0;
        using var written = BrowserSlides.Apply(gallery,
        [
            new(0, title.Id, 0, "Agenda", new(Bold: true, Italic: true, Color: "#804020", FontSize: 33)),
            new(0, content[0].Id, 0, "First line\nSecond line"),
            new(0, headings[1].Id, 0, "Keep this heading")
        ]);
        using var painted = Edit(written, new("shapeFill", 0, content[1].Id, Color: "#123456"));
        using var table = Edit(painted, new("tableInsert", 0, Rows: 2, Columns: 2));
        var tableId = Assert.Single(Read(table).Slides[0].Shapes, shape => shape.Table is not null).Id;
        using var populatedTable = Edit(table, new("tableText", 0, tableId, Text: "Preserved cell"));
        var presentation = PowerPointPresentation.Open(populatedTable.ToArray());
        presentation.SetSlideNotes(before.SlideId, "Keep these speaker notes");
        using var enriched = EditableCopy(presentation.ToArray());
        using (var document = PresentationDocument.Open(enriched, true))
            AddChart(Assert.Single(SlidesTestDeck.OrderedSlides(document)));

        using var titleOnly = Edit(enriched, new("slideLayout", 0, Type: "titleOnly"));
        var after = Assert.Single(Read(titleOnly).Slides);
        Assert.Equal(before.SlideId, after.SlideId);
        Assert.Equal("Keep these speaker notes", after.Notes?.Text);
        Assert.Equal("Title", Shape(after, title.Id).Placeholder);
        Assert.Equal("Agenda", Shape(after, title.Id).Paragraphs[0].Text);
        Assert.Null(Shape(after, originalTitle.Id).Placeholder);
        Assert.Equal("Original title", Shape(after, originalTitle.Id).Paragraphs[0].Text);
        Assert.Null(Shape(after, content[0].Id).Placeholder);
        Assert.Equal("First line\nSecond line", Shape(after, content[0].Id).Paragraphs[0].Text);
        Assert.Null(Shape(after, headings[1].Id).Placeholder);
        Assert.Equal("Keep this heading", Shape(after, headings[1].Id).Paragraphs[0].Text);
        Assert.Equal("#123456", Shape(after, content[1].Id).Drawing?.Fill, ignoreCase: true);
        Assert.DoesNotContain(after.Shapes, shape => shape.Id == headings[0].Id);
        Assert.Contains("Preserved cell", NativeTableText(titleOnly));
        AssertUnchangedPartsAndObjects(enriched, titleOnly, title.Id, content[0].Id, content[1].Id, headings[1].Id);

        using var blank = Edit(titleOnly, new("slideLayout", 0, Type: "blank"));
        var blankView = Assert.Single(Read(blank).Slides);
        Assert.All(blankView.Shapes, shape => Assert.Null(shape.Placeholder));
        Assert.Equal("Agenda", Shape(blankView, title.Id).Paragraphs[0].Text);
        using var columns = Edit(blank, new("slideLayout", 0, Type: "twoContent"));
        var columnsView = Assert.Single(Read(columns).Slides);
        Assert.Equal("Title", Shape(columnsView, title.Id).Placeholder);
        Assert.Equal("Content", Shape(columnsView, content[0].Id).Placeholder);
        Assert.Equal("Content", Shape(columnsView, content[1].Id).Placeholder);
        Assert.Null(Shape(columnsView, headings[1].Id).Placeholder);
    }

    [Fact]
    public void RebindsNativeFieldsAndRetainsTheSlideRelationshipId()
    {
        using var source = EditableCopy(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using (var document = PresentationDocument.Open(source, true))
        {
            var prototype = Assert.Single(SlidesTestDeck.OrderedSlides(document)).SlideLayoutPart!;
            AddLayout(prototype, P.SlideLayoutValues.Object, 2147483650,
                (P.PlaceholderValues.Title, 0, 0), (P.PlaceholderValues.Object, 12, 100000));
            AddLayout(prototype, P.SlideLayoutValues.TwoObjects, 2147483651,
                (P.PlaceholderValues.Title, 0, 0), (P.PlaceholderValues.Object, 21, 100000),
                (P.PlaceholderValues.Object, 22, 4000000));
        }

        using var inserted = Edit(source, new("slideInsert", 0, Type: "titleContent"));
        var before = Read(inserted).Slides[1];
        var content = Assert.Single(before.Shapes, shape => shape.Placeholder == "Content");
        inserted.Position = 0;
        using var written = BrowserSlides.Apply(inserted, [new(1, content.Id, 0, "Left column")]);
        using var changed = Edit(written, new("slideLayout", 1, Type: "twoContent"));
        var after = Read(changed).Slides[1];
        Assert.Equal(before.SlideId, after.SlideId);
        Assert.True(after.CanChangeLayout);
        var left = Shape(after, content.Id);
        Assert.Equal("Left column", left.Paragraphs[0].Text);
        Assert.True(left.Width < content.Width);

        written.Position = 0;
        changed.Position = 0;
        using var originalPackage = PresentationDocument.Open(written, false);
        using var updatedPackage = PresentationDocument.Open(changed, false);
        var original = SlidesTestDeck.OrderedSlides(originalPackage)[1];
        var updated = SlidesTestDeck.OrderedSlides(updatedPackage)[1];
        Assert.Equal(original.Uri, updated.Uri);
        Assert.Equal(original.GetIdOfPart(original.SlideLayoutPart!), updated.GetIdOfPart(updated.SlideLayoutPart!));
        Assert.Equal(original.SlideLayoutPart!.SlideMasterPart!.Uri, updated.SlideLayoutPart!.SlideMasterPart!.Uri);
        Assert.Equal(P.SlideLayoutValues.Object, original.SlideLayoutPart.SlideLayout!.Type!.Value);
        Assert.Equal(P.SlideLayoutValues.TwoObjects, updated.SlideLayoutPart.SlideLayout!.Type!.Value);
        Assert.Equal(new uint[] { 0, 21, 22 },
            updated.Slide!.Descendants<P.PlaceholderShape>().Select(field => field.Index!.Value).Order());
        var moved = Assert.Single(updated.Slide.Descendants<P.Shape>(), shape =>
            shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id!.Value == (uint)content.Id);
        Assert.Equal(21u, moved.Descendants<P.PlaceholderShape>().Single().Index!.Value);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(updatedPackage));
    }

    [Fact]
    public void ChangesAnUntypedEmptyLayoutWithoutReplacingItsNativeParts()
    {
        using var source = EditableCopy(SlidesTestDeck.CreateWithContent());
        using (var document = PresentationDocument.Open(source, true))
        {
            var original = Assert.Single(SlidesTestDeck.OrderedSlides(document)).SlideLayoutPart!;
            AddLayout(original, P.SlideLayoutValues.Object, 2147483650,
                (P.PlaceholderValues.Title, 0, 0), (P.PlaceholderValues.Object, 12, 100000));
            original.SlideLayout!.Type = null;
            original.SlideLayout.Preserve = true;
            original.SlideLayout.CommonSlideData!.Name = "DEFAULT";
            original.SlideLayout.CommonSlideData.Background = new P.Background(
                new P.BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" })));
        }

        var before = Assert.Single(Read(source).Slides);
        Assert.True(before.CanChangeLayout);
        Assert.Equal("#123456", before.Background);
        using var changed = Edit(source, new("slideLayout", 0, Type: "titleContent"));
        var after = Assert.Single(Read(changed).Slides);
        Assert.Equal(before.SlideId, after.SlideId);
        Assert.Equal(before.Background, after.Background);
        Assert.True(after.CanChangeLayout);
        Assert.Equal("Original title", Shape(after, SlidesTestDeck.TextShapeId).Paragraphs[0].Text);
        Assert.Null(Shape(after, SlidesTestDeck.TextShapeId).Placeholder);
        var added = after.Shapes.Where(shape => before.Shapes.All(original => original.Id != shape.Id)).ToArray();
        Assert.Equal(new[] { "Content", "Title" }, added.Select(shape => shape.Placeholder).Order());
        Assert.All(added, shape => Assert.False(Assert.Single(shape.Paragraphs).ReadOnly));
        AssertUnchangedPartsAndObjects(source, changed, SlidesTestDeck.TextShapeId);

        changed.Position = 0;
        var title = Assert.Single(added, shape => shape.Placeholder == "Title");
        using var written = BrowserSlides.Apply(changed, [new(0, title.Id, 0, "New title")]);
        using var rearranged = Edit(written, new("slideLayout", 0, Type: "twoContent"));
        Assert.Equal("New title", Shape(Assert.Single(Read(rearranged).Slides), title.Id).Paragraphs[0].Text);
        AssertUnchangedPartsAndObjects(source, rearranged, SlidesTestDeck.TextShapeId);
        rearranged.Position = 0;
        using var reopened = PresentationDocument.Open(rearranged, false);
        var native = Assert.Single(SlidesTestDeck.OrderedSlides(reopened));
        Assert.Null(native.SlideLayoutPart!.SlideLayout!.Type);
        Assert.Empty(native.Slide!.Descendants<P.PlaceholderShape>());
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(reopened));
    }

    [Theory]
    [InlineData("layout artwork")]
    [InlineData("unregistered layout")]
    [InlineData("layout hyperlink")]
    [InlineData("native slide field")]
    public void RejectsUntypedLayoutsOutsideTheVerifiedEmptyCase(string problem)
    {
        using var source = EditableCopy(SlidesTestDeck.CreateWithContent());
        using (var document = PresentationDocument.Open(source, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var layout = slide.SlideLayoutPart!;
            var title = Assert.Single(slide.Slide!.CommonSlideData!.ShapeTree!.Elements<P.Shape>());
            layout.SlideLayout!.Type = null;
            switch (problem)
            {
                case "layout artwork":
                    layout.SlideLayout.CommonSlideData!.ShapeTree!.Append(title.CloneNode(true));
                    break;
                case "unregistered layout":
                    layout.SlideMasterPart!.SlideMaster!.SlideLayoutIdList!.RemoveAllChildren();
                    break;
                case "layout hyperlink":
                    layout.AddHyperlinkRelationship(new Uri("https://example.test/"), isExternal: true);
                    break;
                case "native slide field":
                    title.NonVisualShapeProperties!.ApplicationNonVisualDrawingProperties!
                        .Append(new P.PlaceholderShape { Type = P.PlaceholderValues.Title });
                    break;
            }
        }

        var original = source.ToArray();
        Assert.False(Assert.Single(Read(source).Slides).CanChangeLayout);
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", 0, Type: "titleContent")));
        Assert.Equal(original, source.ToArray());
    }

    [Theory]
    [InlineData("protected")]
    [InlineData("transition")]
    [InlineData("custom layout")]
    [InlineData("shape reference")]
    public void RejectsUnsupportedSlidesWithoutChangingTheInput(string issue)
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        using var gallery = Edit(source, new("slideInsert", 0, Type: "titleContent"));
        var titleId = Assert.Single(Read(gallery).Slides[1].Shapes, shape => shape.Placeholder == "Title").Id;
        using var modified = EditableCopy(gallery.ToArray());
        using (var document = PresentationDocument.Open(modified, true))
        {
            var slide = SlidesTestDeck.OrderedSlides(document)[1];
            switch (issue)
            {
                case "protected":
                    document.PresentationPart!.Presentation!.ModificationVerifier = new P.ModificationVerifier();
                    break;
                case "transition":
                    slide.Slide!.Transition = new P.Transition();
                    break;
                case "custom layout":
                    slide.SlideLayoutPart!.SlideLayout!.Type = P.SlideLayoutValues.Custom;
                    break;
                case "shape reference":
                    slide.Slide!.CommonSlideData!.ShapeTree!.Append(new P.ConnectionShape($$"""
                        <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                          <p:nvCxnSpPr><p:cNvPr id="10" name="Connector"/>
                            <p:cNvCxnSpPr><a:stCxn id="{{titleId}}" idx="0"/></p:cNvCxnSpPr><p:nvPr/>
                          </p:nvCxnSpPr>
                          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm>
                            <a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr>
                        </p:cxnSp>
                        """));
                    break;
            }
        }
        var bytes = modified.ToArray();
        Assert.False(Read(modified).Slides[1].CanChangeLayout);
        Assert.Throws<InvalidDataException>(() => Edit(modified, new("slideLayout", 1, Type: "blank")));
        Assert.Equal(bytes, modified.ToArray());
    }

    [Fact]
    public void RejectsMissingAndUnknownTypesAndInvalidSlideIndexes()
    {
        using var source = new MemoryStream(OfficeDocumentTemplates.CreatePowerPointPresentation());
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", 0)));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", 0, Type: "obj")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", 0, Type: "Blank")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", 0, Type: "blank", Text: "Unexpected")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", 1, Type: "blank")));
        Assert.Throws<InvalidDataException>(() => Edit(source, new("slideLayout", -1, Type: "blank")));
    }

    private static BrowserShape Shape(BrowserSlide slide, int id) => Assert.Single(slide.Shapes, shape => shape.Id == id);

    private static string[] NativeTableText(Stream stream)
    {
        stream.Position = 0;
        using var document = PresentationDocument.Open(stream, false);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document));
        return Assert.Single(slide.Slide!.Descendants<A.Table>()).Descendants<A.Text>().Select(text => text.Text).ToArray();
    }

    private static void AssertUnchangedPartsAndObjects(Stream input, Stream output, params int[] fieldIds)
    {
        input.Position = 0;
        output.Position = 0;
        using var before = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
        using var after = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true);
        const string slidePath = "ppt/slides/slide1.xml";
        Assert.Equal(before.Entries.Select(entry => entry.FullName).Order(), after.Entries.Select(entry => entry.FullName).Order());
        foreach (var original in before.Entries.Where(entry => entry.FullName != slidePath))
        {
            using var stream = original.Open();
            using var changed = after.GetEntry(original.FullName)!.Open();
            using var bytes = new MemoryStream();
            using var otherBytes = new MemoryStream();
            stream.CopyTo(bytes);
            changed.CopyTo(otherBytes);
            Assert.Equal(bytes.ToArray(), otherBytes.ToArray());
        }

        using var oldSlide = before.GetEntry(slidePath)!.Open();
        using var newSlide = after.GetEntry(slidePath)!.Open();
        var originalXml = XDocument.Load(oldSlide);
        var updatedXml = XDocument.Load(newSlide);
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        foreach (var name in new[] { "pic", "graphicFrame" })
            Assert.Equal(originalXml.Descendants(p + name).Select(element => element.ToString()),
                updatedXml.Descendants(p + name).Select(element => element.ToString()));
        foreach (var id in fieldIds)
            Assert.True(XNode.DeepEquals(TextBody(originalXml, id), TextBody(updatedXml, id)));

        XElement TextBody(XDocument xml, int id) => Assert.Single(xml.Descendants(p + "cNvPr"),
            element => (int?)element.Attribute("id") == id).Parent!.Parent!.Element(p + "txBody")!;
    }

    private static void AddChart(SlidePart slide)
    {
        const string relationship = "rIdPreservedChart";
        var chart = slide.AddNewPart<ChartPart>(relationship);
        chart.ChartSpace = new C.ChartSpace(new C.Chart(new C.PlotArea(new C.PieChart())));
        slide.Slide!.CommonSlideData!.ShapeTree!.Append(new P.GraphicFrame($$"""
            <p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvGraphicFramePr><p:cNvPr id="90" name="Preserved chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="914400" y="1828800"/><a:ext cx="3657600" cy="2743200"/></p:xfrm>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="{{relationship}}"/>
              </a:graphicData></a:graphic>
            </p:graphicFrame>
            """));
    }

    private static void AddLayout(SlideLayoutPart prototype, P.SlideLayoutValues type, uint id,
        params (P.PlaceholderValues Type, uint Index, long X)[] fields)
    {
        var master = prototype.SlideMasterPart!;
        var layout = master.AddNewPart<SlideLayoutPart>();
        layout.AddPart(master);
        layout.SlideLayout = (P.SlideLayout)prototype.SlideLayout!.CloneNode(true);
        layout.SlideLayout.Type = type;
        var tree = layout.SlideLayout.CommonSlideData!.ShapeTree!;
        uint shapeId = 2;
        foreach (var field in fields)
            tree.Append(new P.Shape(
                new P.NonVisualShapeProperties(new P.NonVisualDrawingProperties { Id = shapeId++, Name = "Native field" },
                    new P.NonVisualShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties(new P.PlaceholderShape { Type = field.Type, Index = field.Index })),
                new P.ShapeProperties(new A.Transform2D(new A.Offset { X = field.X, Y = 914400 },
                    new A.Extents { Cx = 4000000, Cy = 914400 })),
                new P.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph())));
        master.SlideMaster!.SlideLayoutIdList!.Append(new P.SlideLayoutId { Id = id, RelationshipId = master.GetIdOfPart(layout) });
    }

    private static MemoryStream EditableCopy(byte[] bytes)
    {
        var stream = new MemoryStream();
        stream.Write(bytes);
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream Edit(Stream input, BrowserSlideEdit edit)
    {
        input.Position = 0;
        return BrowserSlides.Author(input, edit);
    }

    private static BrowserDeck Read(Stream input)
    {
        input.Position = 0;
        return BrowserSlides.Read(input);
    }

    private static void Validate(Stream input)
    {
        input.Position = 0;
        using var document = PresentationDocument.Open(input, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document));
    }
}
