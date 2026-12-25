using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesArtworkTests
{
    [Fact]
    public void ComposesNestedTransformsAndKeepsGroupedArtworkInPackageOrder()
    {
        var source = DeckWithArtwork();
        using var stream = new MemoryStream(source);
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.False(slide.HasUnsupportedContent);
        Assert.Equal([SlidesTestDeck.TextShapeId, 11, 12, 14, 8], slide.Shapes.Select(shape => shape.Id));
        var path = slide.Shapes[2];
        Assert.Equal(284, path.X, 8);
        Assert.Equal(262, path.Y, 8);
        var matrix = Assert.IsType<BrowserSlideMatrix>(path.GroupMatrix);
        Assert.Equal(2, matrix.A, 8);
        Assert.Equal(0, matrix.B, 8);
        Assert.Equal(0, matrix.C, 8);
        Assert.Equal(2, matrix.D, 8);
        var drawing = Assert.IsType<BrowserSlideDrawing>(path.Drawing);
        Assert.Equal("custom", drawing.Geometry);
        Assert.Collection(drawing.Paths!,
            fill =>
            {
                Assert.Equal("M0 0 L20 0 Q20 8 10 8 Z", fill.Data);
                Assert.True(fill.Fill);
                Assert.False(fill.Stroke);
            },
            stroke =>
            {
                Assert.Equal("M0 0 C4 8 16 8 20 0 ", stroke.Data);
                Assert.False(stroke.Fill);
                Assert.True(stroke.Stroke);
            });
        var gradient = Assert.IsType<BrowserSlideGradient>(drawing.Gradient);
        Assert.Equal(45, gradient.Angle);
        Assert.True(gradient.Scaled);
        Assert.Equal([new(0, "#ff0000"), new(.5, "#00ff0080"), new(1, "#0000ff")], gradient.Stops);
        Assert.Equal("Group label", Assert.Single(path.Paragraphs).Text);
        Assert.False(Assert.Single(path.Paragraphs).ReadOnly);
        Assert.Equal([9u, 10u], Assert.IsType<uint[]>(path.GroupPath));

        stream.Position = 0;
        using var saved = BrowserSlides.Apply(stream, [new(0, SlidesTestDeck.TextShapeId, 0, "Changed title")]);
        var reopened = Assert.Single(BrowserSlides.Read(saved).Slides);
        Assert.Equal("Changed title", reopened.Shapes[0].Paragraphs[0].Text);
        Assert.Equal(path.GroupMatrix, reopened.Shapes[2].GroupMatrix);
        Assert.Equal(drawing.Paths, reopened.Shapes[2].Drawing!.Paths);

        saved.Position = 0;
        using var originalZip = new ZipArchive(new MemoryStream(source));
        using var savedZip = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(originalZip.Entries.Select(entry => entry.FullName).Order(),
            savedZip.Entries.Select(entry => entry.FullName).Order());
        var changed = originalZip.Entries.Where(entry => !Bytes(entry).SequenceEqual(Bytes(savedZip.GetEntry(entry.FullName)!)));
        var changedSlide = Assert.Single(changed);
        Assert.StartsWith("ppt/slides/slide", changedSlide.FullName);
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        using var originalXml = changedSlide.Open();
        using var savedXml = savedZip.GetEntry(changedSlide.FullName)!.Open();
        var originalGroup = XDocument.Load(originalXml).Descendants(p + "grpSp").First();
        var savedGroup = XDocument.Load(savedXml).Descendants(p + "grpSp").First();
        Assert.True(XNode.DeepEquals(originalGroup, savedGroup));

        saved.Position = 0;
        using var document = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Fact]
    public void EditsNestedTextAndFormattingInPlace()
    {
        var source = DeckWithArtwork(edit: group =>
        {
            var label = GroupLabel(group);
            var run = Assert.Single(label.TextBody!.Descendants<A.Run>());
            run.RunProperties = new A.RunProperties { Language = "da-DK", Underline = A.TextUnderlineValues.Single };
        });
        using var originalStream = new MemoryStream(source);
        var originalSlide = Assert.Single(BrowserSlides.Read(originalStream).Slides);
        var originalLabel = Assert.Single(originalSlide.Shapes, shape => shape.Id == 12);
        var patch = new BrowserSlideFormat(Italic: true, FontSize: 28, Color: "#456789", Align: "right");

        originalStream.Position = 0;
        using var saved = BrowserSlides.Apply(originalStream, [new(0, 12, 0, "Updated group label", patch)]);
        var slide = Assert.Single(BrowserSlides.Read(saved).Slides);
        var label = Assert.Single(slide.Shapes, shape => shape.Id == 12);
        Assert.Equal(originalLabel.GroupPath, label.GroupPath);
        Assert.Equal(originalLabel.GroupMatrix, label.GroupMatrix);
        Assert.Equal((originalLabel.X, originalLabel.Y, originalLabel.Width, originalLabel.Height),
            (label.X, label.Y, label.Width, label.Height));
        var paragraph = Assert.Single(label.Paragraphs);
        Assert.Equal("Updated group label", paragraph.Text);
        Assert.False(paragraph.ReadOnly);
        var originalFormat = originalLabel.Paragraphs[0].Format!;
        Assert.Equal(patch with
        {
            Bold = originalFormat.Bold,
            Underline = originalFormat.Underline,
            FontFamily = originalFormat.FontFamily
        }, paragraph.Format);

        saved.Position = 0;
        originalStream.Position = 0;
        using var before = PresentationDocument.Open(originalStream, false);
        using var after = PresentationDocument.Open(saved, false);
        Assert.Empty(new OpenXmlValidator().Validate(after));
        var oldSlide = Assert.Single(SlidesTestDeck.OrderedSlides(before)).Slide!;
        var newSlide = Assert.Single(SlidesTestDeck.OrderedSlides(after)).Slide!;
        var oldBody = GroupLabel(Assert.Single(oldSlide.CommonSlideData!.ShapeTree!.Elements<P.GroupShape>())).TextBody!;
        var newBody = GroupLabel(Assert.Single(newSlide.CommonSlideData!.ShapeTree!.Elements<P.GroupShape>())).TextBody!;
        var properties = Assert.Single(newBody.Descendants<A.Run>()).RunProperties!;
        Assert.Equal("da-DK", properties.Language!.Value);
        Assert.Equal(A.TextUnderlineValues.Single, properties.Underline!.Value);
        newBody.Parent!.ReplaceChild(oldBody.CloneNode(true), newBody);
        Assert.True(XNode.DeepEquals(XElement.Parse(oldSlide.OuterXml), XElement.Parse(newSlide.OuterXml)));
    }

    [Theory]
    [InlineData("hidden ancestor", false)]
    [InlineData("locked ancestor", true)]
    [InlineData("locked shape", true)]
    [InlineData("duplicate group ID", false)]
    [InlineData("duplicate shape ID", false)]
    [InlineData("missing group ID", false)]
    [InlineData("missing shape transform", false)]
    [InlineData("malformed group transform", false)]
    public void RejectsNestedEditsWhenShapeOrAncestryIsIneligible(string condition, bool visible)
    {
        using var stream = new MemoryStream(DeckWithArtwork(edit: group =>
        {
            var inner = Assert.Single(group.Elements<P.GroupShape>());
            var label = GroupLabel(group);
            switch (condition)
            {
                case "hidden ancestor":
                    group.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Hidden = true;
                    break;
                case "locked ancestor":
                    group.NonVisualGroupShapeProperties!.NonVisualGroupShapeDrawingProperties!
                        .GroupShapeLocks = new A.GroupShapeLocks { NoSelection = true };
                    break;
                case "locked shape":
                    label.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!
                        .ShapeLocks = new A.ShapeLocks { NoSelection = true };
                    break;
                case "duplicate group ID":
                    inner.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Id = 9;
                    break;
                case "duplicate shape ID":
                    // This sibling is hidden. Its ID still belongs to the slide.
                    inner.Elements<P.Shape>().Last().NonVisualShapeProperties!.NonVisualDrawingProperties!.Id = 12;
                    break;
                case "missing group ID":
                    group.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Id = null;
                    break;
                case "missing shape transform":
                    label.ShapeProperties!.Transform2D = null;
                    break;
                case "malformed group transform":
                    inner.GroupShapeProperties!.TransformGroup!.SetAttribute(new("rot", "", "invalid"));
                    break;
            }
        }));
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        if (visible)
            Assert.True(Assert.Single(Assert.Single(slide.Shapes, shape => shape.Id == 12).Paragraphs).ReadOnly);
        else
            Assert.DoesNotContain(slide.Shapes, shape => shape.Id == 12);
        stream.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(stream, [new(0, 12, 0, "Blocked")]));
    }

    [Theory]
    [InlineData("<a:arcTo wR=\"guideRadius\" hR=\"5\" stAng=\"0\" swAng=\"5400000\"/>")]
    [InlineData("<a:lnTo><a:pt x=\"guideX\" y=\"50\"/></a:lnTo>")]
    [InlineData("<a:lnTo><a:pt x=\"2147483647\" y=\"50\"/></a:lnTo>")]
    public void UnsupportedPathKeepsSiblingPathAndFallsBackForUnsupportedGradient(string unsupported)
    {
        using var stream = new MemoryStream(DeckWithArtwork(unsupported, "<a:path path=\"circle\"/>"));
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.True(slide.HasUnsupportedContent);
        var shape = Assert.Single(slide.Shapes, shape => shape.Id == 12);
        var drawing = Assert.IsType<BrowserSlideDrawing>(shape.Drawing);
        Assert.False(Assert.Single(drawing.Paths!).Fill);
        Assert.Null(drawing.Gradient);
        Assert.Equal("#ff0000", drawing.Fill);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void InvalidGroupDoesNotProjectChildrenOrHideFollowingArt(int groupWidth)
    {
        using var stream = new MemoryStream(DeckWithArtwork(groupWidth: groupWidth));
        var slide = Assert.Single(BrowserSlides.Read(stream).Slides);
        Assert.True(slide.HasUnsupportedContent);
        Assert.Equal([SlidesTestDeck.TextShapeId, 8], slide.Shapes.Select(shape => shape.Id));
        stream.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(stream, [new(0, 12, 0, "Blocked")]));
    }

    private static byte[] Bytes(ZipArchiveEntry entry)
    {
        using var copy = new MemoryStream();
        using var stream = entry.Open();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static P.Shape GroupLabel(P.GroupShape group) => Assert.Single(group.Descendants<P.Shape>(),
        shape => shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id?.Value == 12);

    private static byte[] DeckWithArtwork(string? pathCommand = null, string? gradientMode = null,
        int groupWidth = 1_905_000, Action<P.GroupShape>? edit = null)
    {
        using var stream = new MemoryStream();
        stream.Write(SlidesTestDeck.CreateWithContent());
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true))
        {
            var slide = Assert.Single(SlidesTestDeck.OrderedSlides(document)).Slide!;
            var tree = slide.CommonSlideData!.ShapeTree!;
            Assert.Single(tree.Descendants<A.Field>()).Parent!.Remove();
            var group = new P.GroupShape($"""
                <p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:nvGrpSpPr><p:cNvPr id="9" name="Outer"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr><a:xfrm rot="5400000" flipH="1">
                    <a:off x="1270000" y="1270000"/><a:ext cx="3810000" cy="2540000"/>
                    <a:chOff x="127000" y="254000"/><a:chExt cx="{groupWidth}" cy="2540000"/>
                  </a:xfrm></p:grpSpPr>
                  <p:grpSp>
                    <p:nvGrpSpPr><p:cNvPr id="10" name="Inner"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                    <p:grpSpPr><a:xfrm flipV="1">
                      <a:off x="381000" y="508000"/><a:ext cx="762000" cy="508000"/>
                      <a:chOff x="63500" y="127000"/><a:chExt cx="762000" cy="254000"/>
                    </a:xfrm></p:grpSpPr>
                    {SimpleShape(11)}
                    <p:sp>
                      <p:nvSpPr><p:cNvPr id="12" name="Path"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                      <p:spPr>
                        <a:xfrm rot="5400000"><a:off x="190500" y="165100"/><a:ext cx="254000" cy="101600"/></a:xfrm>
                        <a:custGeom><a:pathLst>
                          <a:path w="100" h="100" stroke="0"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                            <a:lnTo><a:pt x="100" y="0"/></a:lnTo>
                            {pathCommand ?? "<a:quadBezTo><a:pt x=\"100\" y=\"100\"/><a:pt x=\"50\" y=\"100\"/></a:quadBezTo>"}
                            <a:close/>
                          </a:path>
                          <a:path w="100" h="100" fill="none"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                            <a:cubicBezTo><a:pt x="20" y="100"/><a:pt x="80" y="100"/><a:pt x="100" y="0"/></a:cubicBezTo>
                          </a:path>
                        </a:pathLst></a:custGeom>
                        <a:gradFill rotWithShape="1"><a:gsLst>
                          <a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>
                          <a:gs pos="50000"><a:srgbClr val="00FF00"><a:alpha val="50000"/></a:srgbClr></a:gs>
                          <a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>
                        </a:gsLst>{gradientMode ?? "<a:lin ang=\"2700000\" scaled=\"1\"/>"}</a:gradFill>
                        <a:ln><a:solidFill><a:srgbClr val="101010"/></a:solidFill></a:ln>
                      </p:spPr>
                      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Group label</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                    {SimpleShape(13, " hidden=\"1\"")}
                  </p:grpSp>
                  {SimpleShape(14)}
                </p:grpSp>
                """);
            edit?.Invoke(group);
            tree.InsertBefore(group, Assert.Single(tree.Elements<P.Picture>()));
            slide.Save();
        }
        return stream.ToArray();
    }

    private static string SimpleShape(int id, string attributes = "") => $"""
        <p:sp>
          <p:nvSpPr><p:cNvPr id="{id}" name="Marker"{attributes}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="190500" y="165100"/><a:ext cx="254000" cy="101600"/></a:xfrm>
            <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="080000"/></a:solidFill>
          </p:spPr>
        </p:sp>
        """;
}
