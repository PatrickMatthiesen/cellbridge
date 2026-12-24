using System.IO.Compression;
using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Authentication;
using CellBridge.Client.PowerPoint;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed partial class SlidesTableTests
{
    private const int CollisionId = SlidesTestDeck.TextShapeId;
    private const string SlidePath = "ppt/slides/slide1.xml";
    private static readonly XNamespace PresentationMarkup = "http://schemas.openxmlformats.org/presentationml/2006/main";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SeparatesTheTableAndShapeByChangingOnlyThePlainShapeId(bool tableFirst)
    {
        using var collision = ImportedTable(configure: (_, tree, frame) =>
        {
            frame.NonVisualGraphicFrameProperties!.NonVisualGraphicFrameDrawingProperties!.GraphicFrameLocks =
                new A.GraphicFrameLocks { NoGrouping = true };
            frame.NonVisualGraphicFrameProperties.ApplicationNonVisualDrawingProperties!.Append(
                new P.ApplicationNonVisualDrawingPropertiesExtensionList("""
                    <p:extLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
                      <p:ext uri="{D42A27DB-BD31-4B8C-83A1-F6EECF244321}">
                        <p14:modId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="1579011935"/>
                      </p:ext>
                    </p:extLst>
                    """));
            if (tableFirst)
            {
                var shape = Assert.Single(tree.Elements<P.Shape>());
                shape.TextBody!.Remove();
                frame.Remove();
                tree.InsertBefore(frame, shape);
            }
        });
        var slideId = Assert.Single(BrowserSlides.Read(collision).Slides).SlideId;
        var presentation = PowerPointPresentation.Open(collision.ToArray());
        presentation.SetSlideNotes(slideId, "Preserved notes");
        using var source = new MemoryStream(presentation.ToArray());
        var originalSlide = Assert.Single(BrowserSlides.Read(source).Slides);
        var originalTable = Assert.Single(originalSlide.Shapes, shape => shape.Id == CollisionId).Table!;
        Assert.True(originalTable.TextOnly);
        Assert.True(originalTable.CanSeparateObjects);
        Assert.Contains("\"canSeparateObjects\":true", JsonSerializer.Serialize(originalTable, JsonSerializerOptions.Web));

        var separation = new BrowserSlideEdit("separateTableObjects", 0, CollisionId, SlideId: slideId);
        using var separated = Edit(source, separation);
        var reopened = Assert.Single(BrowserSlides.Read(separated).Slides);
        var reopenedTable = Assert.Single(reopened.Shapes, shape => shape.Id == CollisionId).Table!;
        Assert.True(reopenedTable.CanEdit);
        Assert.False(reopenedTable.TextOnly);
        Assert.DoesNotContain("canSeparateObjects", JsonSerializer.Serialize(reopenedTable, JsonSerializerOptions.Web));
        Assert.Equal("Preserved notes", reopened.Notes!.Text);
        var shapeId = Assert.Single(reopened.Shapes, shape => shape.Id == 2).Id;
        AssertOnlyPlainShapeIdChanged(source, separated, shapeId);
        Assert.Throws<InvalidDataException>(() => Edit(separated, separation));

        using var edited = Apply(separated,
            new("tableFill", 0, CollisionId, Color: "#123456"),
            new("tableInsertRow", 0, CollisionId, Row: 1),
            new("transform", 0, CollisionId, X: 40),
            new("transform", 0, shapeId, X: 75));
        using var withShapeText = tableFirst
            ? Edit(edited, new("shapeText", 0, shapeId, Text: "Separated shape"))
            : BrowserSlides.Apply(edited, [new(0, shapeId, 0, "Separated shape")]);
        withShapeText.Position = 0;
        using var native = PresentationDocument.Open(withShapeText, false);
        var slide = Assert.Single(SlidesTestDeck.OrderedSlides(native));
        var frame = Assert.Single(slide.Slide!.Descendants<P.GraphicFrame>());
        var shapeElement = Assert.Single(slide.Slide.Descendants<P.Shape>());
        Assert.Equal((uint)CollisionId, frame.NonVisualGraphicFrameProperties!.NonVisualDrawingProperties!.Id!.Value);
        Assert.Equal((uint)shapeId, shapeElement.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id!.Value);
        Assert.Equal(40 * 12_700L, frame.Transform!.Offset!.X!.Value);
        Assert.Equal(75 * 12_700L, shapeElement.ShapeProperties!.Transform2D!.Offset!.X!.Value);
        Assert.Contains(shapeElement.Descendants<A.Text>(), text => text.Text == "Separated shape");
        var rows = NativeTable(slide).Elements<A.TableRow>().ToArray();
        Assert.Equal(3, rows.Length);
        Assert.Contains(rows[0].Descendants<A.RgbColorModelHex>(), color => color.Val?.Value == "123456");
    }

    [Fact]
    public void EditsAnEligibleTableFrameInPlaceWithoutChangingTheOtherObjectOrItsId()
    {
        using var source = ImportedTable();
        var slideId = Assert.Single(BrowserSlides.Read(source).Slides).SlideId;
        var move = new BrowserSlideEdit("transform", 0, CollisionId, X: 40, Type: "table", SlideId: slideId);
        Assert.Throws<InvalidDataException>(() => Edit(source, move with { SlideId = slideId + 1 }));
        Assert.Throws<InvalidDataException>(() => Edit(source, move with { Type = null }));
        Assert.Throws<InvalidDataException>(() => Edit(source, move with { Width = 100 }));
        Assert.Throws<InvalidDataException>(() => Edit(source, move with { Kind = "tableDelete" }));
        using var saved = Apply(source, move,
            new("tableColumnWidth", 0, CollisionId, Width: 140, Type: "table", SlideId: slideId),
            new("tableFill", 0, CollisionId, Color: "#123456", Type: "table", SlideId: slideId));
        var table = TableShape(saved);
        Assert.Equal(40d, table.X);
        Assert.Equal(140d, table.Table!.Columns[0]);
        Assert.Equal("#123456", table.Table.Rows[0].Cells[0].Fill);
        Assert.True(table.Table.CanSeparateObjects);
        source.Position = saved.Position = 0;
        using var before = PresentationDocument.Open(source, false);
        using var after = PresentationDocument.Open(saved, false);
        var originalSlide = Assert.Single(SlidesTestDeck.OrderedSlides(before)).Slide!;
        var editedSlide = Assert.Single(SlidesTestDeck.OrderedSlides(after)).Slide!;
        Assert.Equal(Assert.Single(originalSlide.Descendants<P.Shape>()).OuterXml,
            Assert.Single(editedSlide.Descendants<P.Shape>()).OuterXml);
        Assert.Equal(2, editedSlide.Descendants<P.NonVisualDrawingProperties>().Count(p => p.Id?.Value == CollisionId));
    }

    [Theory]
    [InlineData("hidden slide")]
    [InlineData("hidden shape")]
    [InlineData("locked shape")]
    [InlineData("locked table")]
    [InlineData("placeholder")]
    [InlineData("timing")]
    [InlineData("native reference")]
    [InlineData("unknown extension")]
    [InlineData("external relationship")]
    [InlineData("comments")]
    [InlineData("protected deck")]
    [InlineData("signed deck")]
    public void PreservesTextOnlyProjectionWhenSeparationIsUnsafe(string restriction)
    {
        using var source = ImportedTable(configure: (document, tree, frame) =>
        {
            var part = Assert.Single(SlidesTestDeck.OrderedSlides(document));
            var shape = Assert.Single(tree.Elements<P.Shape>()).NonVisualShapeProperties!;
            var frameProperties = frame.NonVisualGraphicFrameProperties!;
            switch (restriction)
            {
                case "hidden slide":
                    part.Slide!.Show = false;
                    break;
                case "hidden shape":
                    shape.NonVisualDrawingProperties!.Hidden = true;
                    break;
                case "locked shape":
                    shape.NonVisualShapeDrawingProperties!.ShapeLocks = new A.ShapeLocks { NoMove = true };
                    break;
                case "locked table":
                    frameProperties.NonVisualGraphicFrameDrawingProperties!.GraphicFrameLocks = new A.GraphicFrameLocks { NoMove = true };
                    break;
                case "placeholder":
                    shape.ApplicationNonVisualDrawingProperties!.PlaceholderShape = new P.PlaceholderShape();
                    break;
                case "timing":
                    part.Slide!.Timing = new P.Timing();
                    break;
                case "native reference":
                    tree.Append(new P.ConnectionShape($"""
                        <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                          <p:nvCxnSpPr><p:cNvPr id="9" name="Line"/>
                            <p:cNvCxnSpPr><a:stCxn id="{CollisionId}" idx="0"/></p:cNvCxnSpPr><p:nvPr/>
                          </p:nvCxnSpPr><p:spPr/>
                        </p:cxnSp>
                        """));
                    break;
                case "unknown extension":
                    frameProperties.ApplicationNonVisualDrawingProperties!.Append(
                        new P.ApplicationNonVisualDrawingPropertiesExtensionList("""
                            <p:extLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
                              <p:ext uri="{D42A27DB-BD31-4B8C-83A1-F6EECF244321}"><extra xmlns="urn:unsupported"/></p:ext>
                            </p:extLst>
                            """));
                    break;
                case "external relationship":
                    part.AddHyperlinkRelationship(new Uri("https://example.com/"), true);
                    break;
                case "comments":
                    part.AddNewPart<SlideCommentsPart>().CommentList = new P.CommentList();
                    break;
                case "protected deck":
                    document.PresentationPart!.Presentation!.ModificationVerifier = new P.ModificationVerifier();
                    break;
            }
        });
        if (restriction == "signed deck")
        {
            using var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true);
            zip.CreateEntry("_xmlsignatures/origin.sigs");
        }
        source.Position = 0;
        var slide = Assert.Single(BrowserSlides.Read(source).Slides);
        var table = Assert.Single(slide.Shapes, shape => shape.Id == CollisionId).Table!;
        Assert.True(table.TextOnly);
        Assert.False(table.CanSeparateObjects);
        Assert.Throws<InvalidDataException>(() =>
            Edit(source, new("transform", 0, CollisionId, X: 40, Type: "table", SlideId: slide.SlideId)));
        Assert.Throws<InvalidDataException>(() =>
            Edit(source, new("separateTableObjects", 0, CollisionId, SlideId: slide.SlideId)));
    }

    [Fact]
    public async Task SeparatesOnlyAtTheMatchingSlideAndPackageVersion()
    {
        await using var fixture = await BrowserEditorFixture.StartAsync();
        const string ownerName = "table-separation-owner";
        using var owner = await fixture.SignInAsync(ownerName);
        using var source = ImportedTable();
        var actor = new CellBridgeActor(new(ownerName, ownerName, ownerName), CanCreate: true);
        var seeded = await fixture.Service.CreateAsync("/shared/Collision.pptx", source.ToArray(), actor);
        Assert.NotNull(seeded);
        var path = $"/api/slides/{seeded.ResourceId:D}";
        var initial = await owner.GetFromJsonAsync<JsonElement>(path);
        var slideId = Assert.Single(initial.GetProperty("deck").GetProperty("slides").EnumerateArray())
            .GetProperty("slideId").GetUInt32();
        using (var wrongSlide = await Post(initial, new { kind = "separateTableObjects", slide = 0, slideId = slideId + 1, shape = CollisionId }))
            Assert.Equal(HttpStatusCode.UnprocessableEntity, wrongSlide.StatusCode);

        using (var extra = await Post(initial,
            new { kind = "separateTableObjects", slide = 0, slideId, shape = CollisionId, x = 20 }))
            Assert.Equal(HttpStatusCode.UnprocessableEntity, extra.StatusCode);

        using var text = await Post(initial, new { kind = "tableText", slide = 0, shape = CollisionId, text = "Updated cell" });
        Assert.Equal(HttpStatusCode.OK, text.StatusCode);
        var current = await text.Content.ReadFromJsonAsync<JsonElement>();
        var edit = new { kind = "separateTableObjects", slide = 0, slideId, shape = CollisionId };
        using var stale = await Post(initial, edit);
        Assert.Equal(HttpStatusCode.Conflict, stale.StatusCode);
        using var saved = await Post(current, edit);
        Assert.Equal(HttpStatusCode.OK, saved.StatusCode);

        async Task<HttpResponseMessage> Post(JsonElement view, object command)
        {
            using var request = new HttpRequestMessage(HttpMethod.Post, path)
            {
                Content = JsonContent.Create(new { version = view.GetProperty("version").GetString(), edit = command })
            };
            request.Headers.Add(AuthenticationServices.AntiforgeryHeader, view.GetProperty("csrfToken").GetString());
            return await owner.SendAsync(request);
        }
    }

    private static void AssertOnlyPlainShapeIdChanged(Stream original, Stream separated, int shapeId)
    {
        original.Position = separated.Position = 0;
        using var before = new ZipArchive(original, ZipArchiveMode.Read, leaveOpen: true);
        using var after = new ZipArchive(separated, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(before.Entries.Select(entry => entry.FullName).Order(), after.Entries.Select(entry => entry.FullName).Order());
        foreach (var entry in before.Entries)
        {
            using var oldBytes = entry.Open();
            using var newBytes = after.GetEntry(entry.FullName)!.Open();
            if (entry.FullName == SlidePath)
            {
                var oldSlide = XDocument.Load(oldBytes);
                var newSlide = XDocument.Load(newBytes);
                var properties = Assert.Single(newSlide.Descendants(PresentationMarkup + "sp")
                    .Elements(PresentationMarkup + "nvSpPr").Elements(PresentationMarkup + "cNvPr"));
                Assert.Equal(shapeId, (int?)properties.Attribute("id"));
                properties.SetAttributeValue("id", CollisionId);
                Assert.True(XNode.DeepEquals(oldSlide, newSlide));
            }
            else
            {
                using var oldContents = new MemoryStream();
                using var newContents = new MemoryStream();
                oldBytes.CopyTo(oldContents);
                newBytes.CopyTo(newContents);
                Assert.Equal(oldContents.ToArray(), newContents.ToArray());
            }
        }
    }
}
