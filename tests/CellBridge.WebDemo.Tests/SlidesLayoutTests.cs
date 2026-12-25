using CellBridge.Client.PowerPoint;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesLayoutTests
{
    [Theory]
    [InlineData("title", "Title", "Subtitle")]
    [InlineData("titleContent", "Title", "Content")]
    [InlineData("section", "Title", "Subtitle")]
    [InlineData("twoContent", "Title", "Content", "Content")]
    [InlineData("comparison", "Title", "Heading", "Heading", "Content", "Content")]
    [InlineData("titleOnly", "Title")]
    [InlineData("contentCaption", "Title", "Caption", "Content")]
    public void InsertsEditableLayoutsThatRoundTrip(string layout, params string[] labels)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Author(source, new("slideInsert", 0, Type: layout));
        var deck = Read(inserted);
        Assert.Equal(2, deck.Slides.Length);
        var slide = deck.Slides[1];
        var shapes = slide.Shapes;
        Assert.Equal(labels.Order(), shapes.Select(shape => shape.Placeholder).Order());
        Assert.Equal(shapes.Length, shapes.Select(shape => shape.Id).Distinct().Count());
        Assert.All(shapes, shape =>
        {
            Assert.True(shape.Id > 0);
            Assert.InRange(shape.X, 0, deck.Width);
            Assert.InRange(shape.Y, 0, deck.Height);
            Assert.InRange(shape.Width, 0.01, deck.Width - shape.X + 0.01);
            Assert.InRange(shape.Height, 0.01, deck.Height - shape.Y + 0.01);
            var paragraph = Assert.Single(shape.Paragraphs);
            Assert.False(paragraph.ReadOnly);
            Assert.Empty(paragraph.Text);
        });
        AssertLayoutPositions(layout, shapes);

        inserted.Position = 0;
        using (var document = PresentationDocument.Open(inserted, false))
        {
            var slidePart = SlidesTestDeck.OrderedSlides(document)[1];
            Assert.Equal(labels.Length, slidePart.Slide!.Descendants<P.Shape>().Count());
            Assert.All(SlidesTestDeck.TextOf(slidePart), text => Assert.Empty(text));
        }

        var changes = shapes.Select(shape => new BrowserSlideChange(1, shape.Id, 0,
            $"Example {shape.Placeholder} {shape.Id}")).ToArray();
        inserted.Position = 0;
        using var edited = BrowserSlides.Apply(inserted, changes);
        using var reopened = new MemoryStream(edited.ToArray());
        var saved = Read(reopened).Slides[1];
        Assert.Equal(slide.SlideId, saved.SlideId);
        Assert.Equal(shapes.Select(ShapePosition), saved.Shapes.Select(ShapePosition));
        Assert.Equal(changes.Select(change => change.Text), saved.Shapes.Select(shape => Assert.Single(shape.Paragraphs).Text));
        Validate(reopened);
    }

    [Theory]
    [InlineData("title")]
    [InlineData("titleContent")]
    [InlineData("section")]
    [InlineData("twoContent")]
    [InlineData("comparison")]
    [InlineData("titleOnly")]
    [InlineData("blank")]
    [InlineData("contentCaption")]
    public void LinksStandardLayoutsWithEmptyNativeFields(string layout)
    {
        var (type, fields) = StandardLayout(layout);
        using var source = NativeLayoutSource((_, blank, master) =>
        {
            AddNativeLayout(blank, master, type, 2147483650, layout, fields.Reverse());
            if (layout == "blank")
                blank.SlideLayout!.Type = P.SlideLayoutValues.TitleOnly;
        });
        using var inserted = Author(source, new("slideInsert", 0, Type: layout));
        var deck = Read(inserted);
        Assert.Equal(fields.Length, deck.Slides[1].Shapes.Length);
        Assert.All(deck.Slides[1].Shapes, shape =>
        {
            Assert.NotNull(shape.Placeholder);
            var paragraph = Assert.Single(shape.Paragraphs);
            Assert.False(paragraph.ReadOnly);
            Assert.Empty(paragraph.Text);
        });

        inserted.Position = 0;
        using (var document = PresentationDocument.Open(inserted, false))
        {
            var slides = SlidesTestDeck.OrderedSlides(document);
            var native = slides[1].SlideLayoutPart!;
            Assert.Equal(layout, native.SlideLayout!.CommonSlideData!.Name!.Value);
            Assert.Equal(slides[0].SlideLayoutPart!.SlideMasterPart!.Uri, native.SlideMasterPart!.Uri);
            Assert.Equal(fields.Select(field => (field.Type, field.Index)), NativeFields(slides[1]));
            Assert.All(slides[1].Slide!.Descendants<P.PlaceholderShape>().Where(field => field.Type?.Value == P.PlaceholderValues.Body),
                field => Assert.Equal(P.PlaceholderSizeValues.Half, field.Size!.Value));
            Assert.Contains(native.SlideLayout.Descendants<A.Text>(), text => text.Text == "Layout prompt");
            Assert.Empty(SlidesTestDeck.TextOf(slides[1]));
            Assert.All(slides[1].Slide!.Descendants<P.Shape>(), shape =>
                Assert.Null(shape.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.TextBox));
        }
        if (layout != "blank")
            AssertLayoutPositions(layout, deck.Slides[1].Shapes);
        Validate(inserted);
    }

    [Fact]
    public void EditsResizesAndDuplicatesNativeFieldsInTheAnchorsMaster()
    {
        var (type, fields) = StandardLayout("comparison");
        using var source = NativeLayoutSource((main, blank, firstMaster) =>
        {
            AddNativeLayout(blank, firstMaster, type, 2147483650, "First comparison", fields);
            var (titleType, titleFields) = StandardLayout("titleOnly");
            AddNativeLayout(blank, firstMaster, titleType, 2147483654, "First title only", titleFields);
            var selected = main.AddNewPart<SlideMasterPart>();
            selected.SlideMaster = (P.SlideMaster)firstMaster.SlideMaster!.CloneNode(true);
            selected.SlideMaster.SlideLayoutIdList!.RemoveAllChildren();
            var selectedTheme = selected.AddNewPart<ThemePart>();
            selectedTheme.Theme = (A.Theme)firstMaster.ThemePart!.Theme!.CloneNode(true);
            selectedTheme.Theme.Name = "Selected theme";
            main.Presentation!.SlideMasterIdList!.Append(new P.SlideMasterId
            {
                Id = 2147483651, RelationshipId = main.GetIdOfPart(selected)
            });
            var selectedBlank = AddNativeLayout(blank, selected, P.SlideLayoutValues.Blank, 2147483652, "Selected blank", []);
            AddNativeLayout(blank, selected, type, 2147483653, "Selected comparison", fields);
            var anchor = main.AddNewPart<SlidePart>();
            anchor.AddPart(selectedBlank);
            anchor.Slide = new P.Slide((P.CommonSlideData)blank.SlideLayout!.CommonSlideData!.CloneNode(true),
                new P.ColorMapOverride(new A.MasterColorMapping()));
            main.Presentation.SlideIdList!.Append(new P.SlideId { Id = 257, RelationshipId = main.GetIdOfPart(anchor) });
        });

        using var fallback = Author(source, new("slideInsert", 1, Type: "titleOnly"));
        fallback.Position = 0;
        using (var document = PresentationDocument.Open(fallback, false))
        {
            var slides = SlidesTestDeck.OrderedSlides(document);
            Assert.Equal(slides[1].SlideLayoutPart!.Uri, slides[2].SlideLayoutPart!.Uri);
            Assert.Empty(NativeFields(slides[2]));
        }
        using var inserted = Author(source, new("slideInsert", 1, Type: "comparison"));
        var original = Read(inserted).Slides[2];
        var shapes = original.Shapes;
        var heading = shapes.First(shape => shape.Placeholder == "Heading");
        var title = Assert.Single(shapes, shape => shape.Placeholder == "Title");
        inserted.Position = 0;
        using var written = BrowserSlides.Apply(inserted, [new(2, heading.Id, 0, "Edited heading")]);
        using var resized = Author(written, new("transform", 2, heading.Id, X: heading.X + 6, Width: heading.Width - 6));
        using var moved = Author(resized, new("moveObjects", 2, Positions:
            [new(heading.Id, heading.X + 6, heading.Y + 3), new(title.Id, title.X, title.Y + 3)]));
        using var duplicated = Author(moved, new("slideDuplicate", 2));
        var deck = Read(duplicated);
        Assert.Equal(4, deck.Slides.Length);
        Assert.Equal(original.SlideId, deck.Slides[2].SlideId);
        Assert.NotEqual(deck.Slides[2].SlideId, deck.Slides[3].SlideId);
        Assert.Equal(deck.Slides[2].Shapes.Select(ShapePosition), deck.Slides[3].Shapes.Select(ShapePosition));
        Assert.Equal("Edited heading", TextAt(deck.Slides[3], heading.Id));
        var movedHeading = Assert.Single(deck.Slides[3].Shapes, shape => shape.Id == heading.Id);
        Assert.Equal(heading.X + 6, movedHeading.X, precision: 4);
        Assert.Equal(heading.Y + 3, movedHeading.Y, precision: 4);
        Assert.Equal(heading.Width - 6, movedHeading.Width, precision: 4);

        duplicated.Position = 0;
        using (var document = PresentationDocument.Open(duplicated, false))
        {
            var slides = SlidesTestDeck.OrderedSlides(document);
            var selectedMaster = slides[1].SlideLayoutPart!.SlideMasterPart!;
            Assert.NotEqual(slides[0].SlideLayoutPart!.SlideMasterPart!.Uri, selectedMaster.Uri);
            Assert.All(slides.Skip(2), slide =>
            {
                Assert.Equal(selectedMaster.Uri, slide.SlideLayoutPart!.SlideMasterPart!.Uri);
                Assert.Equal("Selected comparison", slide.SlideLayoutPart.SlideLayout!.CommonSlideData!.Name!.Value);
                Assert.Equal("Selected theme", slide.SlideLayoutPart.SlideMasterPart!.ThemePart!.Theme!.Name!.Value);
                Assert.Equal(fields.Select(field => (field.Type, field.Index)), NativeFields(slide));
            });
            SlidesTestDeck.AssertOriginalSlide(slides[0], "Original title");
        }
        duplicated.Position = 0;
        using var edited = BrowserSlides.Apply(duplicated, [new(3, heading.Id, 0, "Duplicate heading")]);
        var slidesAfterEdit = Read(edited).Slides;
        Assert.Equal("Edited heading", TextAt(slidesAfterEdit[2], heading.Id));
        Assert.Equal("Duplicate heading", TextAt(slidesAfterEdit[3], heading.Id));
        Validate(edited);
    }

    [Fact]
    public void ReordersNativeComparisonColumnsAndEditsRemainingFieldsAfterDeletion()
    {
        using var source = NativeGallerySource("comparison");
        using var inserted = Author(source, new("slideInsert", 0, Type: "comparison"));
        var shapes = Read(inserted).Slides[1].Shapes;
        var title = Assert.Single(shapes, shape => shape.Placeholder == "Title");
        var headings = shapes.Where(shape => shape.Placeholder == "Heading").OrderBy(shape => shape.X).ToArray();
        var contents = shapes.Where(shape => shape.Placeholder == "Content").OrderBy(shape => shape.X).ToArray();
        var (leftHeading, rightHeading) = (headings[0], headings[1]);
        var (leftContent, rightContent) = (contents[0], contents[1]);
        using var headingInFront = Author(inserted, new("bringToFront", 1, leftHeading.Id));
        using var contentInBack = Author(headingInFront, new("sendToBack", 1, rightContent.Id));
        using var withoutTitle = Author(contentInBack, new("deleteObject", 1, title.Id));
        Assert.Equal(new[] { rightContent.Id, leftContent.Id, rightHeading.Id, leftHeading.Id },
            Read(withoutTitle).Slides[1].Shapes.Select(shape => shape.Id));

        using var moved = Author(withoutTitle, new("moveObjects", 1, Positions:
        [
            new(leftHeading.Id, rightHeading.X, leftHeading.Y + 2),
            new(rightHeading.Id, leftHeading.X, rightHeading.Y + 2),
            new(leftContent.Id, rightContent.X, leftContent.Y + 3),
            new(rightContent.Id, leftContent.X, rightContent.Y + 3)
        ]));
        using var resizedLeft = Author(moved, new("transform", 1, leftContent.Id, Width: leftContent.Width - 5));
        using var withoutLeftHeading = Author(resizedLeft, new("deleteObject", 1, leftHeading.Id));
        using var resizedRight = Author(withoutLeftHeading, new("transform", 1, rightHeading.Id, Width: rightHeading.Width - 7));
        resizedRight.Position = 0;
        using var written = BrowserSlides.Apply(resizedRight,
            [new(1, leftContent.Id, 0, "Left"), new(1, rightHeading.Id, 0, "Right heading"), new(1, rightContent.Id, 0, "Right")]);
        var edited = Read(written).Slides[1];
        Assert.Collection(edited.Shapes,
            shape => AssertField(shape, rightContent, leftContent.X, 3, 0, "Right"),
            shape => AssertField(shape, leftContent, rightContent.X, 3, 5, "Left"),
            shape => AssertField(shape, rightHeading, leftHeading.X, 2, 7, "Right heading"));

        written.Position = 0;
        using (var document = PresentationDocument.Open(written, false))
        {
            var (_, fields) = StandardLayout("comparison");
            Assert.Equal(new[] { fields[4], fields[2], fields[3] }.Select(field => (field.Type, field.Index)),
                NativeFields(SlidesTestDeck.OrderedSlides(document)[1]));
        }
        Validate(written);

        static void AssertField(BrowserShape actual, BrowserShape before, double x, double dy, double dw, string text)
        {
            Assert.Equal(before.Id, actual.Id);
            Assert.Equal(x, actual.X, precision: 4);
            Assert.Equal(before.Y + dy, actual.Y, precision: 4);
            Assert.Equal(before.Width - dw, actual.Width, precision: 4);
            Assert.Equal(text, Assert.Single(actual.Paragraphs).Text);
        }
    }

    [Fact]
    public void KeepsTheSlideEmptyAfterDeletingItsLastNativeField()
    {
        using var source = NativeGallerySource("titleOnly");
        using var inserted = Author(source, new("slideInsert", 0, Type: "titleOnly"));
        var title = Assert.Single(Read(inserted).Slides[1].Shapes);
        using var deleted = Author(inserted, new("deleteObject", 1, title.Id));
        Assert.Empty(Read(deleted).Slides[1].Shapes);
        deleted.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(deleted, [new(1, -1, 0, "Unexpected title")]));
        Validate(deleted);
    }

    [Theory]
    [InlineData("imported")]
    [InlineData("unknownRole")]
    [InlineData("wrongColumn")]
    [InlineData("duplicateIndex")]
    [InlineData("inheritedGeometry")]
    public void RejectsObjectEditsToUnvalidatedNativeFields(string issue)
    {
        using var source = NativeGallerySource("comparison");
        using var inserted = Author(source, new("slideInsert", 0, Type: "comparison"));
        using var modified = new MemoryStream();
        modified.Write(inserted.ToArray());
        modified.Position = 0;
        int id;
        using (var document = PresentationDocument.Open(modified, true))
        {
            var tree = SlidesTestDeck.OrderedSlides(document)[1].Slide!.CommonSlideData!.ShapeTree!;
            var left = tree.Elements<P.Shape>().Single(shape =>
                shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name?.Value == "Left Content");
            var right = tree.Elements<P.Shape>().Single(shape =>
                shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name?.Value == "Right Content");
            var identity = left.NonVisualShapeProperties!.NonVisualDrawingProperties!;
            id = (int)identity.Id!.Value;
            var leftField = Assert.Single(left.Descendants<P.PlaceholderShape>());
            var rightField = Assert.Single(right.Descendants<P.PlaceholderShape>());
            switch (issue)
            {
                case "imported":
                    tree.NonVisualGroupShapeProperties!.NonVisualDrawingProperties!.Name = "Imported shape tree";
                    break;
                case "unknownRole":
                    identity.Name = "Unknown field";
                    break;
                case "wrongColumn":
                    (leftField.Index, rightField.Index) = (rightField.Index, leftField.Index);
                    (leftField.Type, rightField.Type) = (rightField.Type, leftField.Type);
                    break;
                case "duplicateIndex":
                    rightField.Index = leftField.Index;
                    break;
                case "inheritedGeometry":
                    left.ShapeProperties!.Transform2D = null;
                    break;
            }
        }

        Assert.Throws<InvalidDataException>(() => Author(modified, new("transform", 1, id, Width: 200)));
        Assert.Throws<InvalidDataException>(() => Author(modified, new("bringToFront", 1, id)));
        Assert.Throws<InvalidDataException>(() => Author(modified, new("deleteObject", 1, id)));
    }

    [Theory]
    [InlineData("slide", "noSelect", "bringToFront")]
    [InlineData("slide", "noDelete", "deleteObject")]
    [InlineData("slide", "noMove", "bringToFront")]
    [InlineData("slide", "noMove", "moveObjects")]
    [InlineData("slide", "noResize", "transform")]
    [InlineData("layout", "noMove", "bringToFront")]
    [InlineData("master", "noResize", "transform")]
    [InlineData("slide", "connection", "deleteObject")]
    public void PreservesNativeFieldLocksAndSlideReferences(string location, string constraint, string kind)
    {
        using var source = NativeGallerySource("titleContent");
        using var inserted = Author(source, new("slideInsert", 0, Type: "titleContent"));
        var shapes = Read(inserted).Slides[1].Shapes;
        var title = Assert.Single(shapes, shape => shape.Placeholder == "Title");
        var content = Assert.Single(shapes, shape => shape.Placeholder == "Content");
        using var modified = new MemoryStream();
        modified.Write(inserted.ToArray());
        modified.Position = 0;
        using (var document = PresentationDocument.Open(modified, true))
        {
            var slide = SlidesTestDeck.OrderedSlides(document)[1];
            var slideTree = slide.Slide!.CommonSlideData!.ShapeTree!;
            if (constraint == "connection")
            {
                slideTree.Append(new P.ConnectionShape($$"""
                    <p:cxnSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:nvCxnSpPr><p:cNvPr id="10" name="Connector"/>
                        <p:cNvCxnSpPr><a:stCxn id="{{title.Id}}" idx="0"/></p:cNvCxnSpPr><p:nvPr/>
                      </p:nvCxnSpPr>
                      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm>
                        <a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr>
                    </p:cxnSp>
                    """));
            }
            else
            {
                var layout = slide.SlideLayoutPart!;
                var layoutTitle = layout.SlideLayout!.CommonSlideData!.ShapeTree!.Elements<P.Shape>()
                    .Single(shape => Assert.Single(shape.Descendants<P.PlaceholderShape>()).Type?.Value == P.PlaceholderValues.Title);
                var locked = location == "slide" ? slideTree.Elements<P.Shape>().First() : layoutTitle;
                if (location == "master")
                {
                    locked = (P.Shape)layoutTitle.CloneNode(true);
                    layout.SlideMasterPart!.SlideMaster!.CommonSlideData!.ShapeTree!.Append(locked);
                }
                var locks = new A.ShapeLocks();
                locks.SetAttribute(new OpenXmlAttribute(constraint, "", "1"));
                locked.NonVisualShapeProperties!.NonVisualShapeDrawingProperties!.ShapeLocks = locks;
            }
        }

        var edit = kind switch
        {
            "moveObjects" => new BrowserSlideEdit(kind, 1, Positions:
                [new(title.Id, title.X + 2, title.Y), new(content.Id, content.X + 2, content.Y)]),
            "transform" => new BrowserSlideEdit(kind, 1, title.Id, Width: title.Width - 5),
            _ => new BrowserSlideEdit(kind, 1, title.Id)
        };
        Assert.Throws<InvalidDataException>(() => Author(modified, edit));
    }

    [Theory]
    [InlineData("unsupportedType")]
    [InlineData("duplicateIndex")]
    [InlineData("duplicateLayout")]
    [InlineData("unlistedLayout")]
    [InlineData("ambiguousColumns")]
    public void UsesEditablePresetWhenNativeFieldsCannotBeMatched(string issue)
    {
        var (type, fields) = StandardLayout("twoContent");
        fields[2] = issue switch
        {
            "unsupportedType" => fields[2] with { Type = P.PlaceholderValues.Chart },
            "duplicateIndex" => fields[2] with { Index = fields[1].Index },
            "ambiguousColumns" => fields[2] with { X = fields[1].X },
            _ => fields[2]
        };
        using var source = NativeLayoutSource((_, blank, master) =>
        {
            AddNativeLayout(blank, master, type, 2147483650, issue, fields, listed: issue != "unlistedLayout");
            if (issue == "duplicateLayout")
                AddNativeLayout(blank, master, type, 2147483651, "Another layout", fields);
        });
        using var inserted = Author(source, new("slideInsert", 0, Type: "twoContent"));
        Assert.Equal(3, Read(inserted).Slides[1].Shapes.Length);
        inserted.Position = 0;
        using var document = PresentationDocument.Open(inserted, false);
        var slides = SlidesTestDeck.OrderedSlides(document);
        Assert.Equal(slides[0].SlideLayoutPart!.Uri, slides[1].SlideLayoutPart!.Uri);
        Assert.Empty(NativeFields(slides[1]));
    }

    [Fact]
    public void KeepsAnExplicitBlankSlideEmptyAfterDuplicationAndSave()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var inserted = Author(source, new("slideInsert", 0, Type: "blank"));
        Assert.Empty(Read(inserted).Slides[1].Shapes);
        using var duplicated = Author(inserted, new("slideDuplicate", 1));
        duplicated.Position = 0;
        using var edited = BrowserSlides.Apply(duplicated, [new(0, SlidesTestDeck.TextShapeId, 0, "Updated title")]);
        using var reopened = new MemoryStream(edited.ToArray());
        var slides = Read(reopened).Slides;
        Assert.Equal(3, slides.Length);
        Assert.All(slides.Skip(1), slide => Assert.Empty(slide.Shapes));

        reopened.Position = 0;
        Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(reopened, [new(1, -1, 0, "Unexpected title")]));
        Validate(reopened);
    }

    [Fact]
    public void RejectsAnUnknownLayoutAndPreservesLegacyDefaultInsertion()
    {
        var original = SlidesTestDeck.CreateWithContent();
        using var source = new MemoryStream(original);
        Assert.Throws<InvalidDataException>(() => Author(source, new("slideInsert", 0, Type: "unknownLayout")));
        Assert.Equal(original, source.ToArray());

        using var inserted = Author(source, new("slideInsert", 0));
        Assert.Equal(new[] { -1, -2 }, Read(inserted).Slides[1].Shapes.Select(shape => shape.Id));
        inserted.Position = 0;
        using var written = BrowserSlides.Apply(inserted, [new(1, -1, 0, "Default title")]);
        var title = Assert.Single(Read(written).Slides[1].Shapes, shape => shape.Id > 0);
        Assert.Equal("Default title", Assert.Single(title.Paragraphs).Text);
    }

    [Fact]
    public void InsertsATypedSlideAfterTheAnchorInItsPresentationSection()
    {
        var presentation = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        presentation.AddSlide();
        using var source = new MemoryStream();
        source.Write(presentation.ToArray());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var root = document.PresentationPart!.Presentation!;
            var ids = root.SlideIdList!.Elements<P.SlideId>().Select(slide => slide.Id!.Value).ToArray();
            var extensions = root.GetFirstChild<P.PresentationExtensionList>();
            if (extensions is null)
                root.AppendChild(extensions = new P.PresentationExtensionList());
            extensions.AppendChild(new P.PresentationExtension($$"""
                <p:ext xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                       uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">
                  <p14:sectionLst>
                    <p14:section name="Opening" id="{00000000-0000-0000-0000-000000000001}">
                      <p14:sldIdLst><p14:sldId id="{{ids[0]}}"/></p14:sldIdLst>
                    </p14:section>
                    <p14:section name="Closing" id="{00000000-0000-0000-0000-000000000002}">
                      <p14:sldIdLst><p14:sldId id="{{ids[1]}}"/></p14:sldIdLst>
                    </p14:section>
                  </p14:sectionLst>
                </p:ext>
                """));
            root.Save();
        }
        var original = Read(source).Slides;
        using var inserted = Author(source, new("slideInsert", 0, Type: "section"));
        var deck = Read(inserted);
        Assert.False(deck.SlideManagementReadOnly);
        Assert.Equal(new[] { "Opening", "Opening", "Closing" }, deck.Slides.Select(slide => slide.SectionName));
        Assert.Equal(original[0].SlideId, deck.Slides[0].SlideId);
        Assert.Equal(original[1].SlideId, deck.Slides[2].SlideId);
        Assert.Equal(2, deck.Slides[1].Shapes.Length);
        Validate(inserted);
    }

    private static void AssertLayoutPositions(string layout, BrowserShape[] shapes)
    {
        var title = Assert.Single(shapes, shape => shape.Placeholder == "Title");
        if (layout != "contentCaption")
            Assert.All(shapes.Where(shape => shape != title), shape => Assert.True(title.Y < shape.Y));
        if (layout == "title")
            Assert.All(shapes, shape => Assert.Equal("center", shape.Paragraphs[0].Format?.Align));
        if (layout is "twoContent" or "comparison")
        {
            var columns = shapes.Where(shape => shape.Placeholder == "Content").OrderBy(shape => shape.X).ToArray();
            Assert.Equal(columns[0].Y, columns[1].Y, precision: 2);
            Assert.True(columns[0].X + columns[0].Width <= columns[1].X);
            if (layout == "comparison")
            {
                var headings = shapes.Where(shape => shape.Placeholder == "Heading").OrderBy(shape => shape.X).ToArray();
                for (var index = 0; index < columns.Length; index++)
                {
                    Assert.Equal(columns[index].X, headings[index].X, precision: 2);
                    Assert.True(headings[index].Y + headings[index].Height <= columns[index].Y + 0.01);
                }
            }
        }
        if (layout == "contentCaption")
        {
            var caption = Assert.Single(shapes, shape => shape.Placeholder == "Caption");
            var content = Assert.Single(shapes, shape => shape.Placeholder == "Content");
            Assert.Equal(title.Y, content.Y, precision: 2);
            Assert.True(title.Y < caption.Y);
            Assert.True(title.X + title.Width <= content.X);
            Assert.True(caption.X + caption.Width <= content.X);
        }
    }

    private readonly record struct TestField(P.PlaceholderValues? Type, uint? Index, long X = 0);

    private static (P.SlideLayoutValues Type, TestField[] Fields) StandardLayout(string label)
    {
        var title = new TestField(P.PlaceholderValues.Title, null);
        var left = new TestField(null, 37, 914400);
        var right = new TestField(P.PlaceholderValues.Object, 15, 5200000);
        return label switch
        {
            "title" => (P.SlideLayoutValues.Title, [new(P.PlaceholderValues.CenteredTitle, null), new(P.PlaceholderValues.SubTitle, 21)]),
            "titleContent" => (P.SlideLayoutValues.Object, [title, left]),
            "section" => (P.SlideLayoutValues.SectionHeader, [title, new(P.PlaceholderValues.Body, 11)]),
            "twoContent" => (P.SlideLayoutValues.TwoObjects, [title, left, right]),
            "comparison" => (P.SlideLayoutValues.TwoTextAndTwoObjects,
                [title, new(P.PlaceholderValues.Body, 38, left.X), left, new(P.PlaceholderValues.Body, 16, right.X), right]),
            "titleOnly" => (P.SlideLayoutValues.TitleOnly, [title]),
            "blank" => (P.SlideLayoutValues.Blank, []),
            "contentCaption" => (P.SlideLayoutValues.ObjectText, [title, new(P.PlaceholderValues.Body, 23), right]),
            _ => throw new ArgumentOutOfRangeException(nameof(label))
        };
    }

    private static MemoryStream NativeLayoutSource(Action<PresentationPart, SlideLayoutPart, SlideMasterPart> addLayouts)
    {
        var source = new MemoryStream();
        source.Write(SlidesTestDeck.CreateWithContent());
        source.Position = 0;
        using (var document = PresentationDocument.Open(source, true))
        {
            var blank = Assert.Single(SlidesTestDeck.OrderedSlides(document)).SlideLayoutPart!;
            addLayouts(document.PresentationPart!, blank, blank.SlideMasterPart!);
        }
        return source;
    }

    private static MemoryStream NativeGallerySource(string label)
    {
        var (type, fields) = StandardLayout(label);
        return NativeLayoutSource((_, blank, master) => AddNativeLayout(blank, master, type, 2147483650, label, fields));
    }

    private static SlideLayoutPart AddNativeLayout(SlideLayoutPart prototype, SlideMasterPart master,
        P.SlideLayoutValues type, uint id, string name, IEnumerable<TestField> fields, bool listed = true)
    {
        var part = master.AddNewPart<SlideLayoutPart>();
        part.AddPart(master);
        part.SlideLayout = (P.SlideLayout)prototype.SlideLayout!.CloneNode(true);
        part.SlideLayout.Type = type;
        part.SlideLayout.CommonSlideData!.Name = name;
        var tree = part.SlideLayout.CommonSlideData.ShapeTree!;
        uint shapeId = 2;
        foreach (var field in fields.Append(new TestField(P.PlaceholderValues.Footer, 98)))
        {
            var placeholder = new P.PlaceholderShape();
            if (field.Type is { } fieldType)
                placeholder.Type = fieldType;
            if (field.Index is { } index)
                placeholder.Index = index;
            if (field.Type == P.PlaceholderValues.Body)
                placeholder.Size = P.PlaceholderSizeValues.Half;
            tree.Append(new P.Shape(
                new P.NonVisualShapeProperties(new P.NonVisualDrawingProperties { Id = shapeId++, Name = "Native field" },
                    new P.NonVisualShapeDrawingProperties(), new P.ApplicationNonVisualDrawingProperties(placeholder)),
                new P.ShapeProperties(new A.Transform2D(new A.Offset { X = field.X, Y = 914400 },
                    new A.Extents { Cx = 4000000, Cy = 914400 })),
                new P.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text("Layout prompt"))))));
        }
        if (listed)
            master.SlideMaster!.SlideLayoutIdList!.Append(new P.SlideLayoutId { Id = id, RelationshipId = master.GetIdOfPart(part) });
        return part;
    }

    private static IEnumerable<(P.PlaceholderValues? Type, uint? Index)> NativeFields(SlidePart slide) =>
        slide.Slide!.Descendants<P.PlaceholderShape>().Select(field => (field.Type?.Value, field.Index?.Value));

    private static (int, string?, double, double, double, double) ShapePosition(BrowserShape shape) =>
        (shape.Id, shape.Placeholder, shape.X, shape.Y, shape.Width, shape.Height);

    private static string TextAt(BrowserSlide slide, int id) =>
        Assert.Single(Assert.Single(slide.Shapes, shape => shape.Id == id).Paragraphs).Text;

    private static BrowserDeck Read(Stream input)
    {
        input.Position = 0;
        return BrowserSlides.Read(input);
    }

    private static MemoryStream Author(Stream input, BrowserSlideEdit edit)
    {
        input.Position = 0;
        return BrowserSlides.Author(input, edit);
    }

    private static void Validate(Stream input)
    {
        input.Position = 0;
        using var document = PresentationDocument.Open(input, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }
}
