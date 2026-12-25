using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using CellBridge.Client.PowerPoint;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using P = DocumentFormat.OpenXml.Presentation;

namespace CellBridge.WebDemo.Tests;

public sealed class SlidesManagementTests
{
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Presentation2010 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    private static readonly XNamespace FixtureExtension = "urn:cellbridge:section-test";
    private const string SectionExtensionUri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";

    [Fact]
    public void InsertsDuplicatesAndMovesSlidesInPresentationOrder()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        var original = Assert.Single(BrowserSlides.Read(source).Slides);
        Assert.Null(original.SectionName);
        using var blankAtEnd = Edit(source, new("slideInsert", 0));
        var blank = BrowserSlides.Read(blankAtEnd).Slides[1];
        using var duplicated = Edit(blankAtEnd, new("slideDuplicate", 0));
        var duplicate = BrowserSlides.Read(duplicated).Slides[1];
        Assert.NotEqual(original.SlideId, duplicate.SlideId);
        Assert.Equal(0, Assert.Single(duplicate.Shapes, shape => shape.Id == 8).Drawing?.Image);
        Assert.Equal(original.Shapes.Select(shape => shape.Id), duplicate.Shapes.Select(shape => shape.Id));
        Assert.Equal(new[] { original.SlideId, duplicate.SlideId, blank.SlideId }, SlideIds(duplicated));

        using var insertedInMiddle = Edit(duplicated, new("slideInsert", 0));
        var insertedIds = SlideIds(insertedInMiddle);
        Assert.Equal(4, insertedIds.Length);
        Assert.Equal(new[] { original.SlideId, duplicate.SlideId, blank.SlideId },
            new[] { insertedIds[0], insertedIds[2], insertedIds[3] });

        using var movedForward = Edit(duplicated, new("slideMove", 0, Target: 2));
        Assert.Equal(new[] { duplicate.SlideId, blank.SlideId, original.SlideId }, SlideIds(movedForward));
        using var movedBack = Edit(movedForward, new("slideMove", 2, Target: 0));
        Assert.Equal(SlideIds(duplicated), SlideIds(movedBack));

        movedBack.Position = 0;
        using var document = PresentationDocument.Open(movedBack, false);
        var slides = SlidesTestDeck.OrderedSlides(document);
        Assert.NotEqual(slides[0].Uri, slides[1].Uri);
        Assert.Equal(slides[0].SlideLayoutPart!.Uri, slides[1].SlideLayoutPart!.Uri);
        SlidesTestDeck.AssertOriginalSlide(slides[0], "Original title");
        SlidesTestDeck.AssertOriginalSlide(slides[1], "Original title");
        Assert.Empty(slides[2].Slide!.Descendants<P.Shape>());
        Assert.False(slides[2].Slide!.ShowMasterShapes!.Value);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(document).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }

    [Fact]
    public void DeletesSlideFilesAndUnsharedImages()
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var withBlank = Edit(source, new("slideInsert", 0));
        using var withCopy = Edit(withBlank, new("slideDuplicate", 0));
        string slidePath;
        string imagePath;
        using (var document = PresentationDocument.Open(withCopy, false))
        {
            var original = SlidesTestDeck.OrderedSlides(document)[0];
            slidePath = original.Uri.OriginalString.TrimStart('/');
            imagePath = Assert.Single(original.ImageParts).Uri.OriginalString.TrimStart('/');
        }

        using var withoutOriginal = Edit(withCopy, new("slideDelete", 0));
        Assert.Equal(2, SlideIds(withoutOriginal).Length);
        Assert.False(HasFile(withoutOriginal, slidePath));
        Assert.False(HasFile(withoutOriginal, "ppt/slides/_rels/slide1.xml.rels"));
        Assert.True(HasFile(withoutOriginal, imagePath));
        withoutOriginal.Position = 0;
        using (var document = PresentationDocument.Open(withoutOriginal, false))
            SlidesTestDeck.AssertOriginalSlide(SlidesTestDeck.OrderedSlides(document)[0], "Original title");

        using var withoutCopy = Edit(withoutOriginal, new("slideDelete", 0));
        Assert.Single(SlideIds(withoutCopy));
        Assert.False(HasFile(withoutCopy, imagePath));
        Assert.Throws<InvalidDataException>(() => Edit(withoutCopy, new("slideDelete", 0)));
    }

    [Fact]
    public void DuplicatesSpeakerNotesAndDeletesOnlyTheOriginalNotes()
    {
        var source = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        var originalId = Assert.Single(source.ListSlides()).Id;
        source.SetSlideNotes(originalId, "Speaker notes");
        using var withNotes = new MemoryStream(source.ToArray());
        using var duplicated = Edit(withNotes, new("slideDuplicate", 0));
        var duplicateId = SlideIds(duplicated)[1];

        var presentation = PowerPointPresentation.Open(duplicated.ToArray());
        Assert.Equal("Speaker notes", presentation.ReadSlide(duplicateId).Notes);
        presentation.SetSlideNotes(duplicateId, "Independent notes");
        Assert.Equal("Speaker notes", presentation.ReadSlide(originalId).Notes);

        using var updated = new MemoryStream(presentation.ToArray());
        using var deleted = Edit(updated, new("slideDelete", 0));
        Assert.False(HasFile(deleted, "ppt/notesSlides/notesSlide1.xml"));
        Assert.False(HasFile(deleted, "ppt/notesSlides/_rels/notesSlide1.xml.rels"));
        Assert.Equal("Independent notes", PowerPointPresentation.Open(deleted.ToArray()).ReadSlide(duplicateId).Notes);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsDeletionWhenAnotherSlideLinksToTheTarget(bool sectioned)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var appended = Edit(source, new("slideInsert", 0));
        using var linked = sectioned ? AddSections(appended, 1, 1) : CopyDeck(appended);
        using (var document = PresentationDocument.Open(linked, true))
        {
            var slides = SlidesTestDeck.OrderedSlides(document);
            slides[1].AddPart(slides[0]);
        }

        var error = Assert.Throws<InvalidDataException>(() => Edit(linked, new("slideDelete", 0)));
        Assert.Contains("links to this slide", error.Message);
        Assert.Equal(2, SlideIds(linked).Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsDeletionWhenACustomShowUsesTheSlide(bool sectioned)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var appended = Edit(source, new("slideInsert", 0));
        using var edited = sectioned ? AddSections(appended, 1, 1) : CopyDeck(appended);
        using (var document = PresentationDocument.Open(edited, true))
        {
            var presentation = document.PresentationPart!.Presentation!;
            var reference = presentation.SlideIdList!.Elements<P.SlideId>().First();
            presentation.CustomShowList = new P.CustomShowList(new P.CustomShow(new P.SlideList(
                new P.SlideListEntry { Id = reference.RelationshipId!.Value })) { Name = "Excerpt", Id = 0 });
        }

        var error = Assert.Throws<InvalidDataException>(() => Edit(edited, new("slideDelete", 0)));
        Assert.Contains("custom show", error.Message);
        Assert.Equal(2, SlideIds(edited).Length);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(2)]
    [InlineData(null)]
    public void RejectsInvalidMoveDestinations(int? target)
    {
        using var source = new MemoryStream(SlidesTestDeck.CreateWithContent());
        using var withBlank = Edit(source, new("slideInsert", 0));
        Assert.Throws<InvalidDataException>(() => Edit(withBlank, new("slideMove", 0, Target: target)));
    }

    [Fact]
    public void InsertsTheFirstSlideInAnEmptyDeck()
    {
        var source = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        source.DeleteSlide(Assert.Single(source.ListSlides()).Id);
        using var empty = new MemoryStream(source.ToArray());
        Assert.Empty(SlideIds(empty));

        using var inserted = Edit(empty, new("slideInsert", 0));
        Assert.Single(SlideIds(inserted));
        Assert.Throws<InvalidDataException>(() => Edit(inserted, new("slideInsert", 1)));
    }

    [Fact]
    public void InsertsAndDuplicatesInTheSelectedSectionAtASectionBoundary()
    {
        using var source = SectionedDeck(1, 0, 1);
        var ids = SlideIds(source);
        using var inserted = Edit(source, new("slideInsert", 0));
        var insertedId = SlideIds(inserted)[1];
        AssertSections(inserted, [ids[0], insertedId], [], [ids[1]]);

        using var duplicated = Edit(inserted, new("slideDuplicate", 1));
        var duplicateId = SlideIds(duplicated)[2];
        AssertSections(duplicated, [ids[0], insertedId, duplicateId], [], [ids[1]]);
    }

    [Fact]
    public void MovesSlidesWithinAndBetweenSectionsAndKeepsEmptySections()
    {
        using var source = SectionedDeck(2, 0, 1, 1);
        var ids = SlideIds(source);
        Assert.Equal(["Section 1", "Section 1", "Section 3", "Section 4"],
            ReadDeck(source).Slides.Select(slide => slide.SectionName));
        using var reordered = Edit(source, new("slideMove", 0, Target: 1));
        AssertSections(reordered, [ids[1], ids[0]], [], [ids[2]], [ids[3]]);

        using var forward = Edit(reordered, new("slideMove", 1, Target: 2));
        AssertSections(forward, [ids[1]], [], [ids[2], ids[0]], [ids[3]]);
        var movedSlides = ReadDeck(forward).Slides;
        Assert.Equal(ids[0], movedSlides[2].SlideId);
        Assert.Equal(["Section 1", "Section 3", "Section 3", "Section 4"],
            movedSlides.Select(slide => slide.SectionName));

        using var backward = Edit(forward, new("slideMove", 3, Target: 1));
        AssertSections(backward, [ids[1]], [], [ids[3], ids[2], ids[0]], []);

        using var unchanged = Edit(backward, new("slideMove", 1, Target: 1));
        Assert.Equal(backward.ToArray(), unchanged.ToArray());
    }

    [Fact]
    public void AppendingDuringATextSaveKeepsTheLastSlidesSection()
    {
        using var source = SectionedDeck(1, 1, 0);
        var ids = SlideIds(source);
        source.Position = 0;
        using var appended = BrowserSlides.Apply(source, [new(2, 0, 0, ""), new(2, -1, 0, "New slide")]);
        var deck = ReadDeck(appended);
        Assert.False(deck.SlideManagementReadOnly);
        Assert.Equal("Section 2", deck.Slides[2].SectionName);
        AssertSections(appended, [ids[0]], [ids[1], deck.Slides[2].SlideId], []);
    }

    [Fact]
    public void BoundsLongSectionLabelsWithoutSplittingUnicodeCharacters()
    {
        using var source = SectionedDeck(1);
        var prefix = new string('a', 255);
        EditPresentationXml(source, root => root.Descendants(Presentation2010 + "section").Single()
            .SetAttributeValue("name", prefix + "📊 review"));

        var deck = ReadDeck(source);
        Assert.False(deck.SlideManagementReadOnly);
        Assert.Equal(prefix + "…", Assert.Single(deck.Slides).SectionName);
    }

    [Fact]
    public void DeletesSectionMembershipAndKeepsTheSectionWhenItsLastSlideIsDeleted()
    {
        using var source = SectionedDeck(2, 1);
        var ids = SlideIds(source);
        using var deleted = Edit(source, new("slideDelete", 1));
        AssertSections(deleted, [ids[0]], [ids[2]]);

        using var emptied = Edit(deleted, new("slideDelete", 0));
        AssertSections(emptied, [], [ids[2]]);
        Assert.Throws<InvalidDataException>(() => Edit(emptied, new("slideDelete", 0)));
    }

    [Fact]
    public void InsertsTheFirstSlideOnlyIfThereIsOnePossibleSection()
    {
        using var oneSection = SectionedDeck(0);
        using var inserted = Edit(oneSection, new("slideInsert", 0));
        AssertSections(inserted, SlideIds(inserted));
        Assert.Single(SlideIds(inserted));

        using var multipleSections = SectionedDeck(0, 0);
        Assert.True(ReadDeck(multipleSections).SlideManagementReadOnly);
        var error = Assert.Throws<InvalidDataException>(() => Edit(multipleSections, new("slideInsert", 0)));
        Assert.Contains("Choose a section", error.Message);

        EditPresentationXml(oneSection, root => root.Descendants(Presentation2010 + "sldIdLst").Single()
            .Add(new XElement(Presentation2010 + "sldId", new XAttribute("id", 256))));
        error = Assert.Throws<InvalidDataException>(() => Edit(oneSection, new("slideInsert", 0)));
        Assert.Contains("invalid or ambiguous slide sections", error.Message);
    }

    [Fact]
    public void RenamesNativeSectionForAllMembersAndPreservesPresentationMarkup()
    {
        using var source = SectionedDeck(2, 1);
        var slides = ReadDeck(source).Slides;
        Assert.All(slides, slide => Assert.True(slide.CanRenameSection));
        var edit = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""{"kind":"renameSection","slide":1,"slideId":{{slides[1].SlideId}},"text":"Décisions & follow-up"}""",
            JsonSerializerOptions.Web)!;
        using var renamed = Edit(source, edit);
        var after = ReadDeck(renamed).Slides;
        Assert.Equal(slides.Select(slide => slide.SlideId), after.Select(slide => slide.SlideId));
        Assert.Equal(new[] { edit.Text, edit.Text, SectionName(1) }, after.Select(slide => slide.SectionName));

        using var unchanged = Edit(renamed, edit);
        Assert.Equal(renamed.ToArray(), unchanged.ToArray());

        source.Position = 0;
        renamed.Position = 0;
        using (var originalPackage = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true))
        using (var renamedPackage = new ZipArchive(renamed, ZipArchiveMode.Read, leaveOpen: true))
        {
            Assert.Equal(originalPackage.Entries.Select(entry => entry.FullName).Order(),
                renamedPackage.Entries.Select(entry => entry.FullName).Order());
            foreach (var original in originalPackage.Entries)
            {
                using var originalPart = original.Open();
                using var renamedPart = renamedPackage.GetEntry(original.FullName)!.Open();
                if (original.FullName == "ppt/presentation.xml")
                {
                    var expected = XDocument.Load(originalPart);
                    expected.Descendants(Presentation2010 + "section").First().SetAttributeValue("name", edit.Text);
                    Assert.True(XNode.DeepEquals(expected, XDocument.Load(renamedPart)));
                }
                else
                {
                    using var originalBytes = new MemoryStream();
                    using var renamedBytes = new MemoryStream();
                    originalPart.CopyTo(originalBytes);
                    renamedPart.CopyTo(renamedBytes);
                    Assert.Equal(originalBytes.ToArray(), renamedBytes.ToArray());
                }
            }
        }

        renamed.Position = 0;
        using var native = PresentationDocument.Open(renamed, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2013).Validate(native));
    }

    [Fact]
    public void RejectsInvalidSectionNamesAndCommandFields()
    {
        using var source = SectionedDeck(2, 1);
        var ids = SlideIds(source);
        var original = source.ToArray();
        var edit = new BrowserSlideEdit("renameSection", 0, SlideId: ids[0], Text: "Review");
        foreach (var invalid in new[] { null, "", "  ", "Review\nchanges", "Review\rchanges", "Review\tchanges", "\u0001",
                     new string('a', 257) })
            Assert.Throws<InvalidDataException>(() => Edit(source, edit with { Text = invalid }));
        Assert.Throws<InvalidDataException>(() => Edit(source, edit with { SlideId = null }));
        Assert.Throws<InvalidDataException>(() => Edit(source, edit with { SlideId = ids[1] }));
        Assert.Throws<InvalidDataException>(() => Edit(source, edit with { Slide = -1 }));
        Assert.Throws<InvalidDataException>(() => Edit(source, edit with { Slide = ids.Length }));
        Assert.Throws<InvalidDataException>(() => Edit(source, edit with { Shape = 2 }));
        var extra = JsonSerializer.Deserialize<BrowserSlideEdit>(
            $$"""{"kind":"renameSection","slide":0,"slideId":{{ids[0]}},"text":"Review","sectionId":"untrusted"}""",
            JsonSerializerOptions.Web)!;
        Assert.Throws<InvalidDataException>(() => Edit(source, extra));
        Assert.Equal(original, source.ToArray());
    }

    [Theory]
    [InlineData("no sections")]
    [InlineData("no section identity")]
    [InlineData("protected")]
    public void RejectsSectionRenameWhenTheNativeSectionCannotBeEdited(string problem)
    {
        using var source = SectionedDeck(1);
        EditPresentationXml(source, root =>
        {
            var section = root.Descendants(Presentation2010 + "section").Single();
            switch (problem)
            {
                case "no sections":
                    section.Parent!.Parent!.Remove();
                    break;
                case "no section identity":
                    section.Attribute("id")!.Remove();
                    break;
                case "protected":
                    root.Element(Presentation + "extLst")!.AddBeforeSelf(new XElement(Presentation + "modifyVerifier"));
                    break;
            }
        });
        var slide = Assert.Single(ReadDeck(source).Slides);
        Assert.False(slide.CanRenameSection);
        var original = source.ToArray();
        Assert.Throws<InvalidDataException>(() => Edit(source, new("renameSection", 0, SlideId: slide.SlideId, Text: "Review")));
        Assert.Equal(original, source.ToArray());
    }

    [Theory]
    [InlineData("duplicate membership")]
    [InlineData("missing membership")]
    [InlineData("unknown slide")]
    [InlineData("malformed slide id")]
    [InlineData("misordered membership")]
    [InlineData("noncontiguous membership")]
    [InlineData("duplicate section id")]
    [InlineData("duplicate extensions")]
    [InlineData("missing section list")]
    [InlineData("wrong extension URI")]
    [InlineData("empty section list")]
    [InlineData("duplicate membership lists")]
    public void RejectsSlideManagementWhenSectionMembershipIsAmbiguous(string problem)
    {
        using var source = SectionedDeck(2, 1);
        EditPresentationXml(source, root =>
        {
            var list = root.Descendants(Presentation2010 + "sectionLst").Single();
            var sections = list.Elements().ToArray();
            var references = list.Descendants(Presentation2010 + "sldId").ToArray();
            switch (problem)
            {
                case "duplicate membership":
                    references[1].SetAttributeValue("id", (string?)references[0].Attribute("id"));
                    break;
                case "missing membership":
                    references[1].Remove();
                    break;
                case "unknown slide":
                    var unknown = Enumerable.Range(256, 4)
                        .First(id => references.All(reference => (uint)reference.Attribute("id")! != id));
                    references[1].SetAttributeValue("id", unknown);
                    break;
                case "malformed slide id":
                    references[1].SetAttributeValue("id", "invalid");
                    break;
                case "misordered membership":
                    references[0].Remove();
                    references[1].AddAfterSelf(references[0]);
                    break;
                case "noncontiguous membership":
                    references[2].ReplaceWith(new XElement(references[1]));
                    references[1].ReplaceWith(references[2]);
                    break;
                case "duplicate section id":
                    sections[1].SetAttributeValue("id", (string?)sections[0].Attribute("id"));
                    break;
                case "duplicate extensions":
                    list.Parent!.AddAfterSelf(new XElement(Presentation + "ext", new XAttribute("uri", SectionExtensionUri)));
                    break;
                case "missing section list":
                    list.Remove();
                    break;
                case "wrong extension URI":
                    list.Parent!.SetAttributeValue("uri", "{00000000-0000-0000-0000-000000000000}");
                    break;
                case "empty section list":
                    list.RemoveNodes();
                    break;
                case "duplicate membership lists":
                    sections[0].Add(new XElement(sections[0].Elements().First()));
                    break;
            }
        });

        var original = source.ToArray();
        var deck = ReadDeck(source);
        Assert.False(deck.ReadOnly);
        Assert.True(deck.SlideManagementReadOnly);
        Assert.Equal(3, deck.Slides.Length);
        Assert.All(deck.Slides, slide => Assert.Null(slide.SectionName));
        Assert.All(deck.Slides, slide => Assert.False(slide.CanRenameSection));
        var rename = new BrowserSlideEdit("renameSection", 0, SlideId: deck.Slides[0].SlideId, Text: "Review");
        var renameError = Assert.Throws<InvalidDataException>(() => Edit(source, rename));
        Assert.Contains("invalid or ambiguous slide sections", renameError.Message);
        source.Position = 0;
        var appendError = Assert.Throws<InvalidDataException>(() => BrowserSlides.Apply(source, [new(3, 0, 0, "")]));
        Assert.Contains("invalid or ambiguous slide sections", appendError.Message);
        foreach (var kind in new[] { "slideInsert", "slideDuplicate", "slideDelete", "slideMove" })
        {
            var error = Assert.Throws<InvalidDataException>(() => Edit(source, new(kind, 0, Target: 1)));
            Assert.Contains("invalid or ambiguous slide sections", error.Message);
        }
        source.Position = 0;
        using var edited = BrowserSlides.Apply(source, [new(0, SlidesTestDeck.TextShapeId, 0, "Updated title")]);
        var editedDeck = ReadDeck(edited);
        Assert.True(editedDeck.SlideManagementReadOnly);
        Assert.Equal("Updated title", editedDeck.Slides[0].Shapes.Single(shape => shape.Id == SlidesTestDeck.TextShapeId)
            .Paragraphs[0].Text);
        Assert.Equal(original, source.ToArray());
    }

    private static MemoryStream SectionedDeck(params int[] sectionSizes)
    {
        var presentation = PowerPointPresentation.Open(SlidesTestDeck.CreateWithContent());
        var count = sectionSizes.Sum();
        if (count == 0)
            presentation.DeleteSlide(Assert.Single(presentation.ListSlides()).Id);
        for (var index = 1; index < count; index++)
            presentation.AddSlide();

        using var source = new MemoryStream(presentation.ToArray());
        return AddSections(source, sectionSizes);
    }

    private static MemoryStream CopyDeck(Stream input)
    {
        var copy = new MemoryStream();
        input.Position = 0;
        input.CopyTo(copy);
        copy.Position = 0;
        return copy;
    }

    private static MemoryStream AddSections(Stream input, params int[] sectionSizes)
    {
        var ids = SlideIds(input);
        var copy = CopyDeck(input);
        EditPresentationXml(copy, root =>
        {
            var offset = 0;
            var sectionList = new XElement(Presentation2010 + "sectionLst");
            for (var index = 0; index < sectionSizes.Length; index++)
            {
                var size = sectionSizes[index];
                sectionList.Add(new XElement(Presentation2010 + "section",
                    new XAttribute("name", SectionName(index)), new XAttribute("id", SectionId(index)),
                    new XElement(Presentation2010 + "sldIdLst", ids.Skip(offset).Take(size)
                        .Select(id => new XElement(Presentation2010 + "sldId", new XAttribute("id", id)))),
                    new XElement(Presentation2010 + "extLst", MetadataExtension(SectionName(index)))));
                offset += size;
            }
            Assert.Equal(ids.Length, offset);

            var extensions = root.Element(Presentation + "extLst");
            if (extensions is null)
            {
                extensions = new XElement(Presentation + "extLst");
                root.Add(extensions);
            }
            extensions.Add(new XElement(Presentation + "ext", new XAttribute("uri", SectionExtensionUri), sectionList));
            extensions.Add(MetadataExtension("Presentation metadata"));
        });
        return copy;
    }

    private static string SectionName(int index) => $"Section {index + 1}";

    private static string SectionId(int index) => $"{{00000000-0000-0000-0000-{index + 1:D12}}}";

    private static XElement MetadataExtension(string text) => new(Presentation + "ext",
        new XAttribute("uri", FixtureExtension.NamespaceName), new XElement(FixtureExtension + "metadata", text));

    private static void EditPresentationXml(Stream input, Action<XElement> edit)
    {
        input.Position = 0;
        using var zip = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true);
        var entry = zip.GetEntry("ppt/presentation.xml")!;
        XDocument document;
        using (var stream = entry.Open())
            document = XDocument.Load(stream);
        edit(document.Root!);
        entry.Delete();
        using var output = zip.CreateEntry("ppt/presentation.xml").Open();
        document.Save(output);
    }

    private static void AssertSections(Stream input, params uint[][] expected)
    {
        Assert.Equal(expected.SelectMany(ids => ids), SlideIds(input));
        input.Position = 0;
        using (var zip = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true))
        using (var stream = zip.GetEntry("ppt/presentation.xml")!.Open())
        {
            var document = XDocument.Load(stream);
            var list = Assert.Single(document.Descendants(Presentation2010 + "sectionLst"));
            Assert.Equal(SectionExtensionUri, (string?)list.Parent!.Attribute("uri"));
            Assert.Equal("Presentation metadata", (string?)list.Parent.Parent!.Elements(Presentation + "ext")
                .Elements(FixtureExtension + "metadata").Single());
            var sections = list.Elements(Presentation2010 + "section").ToArray();
            Assert.Equal(expected.Length, sections.Length);
            for (var index = 0; index < expected.Length; index++)
            {
                Assert.Equal(SectionName(index), (string?)sections[index].Attribute("name"));
                Assert.Equal(SectionId(index), (string?)sections[index].Attribute("id"));
                Assert.Equal(SectionName(index), (string?)sections[index].Descendants(FixtureExtension + "metadata").Single());
                var members = Assert.Single(sections[index].Elements(Presentation2010 + "sldIdLst"));
                Assert.Equal(expected[index], members.Elements(Presentation2010 + "sldId")
                    .Select(reference => (uint)reference.Attribute("id")!));
            }
        }

        input.Position = 0;
        using var presentation = PresentationDocument.Open(input, false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2013).Validate(presentation).ToArray();
        Assert.True(errors.Length == 0, string.Join("\n", errors.Select(error => error.Description)));
    }

    private static MemoryStream Edit(Stream input, BrowserSlideEdit edit)
    {
        input.Position = 0;
        return BrowserSlides.Author(input, edit);
    }

    private static BrowserDeck ReadDeck(Stream input)
    {
        input.Position = 0;
        return BrowserSlides.Read(input);
    }

    private static uint[] SlideIds(Stream input) => ReadDeck(input).Slides.Select(slide => slide.SlideId).ToArray();

    private static bool HasFile(Stream input, string path)
    {
        input.Position = 0;
        using var zip = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
        return zip.GetEntry(path) is not null;
    }
}
